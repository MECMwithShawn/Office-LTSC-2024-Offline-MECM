<#
.SYNOPSIS
  Step 2 of 2, on the offline side: puts a new Office build on the share and makes the MECM applications for it.
.DESCRIPTION
  Takes the v<build> folder from Get-OfficeBuild.ps1 and, in this order:
    1. checks every file against the hashes from the connected machine
    2. copies the build to Archive\v<build> and checks it again
    3. makes Update Trigger\v<build> with TargetVersion set to the new build
    4. makes two new MECM applications (signed-out and forced) and distributes them
    5. swaps Current, so clients never see a half-copied build
    6. with -CollectionName: makes that collection if it isn't there, then lists the computers
       that still have an older build, and which of them are not in the collection
  It deploys nothing and deletes nothing. You test the new applications, deploy them, and retire the
  old ones. Run it again after a problem: finished steps are skipped.

  First time: set Repo1 and AllowedProducts in the copy of Update-Office2024-FromLocalRepo.cmd that
  sits next to this script. Every new build starts from that copy.

  Run it in an elevated PowerShell, as an account that can write to the share and create applications.
.EXAMPLE
  .\Publish-OfficeBuild.ps1 -BuildPath E:\v16.0.17932.21216 -Share \\SERVER\Software\Office2024 -SiteCode ABC -SiteServer SERVER.example.com -DistributionPointGroup 'All DPs' -WhatIf
  Checks the build and shows every change without making any.
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    # The v<build> folder from Get-OfficeBuild.ps1
    [Parameter(Mandatory)][string]$BuildPath,

    # The folder that holds Archive, Current and Update Trigger, as a network path
    [Parameter(Mandatory)][ValidatePattern('^\\\\[^\\]+\\[^\\]+')][string]$Share,

    [string]$SiteCode,
    [string]$SiteServer,
    [string[]]$DistributionPoint,
    [string[]]$DistributionPointGroup,

    # Default: "<Office name> Update". The build is added to the end.
    [string]$AppName,

    # Optional picture for Software Center
    [string]$IconPath,

    # Longer than WaitMinutes in the update script
    [int]$MaximumRuntimeMins = 120,

    # Optional, Office LTSC only. The device collection you deploy to. If it isn't there, it's made with a
    # query for every computer that has this Office. If it is there, its members are left alone.
    [string]$CollectionName,

    # Where to look for computers, and the limiting collection when a new one is made
    [string]$LimitingCollection = 'All Systems',

    # Also ask the computers that are online right now, with CMPivot. Inventory can be days old.
    [switch]$LiveCheck,

    # Only do the share, not MECM
    [switch]$SkipMecm
)
$ErrorActionPreference = 'Stop'
$scriptNames = 'Check-Session.ps1', 'Run-Office2024Update-IfNoUser.cmd', 'Run-Office2024Update-Now.cmd', 'Update-Office2024-FromLocalRepo.cmd'
$logDir = Join-Path $PSScriptRoot 'Logs'
$log = Join-Path $logDir 'Publish-OfficeBuild.log'
New-Item -ItemType Directory -Force -Path $logDir -WhatIf:$false | Out-Null

function Write-Log([string]$Text) {
    Write-Host $Text
    $mode = if ($WhatIfPreference) { ' [WhatIf]' } else { '' }
    Add-Content -LiteralPath $log -Value "[$(Get-Date -Format s)]$mode $Text" -WhatIf:$false
}

function Test-Build([string]$Folder) {
    # Returns a problem for every file that is missing, changed or extra
    foreach ($f in $manifest.Files) {
        $p = Join-Path $Folder $f.Path
        if (-not (Test-Path -LiteralPath $p)) { "missing: $($f.Path)"; continue }
        if ((Get-Item -LiteralPath $p).Length -ne $f.Length) { "wrong size: $($f.Path)"; continue }
        if ((Get-FileHash -LiteralPath $p -Algorithm SHA256).Hash -ne $f.SHA256) { "wrong hash: $($f.Path)" }
    }
    $root = (Get-Item -LiteralPath $Folder).FullName.TrimEnd('\')
    if (Test-Path -LiteralPath "$root\Office") {
        Get-ChildItem -LiteralPath "$root\Office" -Recurse -File | ForEach-Object {
            $relative = $_.FullName.Substring($root.Length + 1)
            if ($manifest.Files.Path -notcontains $relative) { "not in the file list: $relative" }
        }
    }
}

function Copy-Build([string]$From, [string]$To) {
    & "$env:SystemRoot\System32\robocopy.exe" "$From\Office" "$To\Office" /E /R:2 /W:5 /NP /NFL /NDL /NJH /NJS | Out-Null
    if ($LASTEXITCODE -ge 8) { throw "robocopy returned $LASTEXITCODE copying to $To" }
    $problems = @(Test-Build $To)
    if ($problems) { throw "The copy in $To doesn't match: $($problems -join '; ')" }
}

function Get-LiveBuild([string]$CollectionId, [string]$Channel) {
    # CMPivot through the MECM administration service. Windows must trust that service's certificate.
    $url = "https://$SiteServer/AdminService/v1.0/Collections('$CollectionId')"
    $query = "Registry('HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration') | where Property == 'VersionToReport' or Property == 'CDNBaseUrl'"
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $job = Invoke-RestMethod -UseDefaultCredentials -Method Post -Uri "$url/AdminService.RunCMPivot" -ContentType 'application/json' -Body (@{ InputQuery = $query } | ConvertTo-Json)
    $found = @{}; $urls = @{}; $quiet = 0
    foreach ($i in 1..24) {          # up to 2 minutes, or 30 seconds after the last new answer
        Start-Sleep -Seconds 5
        $before = $found.Count
        try {
            $answer = Invoke-RestMethod -UseDefaultCredentials -Uri "$url/AdminService.CMPivotResult(OperationId=$($job.OperationId))"
            foreach ($row in $answer.value.Result) {
                if ($row.Property -eq 'VersionToReport' -and $row.Value) { $found[$row.Device] = $row.Value }
                if ($row.Property -eq 'CDNBaseUrl') { $urls[$row.Device] = $row.Value }
            }
        } catch {
            # 404 means nobody has answered yet
            if (-not $_.Exception.Response -or [int]$_.Exception.Response.StatusCode -ne 404) { throw }
        }
        if ($found.Count -gt $before) { $quiet = 0 } elseif ($found.Count) { $quiet++ }
        if ($quiet -ge 6) { break }
    }
    foreach ($name in @($found.Keys)) { if ($urls[$name] -notlike "*$Channel") { $found.Remove($name) } }
    $found
}

try {
    # ---- Checks. Nothing changes here. ----
    $Share = $Share.TrimEnd('\')
    $BuildPath = (Resolve-Path -LiteralPath $BuildPath).ProviderPath.TrimEnd('\')
    if (-not (Test-Path -LiteralPath "$BuildPath\build.json")) { throw "No build.json in $BuildPath. Use the v<build> folder from Get-OfficeBuild.ps1." }
    $manifest = Get-Content -LiteralPath "$BuildPath\build.json" -Raw | ConvertFrom-Json
    $build = [string]$manifest.Version
    if ($build -notmatch '^16\.0\.\d+\.\d+$' -or -not $manifest.Files) { throw 'build.json is damaged: no valid version or file list.' }
    if ($manifest.Files.Path -match '\.\.|^[\\/]|:') { throw 'build.json is damaged: it lists files outside the build folder.' }
    Write-Log "===== $($manifest.Office) $build ====="
    if (-not (Test-Path -LiteralPath $Share)) { throw "Can't open $Share." }

    $current = "$Share\Current"
    $archive = "$Share\Archive\v$build"
    $trigger = "$Share\Update Trigger\v$build"

    # What is live now?
    $oldBuild = $null
    if (Test-Path -LiteralPath $current) {
        $live = @(Get-ChildItem -LiteralPath "$current\Office\Data" -Filter 'v64_*.cab' -ErrorAction SilentlyContinue)
        if ($live.Count -ne 1 -or $live[0].Name -notmatch '^v64_(16\.0\.\d+\.\d+)\.cab$') { throw "Can't tell which build is in $current. Expected one Office\Data\v64_<build>.cab." }
        $oldBuild = $Matches[1]
        if ([version]$oldBuild -gt [version]$build) { throw "Current already has $oldBuild, which is newer than $build." }
        if (([version]$oldBuild).Build -ne ([version]$build).Build -and $manifest.Office -like 'Office LTSC*') { throw "Current has $oldBuild, a different Office than $build. Use a separate share folder for each Office version." }
    }
    Write-Log "Live build: $(if ($oldBuild) { $oldBuild } else { 'none' })"

    # The scripts next to this one are the template
    foreach ($n in $scriptNames) { if (-not (Test-Path -LiteralPath "$PSScriptRoot\$n")) { throw "$n is missing next to this script." } }
    $template = [IO.File]::ReadAllText("$PSScriptRoot\Update-Office2024-FromLocalRepo.cmd")
    $versionLine = '(?m)^set "TargetVersion=[^"\r\n]*"'
    if ([regex]::Matches($template, $versionLine).Count -ne 1) { throw 'Expected one TargetVersion line in Update-Office2024-FromLocalRepo.cmd.' }
    $repos = @([regex]::Matches($template, '(?m)^set "Repo\d+=([^"\r\n]*)"') | ForEach-Object { $_.Groups[1].Value.TrimEnd('\') })
    if ($repos -notcontains $current) { throw "Update-Office2024-FromLocalRepo.cmd next to this script doesn't list $current. Set Repo1 in it first. It has: $($repos -join ', ')" }
    foreach ($r in $repos) { if ($r -ne $current) { Write-Log "Note: the scripts also list $r. Copy the new build there yourself." } }
    $allowed = [regex]::Match($template, '(?m)^set "AllowedProducts=([^"\r\n]*)"').Groups[1].Value -split ' '
    if ($allowed -notcontains $manifest.ProductId) { throw "AllowedProducts in Update-Office2024-FromLocalRepo.cmd doesn't include $($manifest.ProductId)." }

    # MECM
    if (-not $AppName) { $AppName = "$($manifest.Office) Update" }
    $apps = @(
        @{ Name = "$AppName $build";         Type = 'Trigger'; Command = 'Run-Office2024Update-IfNoUser.cmd' }
        @{ Name = "$AppName $build (Force)"; Type = 'Force';   Command = 'Run-Office2024Update-Now.cmd' }
    )
    if ($CollectionName -and $SkipMecm) { throw '-CollectionName needs MECM. Leave out -SkipMecm.' }
    # Each Office LTSC has its own update channel. Installed copies keep its ID in CDNBaseUrl.
    $channel = @{
        'Office LTSC 2021' = '5030841d-c919-4594-8d2d-84ae4f96e58e'
        'Office LTSC 2024' = '7983bac0-e531-40cf-be00-fd24fe66619c'
    }[[string]$manifest.Office]
    if ($CollectionName -and -not $channel) { throw "-CollectionName only works for Office LTSC 2021 and 2024, not $($manifest.Office)." }
    if ($LiveCheck -and -not $CollectionName) { throw '-LiveCheck needs -CollectionName.' }
    if (-not $SkipMecm) {
        if (-not $SiteCode -or -not $SiteServer) { throw 'Set -SiteCode and -SiteServer, or use -SkipMecm.' }
        if (-not $DistributionPoint -and -not $DistributionPointGroup) { throw 'Set -DistributionPoint or -DistributionPointGroup, or use -SkipMecm.' }
        if (-not $env:SMS_ADMIN_UI_PATH) { throw 'The MECM console is not installed here. Run this where it is, or use -SkipMecm.' }
        if ($IconPath) { $IconPath = (Resolve-Path -LiteralPath $IconPath).ProviderPath }
        # Loading the module and connecting changes nothing, so do it for -WhatIf too
        $whatIf = $WhatIfPreference; $WhatIfPreference = $false
        Import-Module (Join-Path (Split-Path $env:SMS_ADMIN_UI_PATH) 'ConfigurationManager.psd1')
        if (-not (Get-PSDrive -Name $SiteCode -PSProvider CMSite -ErrorAction SilentlyContinue)) {
            New-PSDrive -Name $SiteCode -PSProvider CMSite -Root $SiteServer -Scope Script | Out-Null
        }
        $WhatIfPreference = $whatIf
        Push-Location "${SiteCode}:"
        try {
            foreach ($d in $DistributionPoint) { if (-not (Get-CMDistributionPoint -SiteSystemServerName $d)) { throw "Distribution point $d not found." } }
            foreach ($g in $DistributionPointGroup) { if (-not (Get-CMDistributionPointGroup -Name $g)) { throw "Distribution point group $g not found." } }
            if ($CollectionName) {
                $limit = Get-CMDeviceCollection -Name $LimitingCollection
                if (-not $limit) { throw "Collection $LimitingCollection not found." }
                $collection = Get-CMDeviceCollection -Name $CollectionName
            }
            foreach ($a in $apps) { $a.Exists = [bool](Get-CMApplication -Name $a.Name -Fast) }
        } finally { Pop-Location }
    }

    # A good copy in Archive means an earlier run got this far, so the slow drive isn't read again
    $inArchive = (Test-Path -LiteralPath $archive) -and -not @(Test-Build $archive)
    if (-not $inArchive) {
        Write-Log "Checking $($manifest.Files.Count) files in $BuildPath"
        $problems = @(Test-Build $BuildPath)
        if ($problems) { throw "The build didn't survive the transfer: $($problems -join '; ')" }
        Write-Log 'Every file matches.'
    }

    # ---- Archive ----
    if ($inArchive) {
        Write-Log "Already in $archive, and every file matches."
    } elseif ($PSCmdlet.ShouldProcess($archive, 'Copy the build')) {
        Copy-Build $BuildPath $archive
        Copy-Item -LiteralPath "$BuildPath\build.json" -Destination $archive -Force
        Write-Log "Copied to $archive. Every file matches."
    }

    # ---- Scripts ----
    $newScript = [regex]::Replace($template, $versionLine, "set `"TargetVersion=$build`"")
    if (Test-Path -LiteralPath $trigger) {
        $existing = "$trigger\Update-Office2024-FromLocalRepo.cmd"
        if (-not (Test-Path -LiteralPath $existing) -or [IO.File]::ReadAllText($existing) -cne $newScript) {
            throw "$trigger already exists with different scripts. Check it, then rename or remove it and run this again."
        }
        Write-Log "Already there: $trigger"
    } elseif ($PSCmdlet.ShouldProcess($trigger, "Make the scripts with TargetVersion $build")) {
        # Built under another name first, so a failed copy never looks finished
        $temp = "$trigger.new"
        New-Item -ItemType Directory -Force -Path $temp | Out-Null
        foreach ($n in $scriptNames) { Copy-Item -LiteralPath "$PSScriptRoot\$n" -Destination $temp -Force }
        [IO.File]::WriteAllText("$temp\Update-Office2024-FromLocalRepo.cmd", $newScript, [Text.Encoding]::ASCII)
        Rename-Item -LiteralPath $temp -NewName "v$build"
        Write-Log "Scripts ready in $trigger"
    }

    # ---- MECM applications. New ones every time: changing an application that is already
    #      deployed would send the new build out at once, because its deadline has passed. ----
    if (-not $SkipMecm) {
        foreach ($a in $apps) {
            if ($a.Exists) { Write-Log "Already in MECM, left alone: $($a.Name)"; continue }
            if (-not $PSCmdlet.ShouldProcess($a.Name, 'Create and distribute the MECM application')) { continue }
            Push-Location "${SiteCode}:"
            try {
                $new = @{ Name = $a.Name; SoftwareVersion = $build }
                if ($IconPath) { $new.IconLocationFile = $IconPath }
                New-CMApplication @new | Out-Null
                try {
                    $clause = New-CMDetectionClauseRegistryKeyValue -Hive LocalMachine -KeyName 'SOFTWARE\Microsoft\Office\ClickToRun\Configuration' `
                        -ValueName VersionToReport -PropertyType Version -ExpressionOperator GreaterEquals -ExpectedValue $build -Value -Is64Bit
                    Add-CMScriptDeploymentType -ApplicationName $a.Name -DeploymentTypeName $a.Type -ContentLocation $trigger `
                        -InstallCommand $a.Command -InstallationBehaviorType InstallForSystem -LogonRequirementType WhetherOrNotUserLoggedOn `
                        -UserInteractionMode Normal -EstimatedRuntimeMins 30 -MaximumRuntimeMins $MaximumRuntimeMins -AddDetectionClause $clause | Out-Null
                    $to = @{}
                    if ($DistributionPoint) { $to.DistributionPointName = $DistributionPoint }
                    if ($DistributionPointGroup) { $to.DistributionPointGroupName = $DistributionPointGroup }
                    Start-CMContentDistribution -ApplicationName $a.Name @to | Out-Null
                } catch {
                    # Don't leave half an application behind
                    $why = $_
                    Remove-CMApplication -Name $a.Name -Force -ErrorAction SilentlyContinue
                    throw $why
                }
            } finally { Pop-Location }
            Write-Log "Created and distributing: $($a.Name)"
        }
    }

    # ---- Current, last ----
    if ($oldBuild -eq $build) {
        Write-Log "Current already has $build."
    } elseif ($PSCmdlet.ShouldProcess($current, "Swap $oldBuild for $build")) {
        $staging = "$Share\Staging"
        if ((Test-Path -LiteralPath $staging) -and @(Get-ChildItem -LiteralPath $staging -Recurse -File | Where-Object { $_.Name -notin ($manifest.Files.Path | Split-Path -Leaf) })) {
            throw "$staging holds other files. Move them out of the way and run this again."
        }
        Copy-Build $archive $staging
        $kept = $null
        if ($oldBuild) {
            $kept = "$Share\Archive\v$oldBuild"
            if (Test-Path -LiteralPath $kept) { $kept = "$Share\Previous-v$oldBuild" }
            if (Test-Path -LiteralPath $kept) { $kept += "-$(Get-Date -Format yyyyMMdd-HHmmss)" }
            try { [IO.Directory]::Move($current, $kept) }
            catch { throw "Windows won't let me move Current. A client probably has a file open (Get-SmbOpenFile shows which). Wait, then run this again. $($_.Exception.Message)" }
        }
        try { [IO.Directory]::Move($staging, $current) }
        catch {
            $why = $_
            if ($kept) { [IO.Directory]::Move($kept, $current) }
            throw "Couldn't rename Staging. Current is back on $oldBuild. $why"
        }
        Write-Log "Current is now $build.$(if ($kept) { " The old one is in $kept." })"
    }

    # ---- Collection, and who still has an older build ----
    if ($CollectionName) {
        Push-Location "${SiteCode}:"
        try {
            $class = 'SMS_G_System_OFFICE365PROPLUSCONFIGURATIONS'
            $family = "$class.CDNBaseUrl like '%$channel'"
            $join = "from SMS_R_System inner join $class on $class.ResourceId = SMS_R_System.ResourceId"
            $isNew = -not $collection
            if ($collection) {
                Write-Log "Collection already there, left alone: $CollectionName"
            } elseif ($PSCmdlet.ShouldProcess($CollectionName, 'Create the collection')) {
                $daily = New-CMSchedule -RecurInterval Days -RecurCount 1 -Start (Get-Date).Date.AddHours(4)
                $collection = New-CMDeviceCollection -Name $CollectionName -LimitingCollectionId $limit.CollectionID -RefreshType Periodic -RefreshSchedule $daily
                Add-CMDeviceCollectionQueryMembershipRule -CollectionId $collection.CollectionID -RuleName "$($manifest.Office) installed" `
                    -QueryExpression "select SMS_R_System.ResourceId, SMS_R_System.ResourceType, SMS_R_System.Name, SMS_R_System.SMSUniqueIdentifier, SMS_R_System.ResourceDomainORWorkgroup, SMS_R_System.Client $join where $family"
                Write-Log "Created the collection: $CollectionName. It updates once a day."
            }

            # Inventory knows computers that are off. CMPivot knows what is true right now.
            $found = @{}
            $whatIf = $WhatIfPreference; $WhatIfPreference = $false    # reading only, so do it for -WhatIf too
            foreach ($row in Invoke-CMWmiQuery -Option Lazy -Query "select SMS_R_System.Name, $class.VersionToReport $join where $family and SMS_R_System.ResourceId in (select ResourceID from SMS_FullCollectionMembership where CollectionID = '$($limit.CollectionID)')") {
                $found[$row.SMS_R_System.Name] = $row.$class.VersionToReport
            }
            $WhatIfPreference = $whatIf
            $source = 'inventory, which can be days old'
            if ($LiveCheck -and -not $WhatIfPreference) {
                Write-Log 'Asking the computers that are online now'
                try {
                    $live = Get-LiveBuild $limit.CollectionID $channel
                    foreach ($name in $live.Keys) { $found[$name] = $live[$name] }
                    $source = 'inventory and the live check'
                    Write-Log "$($live.Count) with $($manifest.Office) answered."
                } catch { Write-Log "The live check didn't work, so this is from inventory only. $($_.Exception.Message)" }
            }
            $members = $null      # a new collection has no members until MECM has run its query
            if ($collection -and -not $isNew) { $members = @(Get-CMCollectionMember -CollectionId $collection.CollectionID | ForEach-Object Name) }
            $old = @($found.Keys | Where-Object { $found[$_] -and [version]$found[$_] -lt [version]$build } | Sort-Object)
            Write-Log "Computers on an older build: $($old.Count) (from $source)"
            foreach ($name in $old) {
                Write-Log "  $name  $($found[$name])$(if ($null -ne $members -and $members -notcontains $name) { "  NOT in $CollectionName" })"
            }
        } finally { Pop-Location }
    }

    if ($WhatIfPreference) { Write-Log 'WhatIf: nothing was changed.' }
    else { Write-Log 'Done. Nothing is deployed. Test on one machine, deploy the new applications, then retire the old ones.' }
}
catch {
    Write-Log "STOPPED: $($_.Exception.Message)"
    throw
}
