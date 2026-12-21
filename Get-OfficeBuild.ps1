<#
.SYNOPSIS
  Step 1 of 2, on the connected machine: downloads an Office build and packs it for the offline side.
.DESCRIPTION
  Writes the Office Deployment Tool XML, runs the download, reads the build number from the files
  Office sent, and saves a file list with SHA-256 hashes. Take the finished v<build> folder to the
  offline side and run Publish-OfficeBuild.ps1 there.
.EXAMPLE
  .\Get-OfficeBuild.ps1 -Office LTSC2024 -OutputPath D:\OfficeBuilds
  Downloads the newest Office LTSC 2024 build.
.EXAMPLE
  .\Get-OfficeBuild.ps1 -Office LTSC2024 -Version 16.0.17932.21216 -OutputPath D:\OfficeBuilds
  Downloads one exact build.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateSet('LTSC2024', 'LTSC2021', 'M365MonthlyEnterprise', 'M365SemiAnnual', 'M365Current')]
    [string]$Office,

    # Where the v<build> folder is created
    [Parameter(Mandatory)][string]$OutputPath,

    # Leave out for the newest build in the channel
    [ValidatePattern('^16\.0\.\d+\.\d+$')][string]$Version,

    # setup.exe from the Office Deployment Tool. Default: next to this script.
    [string]$SetupPath,

    # Match the languages and the product your clients have installed
    [string[]]$Language = 'en-us',
    [string]$ProductId
)
$ErrorActionPreference = 'Stop'

$channels = @{
    LTSC2024              = @('PerpetualVL2024', 'ProPlus2024Volume', 'Office LTSC 2024')
    LTSC2021              = @('PerpetualVL2021', 'ProPlus2021Volume', 'Office LTSC 2021')
    M365MonthlyEnterprise = @('MonthlyEnterprise', 'O365ProPlusRetail', 'Microsoft 365 Apps')
    M365SemiAnnual        = @('SemiAnnual', 'O365ProPlusRetail', 'Microsoft 365 Apps')
    M365Current           = @('Current', 'O365ProPlusRetail', 'Microsoft 365 Apps')
}
$channel, $defaultProduct, $displayName = $channels[$Office]
if (-not $ProductId) { $ProductId = $defaultProduct }
if (-not $SetupPath) { $SetupPath = Join-Path $PSScriptRoot 'setup.exe' }

if (-not (Test-Path -LiteralPath $SetupPath)) {
    throw "setup.exe not found at $SetupPath. Download the Office Deployment Tool from Microsoft and extract it, or use -SetupPath."
}
$SetupPath = (Resolve-Path -LiteralPath $SetupPath).ProviderPath
$sig = Get-AuthenticodeSignature -LiteralPath $SetupPath
if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch 'O=Microsoft Corporation') {
    throw "$SetupPath is not signed by Microsoft (signature: $($sig.Status))."
}

New-Item -ItemType Directory -Force -Path $OutputPath | Out-Null
$OutputPath = (Resolve-Path -LiteralPath $OutputPath).ProviderPath
if ($Version -and (Test-Path -LiteralPath (Join-Path $OutputPath "v$Version"))) {
    throw "$OutputPath\v$Version already exists. Nothing was downloaded."
}

# Download into a work folder first. It gets its final name only when everything checks out.
$work = Join-Path $OutputPath ("_download-" + (Get-Date -Format yyyyMMdd-HHmmss))
New-Item -ItemType Directory -Path $work | Out-Null
$versionAttribute = if ($Version) { " Version=`"$Version`"" } else { '' }
$languages = ($Language | ForEach-Object { "      <Language ID=`"$_`" />" }) -join "`r`n"
$sourcePath = [Security.SecurityElement]::Escape($work)
$xmlPath = "$work.xml"
@"
<Configuration>
  <Add SourcePath="$sourcePath" OfficeClientEdition="64" Channel="$channel"$versionAttribute>
    <Product ID="$ProductId">
$languages
    </Product>
  </Add>
</Configuration>
"@ | Set-Content -LiteralPath $xmlPath -Encoding UTF8

Write-Host "Downloading $displayName ($channel, $(if ($Version) { $Version } else { 'newest build' })). This is several GB and shows no progress."
$run = Start-Process -FilePath $SetupPath -ArgumentList '/download', "`"$xmlPath`"" -Wait -PassThru
if ($run.ExitCode -ne 0) { throw "setup.exe returned $($run.ExitCode). Its log is in $env:TEMP. The unfinished download is in $work." }

# Read the build from the files, so nobody has to type it.
$cabs = @(Get-ChildItem -LiteralPath "$work\Office\Data" -Filter 'v64_*.cab' -ErrorAction SilentlyContinue)
if ($cabs.Count -ne 1 -or $cabs[0].Name -notmatch '^v64_(16\.0\.\d+\.\d+)\.cab$') {
    throw "Expected one v64_<build>.cab in $work\Office\Data and found $($cabs.Count)."
}
$build = $Matches[1]
if ($Version -and $build -ne $Version) { throw "Asked for $Version, but the download is $build." }
$data = "$work\Office\Data\$build"
$streams = @('x-none') + $Language | ForEach-Object { "$data\stream.x64.$_.dat" }
foreach ($file in @("$data\i640.cab") + $streams) {
    if (-not (Test-Path -LiteralPath $file)) { throw "The download is incomplete: $file is missing." }
}

Write-Host "Build $build. Hashing the files."
$files = @(Get-ChildItem -LiteralPath "$work\Office" -Recurse -File | ForEach-Object {
    [pscustomobject]@{
        Path   = $_.FullName.Substring($work.Length + 1)
        Length = $_.Length
        SHA256 = (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash
    }
})
[pscustomobject]@{
    Office = $displayName; Version = $build; Channel = $channel; ProductId = $ProductId
    Language = @($Language); Downloaded = (Get-Date -Format s); Files = $files
} | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath "$work\build.json" -Encoding UTF8

$final = Join-Path $OutputPath "v$build"
if (Test-Path -LiteralPath $final) { throw "$final already exists, so you already have the newest build. The new copy is in $work." }
Rename-Item -LiteralPath $work -NewName "v$build"
Remove-Item -LiteralPath $xmlPath

$gb = [math]::Round(($files | Measure-Object Length -Sum).Sum / 1GB, 2)
Write-Host "Ready: $final ($($files.Count) files, $gb GB)"
Write-Host 'Copy that whole folder to the offline side, then run Publish-OfficeBuild.ps1.'
