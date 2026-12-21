<#
  Turns the Office update notification on (or off with -Uninstall). Run as SYSTEM from MECM.
  Detection rule: registry, HKLM\SOFTWARE\OfficeUpdateNotify, value Version, 64-bit.
#>
param([switch]$Uninstall)
$ErrorActionPreference = 'Stop'
$version = '1.0.0'
$dir     = "$env:ProgramFiles\OfficeUpdateNotify"
$key     = 'HKLM:\SOFTWARE\OfficeUpdateNotify'
$toastId = 'HKLM:\SOFTWARE\Classes\AppUserModelId\OfficeUpdateNotify'
$tasks   = 'Office Update Notify', 'Office Update After Sign-out'

foreach ($t in $tasks) { Unregister-ScheduledTask -TaskName $t -Confirm:$false -ErrorAction SilentlyContinue }
if ($Uninstall) {
    foreach ($p in $dir, $key, $toastId) { if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Recurse -Force } }
    exit 0
}

# Program Files, so users can run the scripts but not change them
New-Item -ItemType Directory -Force -Path $dir | Out-Null
foreach ($f in 'Show-OfficeUpdateToast.ps1', 'Start-UpdateAfterSignOut.ps1') { Copy-Item -LiteralPath "$PSScriptRoot\$f" -Destination $dir -Force }

# The name shown on the notification
New-Item -Path $toastId -Force | Out-Null
Set-ItemProperty -Path $toastId -Name DisplayName -Value 'IT Organization'

$ps = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
$arguments = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File'
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Minutes 10)

# 1. The notification: for whoever is signed in, 5 minutes after sign-in and every day at 10
$logon = New-ScheduledTaskTrigger -AtLogOn; $logon.Delay = 'PT5M'
$daily = New-ScheduledTaskTrigger -Daily -At '10:00'
Register-ScheduledTask -TaskName $tasks[0] -Trigger $logon, $daily -Settings $settings `
    -Principal (New-ScheduledTaskPrincipal -GroupId 'S-1-5-32-545' -RunLevel Limited) `
    -Action (New-ScheduledTaskAction -Execute "$env:SystemRoot\System32\conhost.exe" -Argument "--headless `"$ps`" $arguments `"$dir\Show-OfficeUpdateToast.ps1`"") | Out-Null

# 2. The sign-out: Windows writes event 7002 when someone signs out
$class = Get-CimClass -Namespace Root/Microsoft/Windows/TaskScheduler -ClassName MSFT_TaskEventTrigger
$signOut = New-CimInstance -CimClass $class -ClientOnly
$signOut.Enabled = $true
$signOut.Subscription = '<QueryList><Query Id="0" Path="System"><Select Path="System">*[System[Provider[@Name=''Microsoft-Windows-Winlogon''] and EventID=7002]]</Select></Query></QueryList>'
Register-ScheduledTask -TaskName $tasks[1] -Trigger $signOut -Settings $settings `
    -Principal (New-ScheduledTaskPrincipal -UserId 'S-1-5-18' -LogonType ServiceAccount -RunLevel Highest) `
    -Action (New-ScheduledTaskAction -Execute $ps -Argument "$arguments `"$dir\Start-UpdateAfterSignOut.ps1`"") | Out-Null

New-Item -Path $key -Force | Out-Null
Set-ItemProperty -Path $key -Name Version -Value $version      # last, so a failed install is never detected
exit 0
