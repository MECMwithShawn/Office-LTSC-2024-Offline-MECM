<#
  Runs as SYSTEM when someone signs out. Asks MECM to run the polite Office update now,
  instead of waiting for its next retry. The polite update checks for signed-in users itself.
#>
param([string]$AppName = 'Office * Update *')

$log = "$env:SystemRoot\Logs\Office2024Update\Notify.log"
New-Item -ItemType Directory -Force -Path (Split-Path $log) | Out-Null
function Write-Log($t) { Add-Content -LiteralPath $log -Value "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] $t" }

# If this is a shutdown or restart, the computer is gone before this ends and nothing starts.
Start-Sleep -Seconds 60

$app = Get-CimInstance -Namespace root\ccm\ClientSDK -ClassName CCM_Application -ErrorAction SilentlyContinue |
    Where-Object { $_.Name -like $AppName -and $_.Name -notlike '*(Force)' -and $_.InstallState -eq 'NotInstalled' } |
    Select-Object -First 1
if (-not $app) { Write-Log 'Sign-out: no Office update is waiting.'; exit 0 }
Write-Log "Sign-out: asking MECM to run $($app.Name)"
try {
    $r = Invoke-CimMethod -Namespace root\ccm\ClientSDK -ClassName CCM_Application -MethodName Install -ErrorAction Stop -Arguments @{
        Id = $app.Id; Revision = $app.Revision; IsMachineTarget = $app.IsMachineTarget
        EnforcePreference = [uint32]0; Priority = 'High'; IsRebootIfNeeded = $false
    }
    Write-Log "MECM answered $($r.ReturnValue)"
} catch { Write-Log "ERROR: $($_.Exception.Message)"; exit 1 }
