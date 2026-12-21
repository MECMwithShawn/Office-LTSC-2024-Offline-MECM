<#
  Runs as the signed-in user, from the "Office Update Notify" scheduled task.
  Asks the MECM client whether the forced Office update is deployed here and not installed yet.
  If so, it shows a notification. It changes nothing and needs no admin rights.
#>
param([string]$AppName = 'Office * Update * (Force)')   # the forced application. * is a wildcard.

# ---- CHANGE THE WORDS HERE --------------------------------------------------
$title    = 'Office update ready'
$body     = 'Save your work first. Office apps close while it updates.'
$deadlineText = 'If you do nothing, it installs after {0}.'
$nowText  = 'Update now'
$outText  = 'When I sign out'
$laterText = 'Remind me later'
# -----------------------------------------------------------------------------

$appId = 'OfficeUpdateNotify'
$app = Get-CimInstance -Namespace root\ccm\ClientSDK -ClassName CCM_Application -ErrorAction SilentlyContinue |
    Where-Object { $_.Name -like $AppName -and $_.InstallState -eq 'NotInstalled' } |
    Sort-Object Deadline | Select-Object -First 1
if (-not $app) { exit 0 }

$esc = { param($t) [Security.SecurityElement]::Escape($t) }
$deadline = ''
if ($app.Deadline) {
    # MECM stores the local time but labels it UTC, so PowerShell shifts it. This undoes the shift.
    $due = $app.Deadline.ToUniversalTime()
    if ($due -gt (Get-Date)) {
        $when = $due.ToString('dddd, MMMM d') + ' at ' + $due.ToString('t')
        $deadline = "<text>$(& $esc ($deadlineText -f $when))</text>"
    }
}
$link = & $esc "softwarecenter:SoftwareID=$($app.Id)"

$xml = @"
<toast scenario="reminder" activationType="protocol" launch="$link">
  <visual><binding template="ToastGeneric">
    <text>$(& $esc $title)</text>
    <text>$(& $esc $body)</text>
    $deadline
  </binding></visual>
  <actions>
    <input id="snooze" type="selection" defaultInput="240">
      <selection id="60" content="In 1 hour"/>
      <selection id="240" content="In 4 hours"/>
      <selection id="1440" content="Tomorrow"/>
    </input>
    <action content="$(& $esc $nowText)" activationType="protocol" arguments="$link"/>
    <action content="$(& $esc $outText)" activationType="system" arguments="dismiss"/>
    <action content="$(& $esc $laterText)" activationType="system" arguments="snooze" hint-inputId="snooze"/>
  </actions>
</toast>
"@
[void][Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime]
[void][Windows.Data.Xml.Dom.XmlDocument, Windows.Data.Xml.Dom, ContentType = WindowsRuntime]
$doc = New-Object Windows.Data.Xml.Dom.XmlDocument
$doc.LoadXml($xml)
$toast = New-Object Windows.UI.Notifications.ToastNotification $doc
$toast.Tag = 'update'; $toast.Group = 'office'      # a new one replaces the old one
[Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($appId).Show($toast)
