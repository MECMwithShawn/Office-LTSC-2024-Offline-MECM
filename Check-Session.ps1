<#
    Check-Session.ps1
    Decides whether Office can be updated without closing someone's work.

    Blocks on:  any signed-in session that is not disconnected (a locked PC counts)
                any session disconnected for less than $MaxDisconnectedMinutes
    Exit codes: 0 = clear   1618 = blocked   1 = the check failed

    An older disconnected session can still hold unsaved work. Pick a limit you
    can live with, or use 0 to block on every disconnected session.
#>
param(
    [int]$MaxDisconnectedMinutes = 5760,    # 4 days
    [string]$LogPath = "$env:SystemRoot\Logs\Office2024Update\Check-Session.log"
)
$ErrorActionPreference = 'Stop'

function Write-Log([string]$Text) {
    Add-Content -LiteralPath $LogPath -Value ('[{0:yyyy-MM-dd HH:mm:ss}] {1}' -f (Get-Date), $Text)
}

function Test-BlockingSession($Session, [int]$Limit) {
    # State 4 is Disconnected. DisconnectedMinutes is -1 when Windows reports no time.
    if ($Session.State -ne 4) { return $true }
    if ($Limit -le 0 -or $Session.DisconnectedMinutes -lt 0) { return $true }
    return ($Session.DisconnectedMinutes -lt $Limit)
}

function Get-UserSession {
    # Windows Terminal Services API. Unlike quser, its output doesn't change with the display language.
    Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Runtime.InteropServices;
public class UserSession { public int Id; public int State; public double DisconnectedMinutes; }
public static class Wts {
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    struct SessionInfo { public int Id; public IntPtr Station; public int State; }
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    struct Info {
        public int State; public int Id; public int B1; public int B2; public int B3; public int B4; public int B5; public int B6;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string Station;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 17)] public string Domain;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 21)] public string User;
        public long Connect; public long Disconnect; public long LastInput; public long Logon; public long Current;
    }
    [DllImport("wtsapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool WTSEnumerateSessionsW(IntPtr server, int reserved, int version, out IntPtr list, out int count);
    [DllImport("wtsapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool WTSQuerySessionInformationW(IntPtr server, int id, int cls, out IntPtr buffer, out int bytes);
    [DllImport("wtsapi32.dll")] static extern void WTSFreeMemory(IntPtr p);

    public static List<UserSession> Get() {
        var found = new List<UserSession>();
        IntPtr list; int count;
        if (!WTSEnumerateSessionsW(IntPtr.Zero, 0, 1, out list, out count)) throw new Win32Exception();
        try {
            int size = Marshal.SizeOf(typeof(SessionInfo));
            for (int i = 0; i < count; i++) {
                var s = (SessionInfo)Marshal.PtrToStructure(new IntPtr(list.ToInt64() + i * size), typeof(SessionInfo));
                if (s.Id == 0 || s.State == 6) continue;   // services session, listeners
                IntPtr buffer; int bytes;
                if (!WTSQuerySessionInformationW(IntPtr.Zero, s.Id, 24, out buffer, out bytes)) {
                    int err = Marshal.GetLastWin32Error();
                    if (err == 2 || err == 7022) continue;  // the session ended while we were looking
                    throw new Win32Exception(err);
                }
                try {
                    var x = (Info)Marshal.PtrToStructure(buffer, typeof(Info));
                    if (String.IsNullOrEmpty(x.User)) continue;   // sign-in screen, nobody there
                    double minutes = (x.Disconnect > 0 && x.Current >= x.Disconnect)
                        ? TimeSpan.FromTicks(x.Current - x.Disconnect).TotalMinutes : -1;
                    found.Add(new UserSession { Id = s.Id, State = x.State, DisconnectedMinutes = minutes });
                } finally { WTSFreeMemory(buffer); }
            }
        } finally { WTSFreeMemory(list); }
        return found;
    }
}
'@
    [Wts]::Get()
}

try {
    $folder = Split-Path -Parent $LogPath
    if (-not (Test-Path -LiteralPath $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }

    $blocked = $false
    $sessions = @(Get-UserSession)
    Write-Log "Signed-in sessions: $($sessions.Count). Disconnected limit: $MaxDisconnectedMinutes minutes."
    foreach ($s in $sessions) {
        $block = Test-BlockingSession $s $MaxDisconnectedMinutes
        $what = if ($s.State -ne 4) { 'active or locked' } elseif ($s.DisconnectedMinutes -lt 0) { 'disconnected, time unknown' } else { 'disconnected for {0:N0} minutes' -f $s.DisconnectedMinutes }
        Write-Log ('Session {0}: {1}. {2}' -f $s.Id, $what, $(if ($block) { 'BLOCKS the update' } else { 'allowed' }))
        if ($block) { $blocked = $true }
    }
    if ($blocked) { Write-Log 'Result: 1618'; exit 1618 }
    Write-Log 'Result: 0'
    exit 0
}
catch {
    try { Write-Log "The check failed: $($_.Exception.Message)" } catch { }
    exit 1
}
