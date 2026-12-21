@echo off
rem ===========================================================================
rem  Update-Office2024-FromLocalRepo.cmd
rem  Points Click-to-Run Office (LTSC 2021, LTSC 2024, Microsoft 365 Apps) at an internal share, starts Click-to-Run, and
rem  waits for the installed build to change.
rem
rem  WARNING: this tells Click-to-Run to close open Office apps. Unsaved work can
rem  be lost. Start it through one of the two Run- scripts, not by hand:
rem    Run-Office2024Update-IfNoUser.cmd  waits until nobody is signed in (1618)
rem    Run-Office2024Update-Now.cmd       runs /force: skips the user check
rem  Someone can still sign in while the update runs, so use an after-hours deadline.
rem ===========================================================================
setlocal EnableExtensions EnableDelayedExpansion

rem ---- CHANGE THESE ---------------------------------------------------------
rem The build you approved, with the 16.0 in front
set "TargetVersion=16.0.17932.21216"

rem One or more shares. The Office folder must sit directly under each one.
rem Add Repo2, Repo3 and so on for more servers, with no gap in the numbers.
set "Repo1=\\SERVER\Software\Office2024\Current"

rem Which Office this may update: product IDs as Office lists them in
rem ProductReleaseIds, separated by spaces. Anything else is left alone. Examples:
rem   ProPlus2024Volume Standard2024Volume    Office LTSC 2024
rem   ProPlus2021Volume Standard2021Volume    Office LTSC 2021
rem   O365ProPlusRetail O365BusinessRetail    Microsoft 365 Apps
set "AllowedProducts=ProPlus2024Volume Standard2024Volume"

rem How long to wait for the new build. MECM can't install anything else on this
rem computer during that time. Keep it below the maximum run time in MECM.
set "WaitMinutes=60"
rem ---------------------------------------------------------------------------

set "LogDir=%SystemRoot%\Logs\Office2024Update"
set "Log=%LogDir%\Update-Office2024-FromLocalRepo.log"
set "Config=HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration"
set "Policy=HKLM\SOFTWARE\Policies\Microsoft\Office\16.0\Common\OfficeUpdate"
set "C2R=%CommonProgramFiles%\Microsoft Shared\ClickToRun\OfficeC2RClient.exe"
set "REG=%SystemRoot%\System32\reg.exe"
set "FIND=%SystemRoot%\System32\findstr.exe"
set "PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%LogDir%\" mkdir "%LogDir%"

call :log "===== Start. Target %TargetVersion% ====="

rem 1. Is this one of the allowed Office products, 64-bit?
if not exist "%C2R%" call :log "ERROR: Click-to-Run Office is not installed" & exit /b 1
call :read ProductReleaseIds Products
call :read Platform Platform
call :read VersionToReport Installed
if not defined Installed call :log "ERROR: no installed Office version found" & exit /b 1
call :log "Installed: %Installed%  Platform: %Platform%  Products: %Products%"
echo %Products%| "%FIND%" /i "%AllowedProducts%" >nul || (call :log "ERROR: none of %AllowedProducts% is installed. Not updating." & exit /b 1)
if /i not "%Platform%"=="x64" call :log "ERROR: this script is for 64-bit Office" & exit /b 1

rem 2. Already there, or newer? Never move Office backwards.
call :compare "%Installed%"
if "%Cmp%"=="error" call :log "ERROR: could not compare the versions" & exit /b 1
if "%Cmp%"=="current" call :log "Nothing to do. This build is the target or newer." & exit /b 0

rem 3. Find the shares that hold the complete build, and take the fastest ping.
set "Best="
set "BestMs=999999"
set /a N=1
:nextrepo
if not defined Repo%N% goto :picked
call :candidate "!Repo%N%!"
set /a N+=1
goto :nextrepo
:picked
if not defined Best call :log "ERROR: no share has a complete copy of %TargetVersion%" & exit /b 1
call :log "Selected share: %Best%"

rem 4. Set the Office update policy.
call :setreg updatepath REG_SZ "%Best%" || exit /b 1
call :setreg updatetargetversion REG_SZ "%TargetVersion%" || exit /b 1
call :setreg enableautomaticupdates REG_DWORD 1 || exit /b 1
call :setreg officemgmtcom REG_DWORD 0 || exit /b 1

rem 5. Check for users one more time, right before anything gets closed.
if /i "%~1"=="/force" call :log "/force: skipping the user check. Open Office apps will close." & goto :start
"%PS%" -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "%~dp0Check-Session.ps1"
set "RC=%ERRORLEVEL%"
if "%RC%"=="1618" call :log "Someone signed in. Returning 1618." & exit /b 1618
if not "%RC%"=="0" call :log "ERROR: the session check failed with %RC%" & exit /b 1

:start
rem 6. Start the update. This returns before the update is finished.
call :log "Starting Click-to-Run"
"%C2R%" /update user displaylevel=false updatepromptuser=false forceappshutdown=true updatetoversion=%TargetVersion%
call :log "Click-to-Run client returned %ERRORLEVEL%. That only means it started."

rem 7. Wait for the installed build to change.
set /a Tries=WaitMinutes*2
for /l %%i in (1,1,%Tries%) do (
    "%SystemRoot%\System32\ping.exe" -n 31 127.0.0.1 >nul
    call :read VersionToReport Installed
    call :log "Check %%i of %Tries%: installed build is !Installed!"
    call :compare "!Installed!"
    if "!Cmp!"=="current" call :log "SUCCESS: Office is on !Installed!" & exit /b 0
)
call :log "ERROR: still on %Installed% after %WaitMinutes% minutes"
exit /b 1

rem ---------------------------------------------------------------------------
:read
rem  %1 = registry value, %2 = variable to fill
set "%~2="
for /f "tokens=2,*" %%a in ('%REG% query "%Config%" /v %~1 /reg:64 2^>nul ^| %FIND% /i /c:"REG_SZ"') do set "%~2=%%b"
exit /b 0

:compare
rem  Cmp = current (same or newer), older, or error
set "Cmp=error"
for /f %%r in ('%PS% -NoProfile -NonInteractive -Command "try { if ([version]'%~1' -ge [version]'%TargetVersion%') { 'current' } else { 'older' } } catch { 'error' }"') do set "Cmp=%%r"
exit /b 0

:candidate
rem  Drop a trailing backslash. It would break the policy value.
set "Repo=%~1"
if "%Repo:~-1%"=="\" set "Repo=%Repo:~0,-1%"
set "Data=%Repo%\Office\Data"
if not exist "%Data%\v64_%TargetVersion%.cab" call :log "Skipping %Repo%: can't read v64_%TargetVersion%.cab. It is missing, or this computer has no access." & exit /b 0
if not exist "%Data%\%TargetVersion%\i640.cab" call :log "Skipping %Repo%: no i640.cab for this build" & exit /b 0
if not exist "%Data%\%TargetVersion%\stream.x64*.dat" call :log "Skipping %Repo%: no x64 stream files for this build" & exit /b 0
for /f "tokens=1 delims=\" %%s in ("%Repo%") do set "Server=%%s"
rem  A server that blocks ping still counts. It just ranks last.
set "Ms=99999"
for /f %%m in ('%PS% -NoProfile -NonInteractive -Command "$a = Test-Connection '%Server%' -Count 3 -ErrorAction SilentlyContinue | Measure-Object ResponseTime -Average; if ($a.Count) { [int]$a.Average } else { 99999 }"') do set "Ms=%%m"
call :log "Candidate %Repo%: build found, ping %Ms% ms"
if %Ms% lss %BestMs% set "BestMs=%Ms%" & set "Best=%Repo%"
exit /b 0

:setreg
"%REG%" add "%Policy%" /v %~1 /t %~2 /d "%~3" /f /reg:64 >nul 2>&1 || (call :log "ERROR: could not set %~1" & exit /b 1)
call :log "Policy %~1 = %~3"
exit /b 0

:log
>>"%Log%" echo [%DATE% %TIME%] %~1
exit /b 0
