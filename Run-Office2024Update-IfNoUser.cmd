@echo off
rem ===========================================================================
rem  Run-Office2024Update-IfNoUser.cmd
rem  Entry point. This is the installation program in the MECM deployment type.
rem
rem  Exit codes: 0    = Office is on the target build or newer
rem              1    = failed, read the logs
rem              1618 = someone is signed in, MECM tries again later
rem  Logs:       C:\Windows\Logs\Office2024Update
rem ===========================================================================
setlocal EnableExtensions DisableDelayedExpansion

rem If a 32-bit process started this, run it again as 64-bit.
if defined PROCESSOR_ARCHITEW6432 (
    "%SystemRoot%\Sysnative\cmd.exe" /d /c ""%~f0""
    exit /b
)

set "LogDir=%SystemRoot%\Logs\Office2024Update"
set "Log=%LogDir%\Run-IfNoUser.log"
if not exist "%LogDir%\" mkdir "%LogDir%"

call :log "Checking for user sessions"
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "%~dp0Check-Session.ps1"
set "RC=%ERRORLEVEL%"

if "%RC%"=="1618" (
    call :log "A user session blocks the update. Returning 1618 so MECM retries."
    exit /b 1618
)
if not "%RC%"=="0" (
    call :log "The session check failed with %RC%. Not updating. Returning 1."
    exit /b 1
)

call :log "No blocking session. Starting the update script."
call "%~dp0Update-Office2024-FromLocalRepo.cmd"
set "RC=%ERRORLEVEL%"
call :log "Update script returned %RC%."
exit /b %RC%

:log
>>"%Log%" echo [%DATE% %TIME%] %~1
exit /b 0
