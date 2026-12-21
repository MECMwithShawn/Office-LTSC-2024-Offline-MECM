@echo off
rem ===========================================================================
rem  Run-Office2024Update-Now.cmd
rem  Entry point for the forced update. Installation program of a separate MECM
rem  application. It does NOT wait for users: open Office apps close, with no
rem  warning, and unsaved work can be lost. Use it with an after-hours deadline,
rem  or for machines nobody works on. For the polite version use
rem  Run-Office2024Update-IfNoUser.cmd.
rem
rem  Exit codes: 0    = Office is on the target build or newer
rem              1    = failed, read the logs
rem  Logs:       C:\Windows\Logs\Office2024Update
rem ===========================================================================
setlocal EnableExtensions DisableDelayedExpansion

rem If a 32-bit process started this, run it again as 64-bit.
if defined PROCESSOR_ARCHITEW6432 (
    "%SystemRoot%\Sysnative\cmd.exe" /d /c ""%~f0""
    exit /b
)

set "LogDir=%SystemRoot%\Logs\Office2024Update"
set "Log=%LogDir%\Run-Now.log"
if not exist "%LogDir%\" mkdir "%LogDir%"

call :log "Forced update: not checking for users."
call "%~dp0Update-Office2024-FromLocalRepo.cmd" /force
set "RC=%ERRORLEVEL%"
call :log "Update script returned %RC%."
exit /b %RC%

:log
>>"%Log%" echo [%DATE% %TIME%] %~1
exit /b 0
