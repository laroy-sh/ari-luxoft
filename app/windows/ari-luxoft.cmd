@echo off
rem Launcher of the Luxoft fork of Azure Resource Inventory on Windows.
rem It finds PowerShell 7 and starts the guided run that lies two folders up, passing its arguments on.
rem The installer and the Scoop manifest both use this file. It has no labels and no multi-line blocks,
rem so it behaves the same whichever line endings a download left it with.
setlocal
for %%I in ("%~dp0..\..") do set "ARI_ROOT=%%~fI"
set "ARI_PWSH="
for %%P in (pwsh.exe) do set "ARI_PWSH=%%~$PATH:P"
if not defined ARI_PWSH if exist "%ProgramFiles%\PowerShell\7\pwsh.exe" set "ARI_PWSH=%ProgramFiles%\PowerShell\7\pwsh.exe"
if not defined ARI_PWSH if exist "%ProgramW6432%\PowerShell\7\pwsh.exe" set "ARI_PWSH=%ProgramW6432%\PowerShell\7\pwsh.exe"
if defined ARI_LUXOFT_PWSH set "ARI_PWSH=%ARI_LUXOFT_PWSH%"
if not defined ARI_PWSH echo PowerShell 7 was not found. Install it with "winget install --id Microsoft.PowerShell --source winget" or from https://aka.ms/powershell-release?tag=stable and start again.
if not defined ARI_PWSH exit /b 1
"%ARI_PWSH%" -NoLogo -NoProfile -File "%ARI_ROOT%\app\Start-ARILuxoft.ps1" %*
exit /b %ERRORLEVEL%
