@echo off
set SHELL=powershell.exe
where /q pwsh.exe && set SHELL=pwsh.exe
%SHELL% -NoProfile -ExecutionPolicy Bypass -File "%~dp0build.ps1" %*
exit /b %ERRORLEVEL%
