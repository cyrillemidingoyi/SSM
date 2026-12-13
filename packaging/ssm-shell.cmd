@echo off
rem Opens a command prompt in which `ssm` is a command.
rem
rem Double-click this file. Nothing is installed, nothing outside this
rem window is changed, and there is nothing to undo: the PATH is set for
rem this window only and disappears when it closes.
rem
rem A .cmd rather than the .ps1 one might expect, because PowerShell's
rem ExecutionPolicy refuses an unsigned script downloaded from the
rem internet by default.
rem
rem %~dp0 is this file's own folder, so moving or renaming the folder
rem breaks nothing: ssm.exe and data\workbooks travel with it.
setlocal
set "PATH=%~dp0;%PATH%"
cd /d "%USERPROFILE%"
echo.
echo   ssm is ready in this window.
echo.
echo   Results are written under the current folder, now %USERPROFILE%.
echo.
echo   Try:  ssm list
echo         ssm run SSM_nlm_layer --out .\essai
echo         ssm --help
echo.
cmd /k
