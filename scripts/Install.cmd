@echo off
setlocal
set "PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if exist "%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe" set "PS=%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe"
for %%i in ("%~dp0.") do set "SRC=%%~fi"
"%PS%" -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\install-addin.ps1" -Source "%SRC%"
if errorlevel 1 exit /b 1
echo.
echo MarkdownAddIn add-in installed. Restart OneNote to load it.
