@echo off
rem Double-click to run the export. The window stays open, so that errors can be read.
setlocal
title Smartsheet Export
cd /d "%~dp0"

if not exist "ss_export.exe" goto unzip
if not exist ".env" goto settings

".\ss_export.exe"
if %errorlevel% neq 0 goto failed

echo.
echo Done. Your files are in the output folder.
goto end

:failed
echo.
echo The export did not finish. The reason is in the lines above.
goto end

:settings
echo There are no settings yet. Double-click settings.bat first.
goto end

:unzip
echo ss_export.exe is not in this folder. If you opened the zip without extracting it:
echo right-click the zip, choose Extract All, and run this from the new folder.

:end
echo.
pause
