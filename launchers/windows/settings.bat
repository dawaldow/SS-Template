@echo off
rem Double-click to fill in or change your token and Asset IDs. The first time, this makes .env from env.example.
setlocal
cd /d "%~dp0"

if exist ".env" goto open
if not exist "env.example" goto unzip
copy "env.example" ".env" >nul

:open
start "" notepad ".env"
goto end

:unzip
echo env.example is not in this folder. If you opened the zip without extracting it:
echo right-click the zip, choose Extract All, and run this from the new folder.
echo.
pause

:end
