@echo off
setlocal
set "SCRIPT_DIR=%~dp0"
for %%I in ("%SCRIPT_DIR%..\..") do set "PROJECT_DIR=%%~fI"
cd /d "%PROJECT_DIR%"

if not exist "data" mkdir "data"
if not exist ".next\BUILD_ID" (
  call npm.cmd run build > "data\server.log" 2>&1
)

call npm.cmd run start >> "data\server.log" 2>&1
