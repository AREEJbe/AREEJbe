@echo off
chcp 65001 >nul
cd /d "%~dp0"
set /p SRC=Folder path (e.g. D:\Projects): 
echo.
echo 1 = Preview only (no files moved)
echo 2 = Move files
set /p MODE=Choose 1 or 2: 
if "%MODE%"=="2" (
  powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0organize-projects.ps1" -Source "%SRC%" -Apply
) else (
  powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0organize-projects.ps1" -Source "%SRC%"
)
pause
