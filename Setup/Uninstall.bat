@echo off
echo ============================================
echo   SMART TOOLS: UNINSTALLER
echo ============================================
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Uninstall.ps1"
echo.
echo Press any key to exit...
pause > nul
