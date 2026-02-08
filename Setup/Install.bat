@echo off
echo ============================================
echo   SMART TOOLS: ONE-CLICK INSTALLER
echo ============================================
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Register.ps1"
echo.
echo Press any key to exit...
pause > nul
