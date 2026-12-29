@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

echo.
echo   ============================================================
echo    Mr Network  -  Device Check   v1.0
echo   ============================================================
echo.

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0MrNetwork-DeviceCheck.ps1" %*

echo.
echo   Done. Press any key to close this window.
pause >nul
endlocal
