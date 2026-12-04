@echo off
setlocal
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Please right-click uninstall.bat and select "Run as administrator".
    pause
    exit /b 1
)

set "REGASM=%SystemRoot%\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"
set "DLL=%~dp0OutdoorAds.AddIn.dll"

if not exist "%DLL%" (
    echo [ERROR] OutdoorAds.AddIn.dll not found next to uninstall.bat.
    pause
    exit /b 1
)

echo Unregistering OutdoorAds.AddIn (64-bit COM)...
"%REGASM%" /u "%DLL%"
echo.
echo [OK] Unregistration completed.
pause
