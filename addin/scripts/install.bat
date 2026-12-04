@echo off
setlocal
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Please right-click install.bat and select "Run as administrator".
    pause
    exit /b 1
)

set "REGASM=%SystemRoot%\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"
set "DLL=%~dp0OutdoorAds.AddIn.dll"

if not exist "%REGASM%" (
    echo [ERROR] 64-bit .NET Framework 4.8 RegAsm not found at: %REGASM%
    pause
    exit /b 1
)

if not exist "%DLL%" (
    echo [ERROR] OutdoorAds.AddIn.dll not found next to install.bat.
    pause
    exit /b 1
)

echo Registering OutdoorAds.AddIn (64-bit COM)...
"%REGASM%" /codebase "%DLL%"
if %errorlevel% neq 0 (
    echo [ERROR] Registration failed.
    pause
    exit /b 1
)

echo.
echo [OK] OutdoorAds.AddIn registered successfully.
echo Restart SOLIDWORKS to see the "Outdoor Ads" toolbar/menu.
pause
