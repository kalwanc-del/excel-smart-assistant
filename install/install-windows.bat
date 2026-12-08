@echo off
chcp 65001 >nul
setlocal
rem Installs the Smart Analysis Assistant add-in for Excel 365 on Windows (current user only).
set "DIR=%LOCALAPPDATA%\SmartAnalysisAssistant"
set "MANIFEST=%DIR%\manifest.prod.xml"
set "URL=https://kalwanc-del.github.io/excel-smart-assistant/manifest.prod.xml"

if not exist "%DIR%" mkdir "%DIR%"

if exist "%~dp0manifest.prod.xml" (
  copy /Y "%~dp0manifest.prod.xml" "%MANIFEST%" >nul
) else (
  powershell -NoProfile -Command "Invoke-WebRequest -UseBasicParsing -Uri '%URL%' -OutFile '%MANIFEST%'"
)

if not exist "%MANIFEST%" (
  echo Could not get manifest.prod.xml. Put it next to this file and run again.
  pause
  exit /b 1
)

reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "SmartAnalysisAssistant" /t REG_SZ /d "%MANIFEST%" /f >nul
if errorlevel 1 (
  echo Registration failed.
  pause
  exit /b 1
)

echo.
echo Done. Close Excel completely, then open it again.
echo The "Analyze Data" button will appear on the Home tab.
echo.
pause
