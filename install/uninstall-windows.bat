@echo off
rem Removes the Smart Analysis Assistant add-in registration.
reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "SmartAnalysisAssistant" /f >nul 2>&1
rmdir /S /Q "%LOCALAPPDATA%\SmartAnalysisAssistant" 2>nul
echo Removed. Restart Excel.
pause
