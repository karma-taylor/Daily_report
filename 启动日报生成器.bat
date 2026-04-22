@echo off
setlocal
cd /d "%~dp0"
call "%~dp0start_daily_report.bat"
endlocal
exit /b %errorlevel%
