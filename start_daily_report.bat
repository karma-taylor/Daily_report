@echo off
setlocal
chcp 65001 >nul

cd /d "%~dp0"
set "PORT=8501"
set "STREAMLIT_SUPPRESS_EMAIL_PROMPT=true"

where python >nul 2>nul
if errorlevel 1 (
  echo ERROR: Python is not installed or not in PATH.
  pause
  exit /b 1
)

netstat -ano | findstr /c:":%PORT%" | findstr /c:"LISTENING" >nul
if not errorlevel 1 (
  echo INFO: Port %PORT% is already in use, likely an existing instance.
  echo INFO: Opening http://localhost:%PORT%
  explorer "http://localhost:%PORT%" >nul 2>nul
  endlocal
  exit /b 0
)

echo Starting Daily Report Generator...
echo Open: http://localhost:%PORT%
explorer "http://localhost:%PORT%" >nul 2>nul

python -m streamlit --version >nul 2>nul
if errorlevel 1 (
  echo ERROR: streamlit is not installed. Run: pip install streamlit
  pause
  exit /b 1
)

python -m streamlit run "%~dp0streamlit_app.py" --server.headless false --server.port %PORT%
if errorlevel 1 (
  echo ERROR: Failed to start streamlit.
  pause
  exit /b 1
)

endlocal
exit /b 0

