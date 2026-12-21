@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul
set PYTHONUTF8=1
where python >nul 2>nul
if errorlevel 1 (
  echo Python not found. Install Python 3.11 or later and add to PATH.
  pause
  exit /b 1
)
python -c "import pandas,numpy,openpyxl,matplotlib,yfinance,requests; from zoneinfo import ZoneInfo; ZoneInfo('America/New_York')" >nul 2>nul
if errorlevel 1 (
  echo Installing required Python packages...
  python -m pip install -r factors_requirements.txt
  if errorlevel 1 (
    echo Package installation failed. Check Internet access or Python version.
    pause
    exit /b 1
  )
)
python factors_app.py
if errorlevel 1 pause
