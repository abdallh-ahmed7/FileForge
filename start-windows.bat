@echo off
setlocal
cd /d "%~dp0"
where python >nul 2>nul
if errorlevel 1 (
  echo.
  echo [!] Python not found. Install Python 3.10+ from https://www.python.org/downloads/
  echo     Make sure "Add Python to PATH" is checked during setup.
  echo.
  pause
  exit /b 1
)
if not exist ".venv" (
  echo Creating virtual environment...
  python -m venv .venv
)
call ".venv\Scripts\activate.bat"
python -m pip install --quiet --upgrade pip
python -m pip install --quiet -r requirements.txt
echo Starting FileForge...
python run\run.py
pause
