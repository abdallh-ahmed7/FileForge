@echo off
setlocal enableextensions
cd /d "%~dp0\..\.."

echo ============================================
echo   FileForge - Windows build
echo ============================================
echo.

where python >nul 2>nul
if errorlevel 1 (
  echo [!] Python 3.10+ was not found.
  echo     Install it from https://www.python.org/downloads/
  echo     Tick "Add Python to PATH" during setup, then run this file again.
  echo.
  pause
  exit /b 1
)

if not exist ".venv" (
  echo Creating virtual environment...
  python -m venv .venv || goto :fail
)
call ".venv\Scripts\activate.bat"

echo Installing dependencies...
python -m pip install --quiet --upgrade pip
python -m pip install --quiet -r requirements.txt pyinstaller || goto :fail

echo.
echo Building FileForge.exe (one file, no console window)...
pyinstaller --clean --noconfirm --workpath build\pyinstaller --distpath dist run\fileforge.spec || goto :fail
if not exist "dist\FileForge.exe" goto :fail
echo   done: dist\FileForge.exe

set "PF86=%ProgramFiles(x86)%"
if "%PF86%"=="" set "PF86=%ProgramFiles%"
set "ISCC=%PF86%\Inno Setup 6\ISCC.exe"

if not exist "%ISCC%" (
  echo.
  echo [!] Inno Setup 6 was not found, so the installer was skipped.
  echo     Install it from https://jrsoftware.org/isdl.php and run this file again.
  echo     The portable exe above already works on its own.
  goto :done
)

echo.
echo Building the installer...
"%ISCC%" build\windows\FileForge.iss || goto :fail
echo   done: build\windows\Output\FileForge-Setup.exe

:done
echo.
echo ============================================
echo   Finished
echo   portable:  dist\FileForge.exe
echo   installer: build\windows\Output\FileForge-Setup.exe
echo ============================================
echo.
pause
exit /b 0

:fail
echo.
echo [!] Build failed. Scroll up for the error message.
echo.
pause
exit /b 1
