@echo off
setlocal
cd /d "%~dp0"

set "PY_CMD="
where py >nul 2>nul
if not errorlevel 1 call :try_py 3.13
if not errorlevel 1 call :try_py 3.12
if not errorlevel 1 call :try_py 3.11
if not errorlevel 1 call :try_py 3.14
if not errorlevel 1 call :try_py 3

if not defined PY_CMD (
  where python >nul 2>nul
  if not errorlevel 1 set "PY_CMD=python"
)

if not defined PY_CMD (
  echo Python 3 was not found.
  echo Install 64-bit Python 3.11 or newer from https://www.python.org/downloads/windows/
  pause
  exit /b 1
)

echo Creating the private app environment...
%PY_CMD% -m venv ".venv"
if errorlevel 1 goto :error

echo Installing required packages...
".venv\Scripts\python.exe" -m pip install --disable-pip-version-check --upgrade pip
if errorlevel 1 goto :error
".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -r "requirements.txt"
if errorlevel 1 goto :error

echo Installing optional Microsoft Excel PDF support...
".venv\Scripts\python.exe" -m pip install --disable-pip-version-check "pywin32>=306"
if errorlevel 1 (
  echo Warning: Microsoft Excel automation support could not be installed.
  echo The app will still work with its built-in PDF renderer.
)

echo.
echo Installation complete. Double-click "Run Payslip Automation.bat".
pause
exit /b 0

:error
echo.
echo Installation did not complete. Check your internet connection and try again.
pause
exit /b 1

:try_py
if defined PY_CMD exit /b 0
py -%1 -c "import sys" >nul 2>nul
if not errorlevel 1 set "PY_CMD=py -%1"
exit /b 0
