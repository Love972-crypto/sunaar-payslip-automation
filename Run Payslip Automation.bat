@echo off
setlocal
cd /d "%~dp0"

set "VENV_PY=%~dp0.venv\Scripts\python.exe"
set "VENV_PYW=%~dp0.venv\Scripts\pythonw.exe"

if not exist "%VENV_PY%" (
  call "%~dp0Install Dependencies.bat"
  if errorlevel 1 exit /b 1
)

start "Sunaar Payslip Generator" "%VENV_PYW%" "%~dp0payslip_app.py"
exit /b 0
