@echo off
setlocal
cd /d "%~dp0"
where py >nul 2>&1
if %ERRORLEVEL%==0 (
 set "PY=py -3"
) else (
 set "PY=python"
)
if not exist ".venv\Scripts\python.exe" (
 echo Setting up private Python environment...
 %PY% -m venv .venv
 if errorlevel 1 (
  echo Python 3.10 or newer required. Install it from python.org and rerun.
  pause
  exit /b 1
 )
)
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (
 echo Could not install required packages.
 pause
 exit /b 1
)
".venv\Scripts\python.exe" app.py
if errorlevel 1 pause
