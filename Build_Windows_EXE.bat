@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
 echo Run Start_Windows.bat once before building an executable.
 pause
 exit /b 1
)
".venv\Scripts\python.exe" -m pip install pyinstaller
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --windowed --onedir --name DatasheetPartGenerator --add-data "examples;examples" app.py
if errorlevel 1 (
 echo Build failed.
 pause
 exit /b 1
)
echo EXE located at dist\DatasheetPartGenerator\DatasheetPartGenerator.exe
pause
