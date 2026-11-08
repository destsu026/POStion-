@echo off
setlocal
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe py -m venv .venv
.venv\Scripts\python.exe -m pip install --upgrade pip
.venv\Scripts\python.exe -m pip install -r requirements.txt
if errorlevel 1 (
  echo.
  echo Dependency installation failed.
  pause
  exit /b 1
)
.venv\Scripts\python.exe -m PyInstaller --noconfirm --clean --windowed --onefile --name "POStation 0.0.1b" --add-data "templates;templates" --add-data "static;static" --collect-all webview --collect-all pandas --collect-all openpyxl app.py
if errorlevel 1 (
  echo.
  echo Build failed. Review the error above.
  pause
  exit /b 1
)
echo.
echo Build complete: dist\POStation 0.0.1b.exe
echo Copy this single EXE file to the target Windows computer.
pause
