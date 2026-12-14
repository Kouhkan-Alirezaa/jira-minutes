@echo off
setlocal
cd /d "%~dp0"
py -3.12 -m venv .venv
if errorlevel 1 goto failed
call .venv\Scripts\activate.bat
python -m pip install -r requirements-build.txt
if errorlevel 1 goto failed
python -m pytest -q
if errorlevel 1 goto failed
python -m PyInstaller --noconfirm --clean --windowed --name JiraMinutes --collect-all jdatetime main.py
if errorlevel 1 goto failed
set "ISCC_PATH=%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe"
if not exist "%ISCC_PATH%" set "ISCC_PATH=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if not exist "%ISCC_PATH%" (
  echo Portable app created: dist\JiraMinutes\JiraMinutes.exe
  echo Install Inno Setup 6 and run: ISCC installer\JiraMinutes.iss
  exit /b 0
)
"%ISCC_PATH%" installer\JiraMinutes.iss
if errorlevel 1 goto failed
echo Installer created in installer\output
exit /b 0
:failed
echo Build failed. Review the error above.
exit /b 1
