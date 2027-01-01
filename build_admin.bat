@echo off
setlocal
cd /d "%~dp0"
echo Installing dependencies...
py -3.12 -m pip install -r requirements.txt
if errorlevel 1 goto :fail
echo Building Jarvis.exe with administrator prompt...
py -3.12 -m PyInstaller --noconfirm --clean --onefile --windowed --uac-admin --name Jarvis jarvis.py
if errorlevel 1 goto :fail
echo Done: dist\Jarvis.exe (UAC manifest enabled)
exit /b 0
:fail
echo Build failed.
exit /b 1
