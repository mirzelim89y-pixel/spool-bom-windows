@echo off
setlocal
cd /d "%~dp0"
py -m pip install -r requirements.txt pyinstaller
if errorlevel 1 goto fail
py -m unittest discover -s tests -v
if errorlevel 1 goto fail
py -m PyInstaller --noconfirm --onedir --windowed --name MIRNEX ^
  --collect-all customtkinter --collect-all pdfplumber --collect-all pdfminer --collect-all pymupdf app.py
if errorlevel 1 goto fail
if not exist "dist\MIRNEX\MIRNEX.exe" goto fail
echo Hazirdir: dist\MIRNEX\MIRNEX.exe
pause
exit /b 0
:fail
echo XETA: Test ve ya build ugursuz oldu.
pause
exit /b 1
