@echo off
REM Windows ucun SpoolBOM.exe yaradir (dist\SpoolBOM.exe)
py -m pip install -r requirements.txt pyinstaller
py -m PyInstaller --noconfirm --onefile --windowed --name SpoolBOM ^
  --collect-all customtkinter --collect-all pdfplumber --collect-all pdfminer --collect-all pymupdf app.py
echo.
echo Hazirdir: dist\SpoolBOM.exe
pause
