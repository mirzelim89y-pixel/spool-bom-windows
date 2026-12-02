@echo off
setlocal
cd /d "%~dp0"
py -m pip install -r requirements.txt
if errorlevel 1 goto fail
py app.py
if errorlevel 1 goto fail
exit /b 0
:fail
echo XETA: Proqram acilmadi.
pause
exit /b 1
