@echo off
cd /d "%~dp0"
call .venv\Scripts\activate.bat
pip install pyinstaller -q
pyinstaller --noconfirm calculator.spec
echo.
echo Готово: dist\Kalkulyator-peni.exe
pause
