@echo off
REM Build Work2PDF.exe (single file, no Python needed on target PC)
cd /d "%~dp0"
python -m pip install -r requirements.txt pyinstaller
pyinstaller --noconfirm --onefile --windowed --name Work2PDF run.py
echo.
echo Xong: dist\Work2PDF.exe
pause
