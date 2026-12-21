@echo off
REM Build Folder2PDF.exe (single file, no Python needed on target PC)
cd /d "%~dp0"
python -m pip install -r requirements.txt pyinstaller
pyinstaller --noconfirm --onefile --windowed --name Folder2PDF run.py
echo.
echo Xong: dist\Folder2PDF.exe
pause
