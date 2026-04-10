@echo off
setlocal

cd /d "%~dp0"

echo [1/3] Installing dependencies...
python -m pip install -r requirements.txt
if errorlevel 1 goto :error

echo [2/3] Building exe...
python -m PyInstaller --noconfirm --onefile --windowed --name ExcelMergeToSheets excel_merge_to_sheets.py
if errorlevel 1 goto :error

echo [3/3] Done.
echo EXE file: %~dp0dist\ExcelMergeToSheets.exe
pause
exit /b 0

:error
echo Build failed.
pause
exit /b 1
