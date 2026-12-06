@echo off
cd /d "%~dp0"
python -m pip install -r requirements.txt pyinstaller
if errorlevel 1 goto err
python -m PyInstaller --noconfirm --onefile --windowed --name DocPlanner --icon app.ico --add-data "app.ico;." --collect-data docx doc_planner.py
if errorlevel 1 goto err
echo Done: dist\DocPlanner.exe
pause
exit /b
:err
echo Build failed.
pause
