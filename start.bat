@echo off
cd /d "%~dp0"
python -m pip install -r requirements.txt
if errorlevel 1 goto err
start "" pythonw doc_planner.py
exit /b
:err
echo Install failed. Check that Python is installed and added to PATH.
pause
