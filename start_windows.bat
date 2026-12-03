@echo off
cd /d "%~dp0"
python -c "import flask, openpyxl" >nul 2>&1
if errorlevel 1 (
 echo Install dependencies first: python -m pip install -r requirements.txt
 goto done
)
if not exist admin.json (
 python configure_admin.py
 if errorlevel 1 goto done
)
python app.py
:done
pause
