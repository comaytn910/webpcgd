@echo off
chcp 65001 > nul
cd /d "%~dp0"
set "PCGD_PY=python"
if exist "%~dp0..\.venv\Scripts\python.exe" set "PCGD_PY=%~dp0..\.venv\Scripts\python.exe"
"%PCGD_PY%" -c "import flask, waitress, openpyxl" >nul 2>nul
if not errorlevel 1 goto PREPARE
"%PCGD_PY%" -m pip install -r requirements.txt
if errorlevel 1 goto FAILED
:PREPARE
echo Flask PCGD: http://localhost:8502
start "" http://localhost:8502
"%PCGD_PY%" app.py
:FAILED
pause
