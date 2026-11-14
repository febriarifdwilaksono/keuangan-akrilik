@echo off
cd /d "%~dp0"
set PY=%LOCALAPPDATA%\Programs\Python\Python311\python.exe
if not exist "%PY%" set PY=py -3
if not exist ".venv\Scripts\python.exe" %PY% -m venv .venv
".venv\Scripts\python.exe" -m pip install -q -r requirements.txt
if not exist DATA mkdir DATA
if not exist HASIL mkdir HASIL
".venv\Scripts\python.exe" -m pytest -q tests
pause
