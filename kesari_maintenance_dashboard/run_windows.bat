@echo off
cd /d "%~dp0"
where py >nul 2>nul
if errorlevel 1 (echo Python 3 is not installed. Install Python from https://www.python.org/downloads/ and select Add Python to PATH. & pause & exit /b 1)
py -m venv .venv
call .venv\Scripts\activate
python -m pip install --upgrade pip
pip install -r requirements.txt
python app.py
pause
