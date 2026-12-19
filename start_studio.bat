@echo off
setlocal
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo Creating virtual environment in .venv ...
    python -m venv .venv
    ".venv\Scripts\python.exe" -m pip install --upgrade pip
    ".venv\Scripts\pip.exe" install -r requirements.txt
    ".venv\Scripts\playwright.exe" install chromium
)

echo Starting FlipPulse Studio at http://localhost:8502 ...
start "" "http://localhost:8502"
".venv\Scripts\python.exe" -m streamlit run app.py
