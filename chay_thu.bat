@echo off
cd /d "%~dp0"
py -3.12 -m venv .venv
.venv\Scripts\python -m pip install -q -r requirements.txt
start "" .venv\Scripts\pythonw app.py
