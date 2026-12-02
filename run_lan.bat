@echo off
chcp 65001 >nul
cd /d "%~dp0"
rem Keep this file ASCII only (see setup.bat). Korean messages are printed by app\server.py.
if not exist .venv\Scripts\python.exe call setup.bat
if not exist .venv\Scripts\python.exe exit /b 1
if not exist data\*.xlsx .venv\Scripts\python sample-data\make_sample.py
.venv\Scripts\python app\server.py --lan --open
if errorlevel 1 pause
