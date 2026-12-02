@echo off
chcp 65001 >nul
cd /d "%~dp0"
rem Keep this file ASCII only. With chcp 65001, Korean text in a .bat makes cmd misread lines and the window closes at once.
echo [1/3] Creating Python virtual environment (.venv)
if not exist .venv\Scripts\python.exe (
  python -m venv .venv
  if errorlevel 1 goto nopython
)
echo [2/3] Installing libraries
.venv\Scripts\python -m pip install -q --upgrade pip
.venv\Scripts\python -m pip install -q -r requirements.txt
if errorlevel 1 goto fail
echo [3/3] Preparing data
.venv\Scripts\python sample-data\make_sample.py
where claude >nul 2>nul && echo  - Claude Code: OK || echo  - Claude Code: not found. Run "npm i -g @anthropic-ai/claude-code" then "claude" to log in
where codex >nul 2>nul && echo  - Codex: OK || echo  - Codex: not found (optional). Run "npm i -g @openai/codex" then "codex login"
echo Done. Now run run.bat
pause
exit /b 0

:nopython
echo Python 3.11 or later is required: https://www.python.org/downloads/  (check "Add python.exe to PATH")
pause
exit /b 1

:fail
echo Library install failed. Check the internet connection and run setup.bat again.
pause
exit /b 1
