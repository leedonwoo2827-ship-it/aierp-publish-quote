@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo [1/3] 가상환경 만들기
if not exist .venv ( python -m venv .venv || (echo Python 3.11 이상을 설치하세요 & pause & exit /b 1) )
echo [2/3] 라이브러리 설치
.venv\Scripts\python -m pip install -q --upgrade pip
.venv\Scripts\python -m pip install -q -r requirements.txt || (pause & exit /b 1)
echo [3/3] 가정 데이터 만들기
.venv\Scripts\python sample-data\make_sample.py
where claude >nul 2>nul && echo  - Claude Code 있음 || echo  - Claude Code 없음: npm i -g @anthropic-ai/claude-code 후 claude 로그인
where codex >nul 2>nul && echo  - Codex 있음 || echo  - Codex 없음 (선택): npm i -g @openai/codex 후 codex login
echo 끝. run.bat 을 실행하세요.
pause
