@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe call setup.bat
if not exist data\*.xlsx .venv\Scripts\python sample-data\make_sample.py
echo 사내망 공유 모드입니다. 방화벽 창이 뜨면 [개인 네트워크] 허용을 누르세요.
echo 창을 닫으면 프로그램이 꺼집니다. 최소화해 두세요.
.venv\Scripts\python app\server.py --lan --open
