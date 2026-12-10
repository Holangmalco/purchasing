@echo off
set PYTHONIOENCODING=utf-8
set STREAMLIT_BROWSER_GATHER_USAGE_STATS=false
chcp 65001 > nul
cd /d "%~dp0"

netstat -ano | findstr ":8501 " | findstr "LISTENING" > nul 2>&1
if %errorlevel%==0 (
    echo 이미 구매추출기 로컬 서버가 실행 중입니다. 브라우저를 엽니다...
    start "" "http://127.0.0.1:8501"
    exit /b 0
)

echo ===================================================
echo   구매추출기 로컬 서버를 시작합니다... (내 PC 전용)
echo   브라우저가 자동으로 열립니다 (http://127.0.0.1:8501)
echo   * 이 검은 창을 닫으면 로컬 서버가 종료됩니다.
echo ===================================================
python -m streamlit run app.py --server.address 127.0.0.1 --server.port 8501
pause
