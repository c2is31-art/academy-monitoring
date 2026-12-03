@echo off
setlocal EnableDelayedExpansion
chcp 65001 > nul

set "REPO_DIR=D:\app"
set "LOG_DIR=%REPO_DIR%\logs"
set "LOG_FILE=%LOG_DIR%\crawler_daily.log"

cd /d "%REPO_DIR%"
if not exist "%LOG_DIR%" mkdir "%LOG_DIR%"

set "PY_EXE="
if exist "%LOCALAPPDATA%\Python\pythoncore-3.14-64\python.exe" set "PY_EXE=%LOCALAPPDATA%\Python\pythoncore-3.14-64\python.exe"
if not defined PY_EXE if exist "C:\Users\MEGA\AppData\Local\Python\pythoncore-3.14-64\python.exe" set "PY_EXE=C:\Users\MEGA\AppData\Local\Python\pythoncore-3.14-64\python.exe"
if not defined PY_EXE (
    for /f "delims=" %%P in ('where python 2^>nul') do if not defined PY_EXE set "PY_EXE=%%P"
)

if not defined PY_EXE (
    echo [%date% %time%] [ERROR] Python executable not found. >> "%LOG_FILE%"
    exit /b 1
)

echo ============================================================ >> "%LOG_FILE%"
echo [%date% %time%] [INFO] Pre-syncing remote state before 10:00 AM crawler run... >> "%LOG_FILE%"
git -C "%REPO_DIR%" pull --rebase --autostash origin main >> "%LOG_FILE%" 2>&1

echo [%date% %time%] [INFO] Starting daily competitor crawler (PY=%PY_EXE%) >> "%LOG_FILE%"
set "PYTHONIOENCODING=utf-8"
"%PY_EXE%" "%REPO_DIR%\main.py" --source local_10am %* >> "%LOG_FILE%" 2>&1
set "EXIT_CODE=!errorlevel!"

if "!EXIT_CODE!"=="0" (
    echo [%date% %time%] [OK] Crawler completed cleanly. Syncing history/state to origin/main... >> "%LOG_FILE%"
    git -C "%REPO_DIR%" add crawl_history.json crawl_send_state.json competitor_cumulative_db.csv >> "%LOG_FILE%" 2>&1
    git -C "%REPO_DIR%" commit -m "Auto-update crawl history [skip ci]" >> "%LOG_FILE%" 2>&1
    git -C "%REPO_DIR%" pull --rebase --autostash origin main >> "%LOG_FILE%" 2>&1
    git -C "%REPO_DIR%" push origin main >> "%LOG_FILE%" 2>&1
) else (
    echo [%date% %time%] [ERROR] Crawler exited with code !EXIT_CODE!. >> "%LOG_FILE%"
)

exit /b !EXIT_CODE!
