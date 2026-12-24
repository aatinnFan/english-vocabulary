@echo off
chcp 65001 >nul
echo ========================================
echo   英文單字朗讀學習系統
echo   Vocabulary Learning App
echo ========================================
echo.

:: 自動切換到 start.bat 所在的目錄（不寫死路徑）
cd /d "%~dp0"

echo 正在啟動伺服器...
echo 請稍候，瀏覽器將自動開啟
echo.
echo 關閉此視窗即停止伺服器
echo ========================================

:: 檢查 Python 是否存在
python --version >nul 2>&1
if errorlevel 1 (
    echo.
    echo [錯誤] 找不到 Python，請先安裝 Python 3.x
    echo 下載網址: https://www.python.org/downloads/
    pause
    exit /b 1
)

:: 檢查 Flask 是否安裝，若無則自動安裝
python -c "import flask" >nul 2>&1
if errorlevel 1 (
    echo.
    echo [提示] 正在自動安裝必要套件 flask...
    python -m pip install flask openpyxl --proxy http://t1wsg.wneweb.com.tw:8080
    if errorlevel 1 (
        echo 公司 Proxy 安裝失敗，嘗試直接安裝...
        python -m pip install flask openpyxl
    )
)

:: 啟動伺服器
start "" "http://localhost:5678"
python server.py

pause
