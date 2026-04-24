@echo off
chcp 65001 >nul
echo ====================================
echo   Excel Agent - Starting...
echo ====================================

REM Check if .env exists
if not exist ".env" (
    echo [WARNING] .env file not found, copying from .env.example
    copy .env.example .env
    echo [ACTION]  Please edit .env and set your OPENAI_API_KEY, then restart.
    pause
    exit /b 1
)

REM Start the server
echo [INFO] Starting Excel Agent on http://localhost:5000
python app.py
pause
