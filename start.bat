@echo off
chcp 65001 >nul
cls

echo ========================================
echo   Opinion.trade Dashboard
echo ========================================
echo.

REM Check if Python is installed
python --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python not found!
    echo.
    echo Please install Python from https://www.python.org/
    pause
    exit /b 1
)

REM Create virtual environment if it doesn't exist
if not exist "venv" (
    echo [INFO] Creating virtual environment...
    python -m venv venv
    echo [OK] Virtual environment created!
    echo.
)

REM Activate virtual environment
echo [INFO] Activating virtual environment...
call venv\Scripts\activate.bat

REM Check if Flask is installed
python -c "import flask" >nul 2>&1
if errorlevel 1 (
    echo [INFO] Installing dependencies...
    pip install -r requirements.txt
    echo [OK] Dependencies installed!
    echo.
)

REM Create data directory if it doesn't exist
if not exist "data" mkdir data

REM Start the dashboard
echo ========================================
echo Starting Dashboard...
echo ========================================
echo.
echo Open in browser: http://localhost:5000
echo.
echo Press Ctrl+C to stop
echo.

python app.py

pause
