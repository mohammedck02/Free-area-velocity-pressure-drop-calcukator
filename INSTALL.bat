@echo off
echo ============================================
echo  SAFID Louver Free Area Calculator - INSTALL
echo ============================================
echo.

REM Check Python
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Python is not installed or not in PATH.
    echo Please install Python 3.10+ from https://www.python.org/downloads/
    echo Make sure to check "Add Python to PATH" during installation.
    pause
    exit /b 1
)

echo [1/2] Python found:
python --version
echo.

echo [2/2] Installing dependencies...
pip install -r requirements.txt
if %errorlevel% neq 0 (
    echo.
    echo [WARN] pip install had issues. Trying with --user flag...
    pip install --user -r requirements.txt
)

echo.
echo ============================================
echo  Installation complete!
echo  Run START.bat to launch the application.
echo ============================================
pause
