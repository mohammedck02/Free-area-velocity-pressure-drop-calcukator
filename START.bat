@echo off
echo Starting SAFID Louver Free Area Calculator...
cd /d "%~dp0"
python louver_calculator.py
if %errorlevel% neq 0 (
    echo.
    echo [ERROR] Application failed to start.
    echo Make sure you ran INSTALL.bat first.
    pause
)
