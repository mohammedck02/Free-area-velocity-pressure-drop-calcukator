@echo off
echo ============================================
echo  SAFID Louver Calculator - BUILD .EXE
echo ============================================
echo.

pip install pyinstaller >nul 2>&1

echo Building standalone executable...
pyinstaller --onefile --windowed --name "SAFID_Louver_Calculator" louver_calculator.py

echo.
if exist "dist\SAFID_Louver_Calculator.exe" (
    echo ============================================
    echo  BUILD SUCCESSFUL!
    echo  Executable: dist\SAFID_Louver_Calculator.exe
    echo ============================================
) else (
    echo [ERROR] Build failed. Check output above.
)
pause
