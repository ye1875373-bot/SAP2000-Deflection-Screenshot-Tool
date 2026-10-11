@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Starting SAP2000 Deflection Tool...
python main.py
if errorlevel 1 (
    echo.
    echo Application exited with error.
    pause
)
