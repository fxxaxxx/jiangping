@echo off
chcp 65001 >nul
echo ========================================
echo   Purchase Management System
echo ========================================
echo.
echo   Checking dependencies...
pip install -r requirements.txt -q
echo.

:: Get local IP
for /f "tokens=2 delims=:" %%a in ('ipconfig ^| findstr /c:"IPv4"') do (
    set "IP=%%a"
    goto :found
)
:found
set IP=%IP: =%

start /b pythonw app.py

echo ========================================
echo   Server started!
echo.
echo   Local:   http://localhost:5001
echo   Network: http://%IP%:5001
echo.
echo   To stop: run stop.bat
echo ========================================
echo.
pause
