@echo off
echo ========================================
echo   Stopping server...
echo ========================================
echo.
taskkill /f /im pythonw.exe 2>nul
if %errorlevel%==0 (
    echo   Server stopped.
) else (
    echo   No running server found.
)
echo.
pause
