@echo off
chcp 65001 >nul

set BACKUP_DIR=%~dp0backups
set DB_FILE=%~dp0data.db
set TIMESTAMP=%date:~0,4%%date:~5,2%%date:~8,2%_%time:~0,2%%time:~3,2%%time:~6,2%
set TIMESTAMP=%TIMESTAMP: =0%

if not exist "%BACKUP_DIR%" mkdir "%BACKUP_DIR%"

copy "%DB_FILE%" "%BACKUP_DIR%\data_%TIMESTAMP%.db" >nul

echo ========================================
echo   备份完成！
echo   文件: backups\data_%TIMESTAMP%.db
echo ========================================
pause
