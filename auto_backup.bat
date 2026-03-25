@echo off
chcp 65001 >nul

set BACKUP_DIR=%~dp0backups
set DB_FILE=%~dp0data.db
set TIMESTAMP=%date:~0,4%%date:~5,2%%date:~8,2%

if not exist "%BACKUP_DIR%" mkdir "%BACKUP_DIR%"

:: 备份数据库
copy /Y "%DB_FILE%" "%BACKUP_DIR%\data_%TIMESTAMP%.db" >nul


exit /b 0
