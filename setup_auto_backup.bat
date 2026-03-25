@echo off
chcp 65001 >nul
echo ========================================
echo   设置每天自动备份（每天 08:00）
echo ========================================
echo.

schtasks /create /tn "采购管理系统-每日备份" /tr "\"%~dp0auto_backup.bat\"" /sc daily /st 08:00 /f

if %errorlevel%==0 (
    echo.
    echo   自动备份任务已创建！
    echo   每天 08:00 自动备份数据库
    echo   备份文件保存在 backups 目录
    echo   自动保留最近30天的备份
) else (
    echo.
    echo   创建失败，请右键以管理员身份运行！
)
echo.
pause
