@echo off
title Smart PDF Automation
cd /d "%~dp0"
python main_app.py
if %errorlevel% neq 0 (
    echo.
    echo [ERROR] Aplikasi gagal dijalankan.
    echo Pastikan sudah menjalankan Install_Apps.bat terlebih dahulu.
    pause
)
