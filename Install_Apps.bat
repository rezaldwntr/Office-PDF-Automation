@echo off
title Install Smart PDF Automation - Dependencies
echo ============================================
echo  Smart PDF Automation - Instalasi Library
echo  by rezaldwntr
echo ============================================
echo.

:: Check Python
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Python tidak ditemukan!
    echo Silakan install Python dari https://python.org
    pause
    exit /b 1
)

echo [OK] Python ditemukan
echo.
echo Menginstall dependencies...
echo.

python -m pip install --upgrade pip
python -m pip install -r requirements.txt

if %errorlevel% neq 0 (
    echo.
    echo [ERROR] Instalasi gagal. Coba jalankan sebagai Administrator.
    pause
    exit /b 1
)

echo.
echo ============================================
echo  Instalasi SELESAI!
echo ============================================
echo.
echo Sekarang jalankan Run_App.bat untuk memulai aplikasi.
pause
