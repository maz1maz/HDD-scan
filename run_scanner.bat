@echo off
title Media Archiver Pro v1.0
cls
echo ==========================================================
echo        Starting Media Archiver Pro (v1.0)...
echo ==========================================================
echo.
python media_archiver_pro.py
if %errorlevel% neq 0 (
    echo.
    echo [x] Something went wrong. Make sure Python is installed and added to PATH!
    pause
)
