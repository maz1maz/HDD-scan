@echo off
title SRT Subtitle Auditor v1.0
cls
echo ==========================================================
echo        Starting SRT Subtitle Auditor (v1.0)...
echo ==========================================================
echo.
python srt_auditor.py
if %errorlevel% neq 0 (
    echo.
    echo [x] Something went wrong. Make sure Python is installed and added to PATH!
    pause
)
