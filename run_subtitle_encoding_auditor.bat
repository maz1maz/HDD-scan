@echo off
title Subtitle Encoding Auditor v1.0
cls
echo ==========================================================
echo        Starting Subtitle Encoding Auditor (v1.0)...
echo ==========================================================
echo.
python subtitle_encoding_auditor.py
if %errorlevel% neq 0 (
    echo.
    echo [x] Something went wrong. Make sure Python is installed and added to PATH!
    pause
)
