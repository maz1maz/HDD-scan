@echo off
chcp 65001 >nul 2>&1
setlocal
title Fix Duplicate Folders
cd /d "%~dp0"

set "PY="
where py >nul 2>&1 && set "PY=py -3"
if not defined PY where python >nul 2>&1 && set "PY=python"

if not defined PY (
    echo    [!] Python not found. Install from https://python.org
    pause
    exit /b 1
)

if "%~1"=="" (
    cls
    echo.
    echo  ============================================================
    echo     Resolve duplicate folders
    echo  ============================================================
    echo.
    echo     Drag the folder onto this window and press Enter.
    echo.
    set /p "TARGET=  Path:  "
) else (
    set "TARGET=%~1"
)

if not defined TARGET exit /b 0

%PY% "clean_folder_names.py" --fix-duplicates "%TARGET%"

echo.
pause
endlocal
exit /b 0
