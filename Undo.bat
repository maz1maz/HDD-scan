@echo off
chcp 65001 >nul 2>&1
setlocal
title Undo / Restore
cd /d "%~dp0"

set "PY="
where py >nul 2>&1 && set "PY=py -3"
if not defined PY where python >nul 2>&1 && set "PY=python"

if not defined PY (
    echo.
    echo    [!] Python not found. Install from https://python.org
    echo.
    pause
    exit /b 1
)

if not exist "clean_folder_names.py" (
    echo.
    echo    [!] clean_folder_names.py not found next to this file.
    echo.
    pause
    exit /b 1
)

cls
%PY% "clean_folder_names.py" --undo-menu %*

echo.
pause
endlocal
exit /b 0
