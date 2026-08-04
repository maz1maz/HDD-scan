@echo off
chcp 65001 >nul 2>&1
setlocal
title Folder Name Cleaner
cd /d "%~dp0"

set "PY="
where py >nul 2>&1 && set "PY=py -3"
if not defined PY where python >nul 2>&1 && set "PY=python"

if not defined PY (
    echo.
    echo  ============================================================
    echo    [!] Python not found   /   Python nasb nist
    echo  ============================================================
    echo.
    echo    Install Python 3 from  https://python.org
    echo    IMPORTANT: tick  "Add Python to PATH"  during setup.
    echo.
    pause
    exit /b 1
)

if not exist "clean_folder_names.py" (
    echo.
    echo    [!] clean_folder_names.py not found next to this file.
    echo        Both files must sit in the same folder.
    echo.
    pause
    exit /b 1
)

cls
%PY% "clean_folder_names.py" --interactive %*

if errorlevel 1 pause
endlocal
exit /b 0
