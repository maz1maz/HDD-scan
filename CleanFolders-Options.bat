@echo off
chcp 65001 >nul 2>&1
setlocal EnableDelayedExpansion
title Folder Name Cleaner - Options
cd /d "%~dp0"

set "PY="
where py >nul 2>&1 && set "PY=py -3"
if not defined PY where python >nul 2>&1 && set "PY=python"

if not defined PY (
    echo    [!] Python not found.
    pause
    exit /b 1
)

cls
echo.
echo  ============================================================
echo     Folder Name Cleaner  -  Options
echo  ============================================================
echo.
echo     Answer Y or N to each question.
echo.

set "OPTS="

choice /c YN /n /m "     Keep the leading number code?   (Y/N): "
if not errorlevel 2 set "OPTS=!OPTS! --keep-numbers"

choice /c YN /n /m "     Keep season markers (S01)?      (Y/N): "
if not errorlevel 2 set "OPTS=!OPTS! --keep-seasons"

choice /c YN /n /m "     Keep parentheses?               (Y/N): "
if not errorlevel 2 set "OPTS=!OPTS! --keep-parens"

choice /c YN /n /m "     Title Case for English names?   (Y/N): "
if not errorlevel 2 set "OPTS=!OPTS! --title-case"

choice /c YN /n /m "     On conflict, auto-add (2)?      (Y/N): "
if not errorlevel 2 set "OPTS=!OPTS! --auto-number"

echo.
echo  ------------------------------------------------------------
if defined OPTS (echo      Options:!OPTS!) else (echo      Options: defaults)
echo  ------------------------------------------------------------

%PY% "clean_folder_names.py" --interactive!OPTS! %*

pause
endlocal
exit /b 0
