@echo off
title Warehouse Dispatch Sticker Printing System
cd /d "%~dp0"

echo =====================================================================
echo  Starting Warehouse Dispatch Bulk Sticker & Label Printing Software
echo =====================================================================
echo.

REM 1. Try standard python command
where python >nul 2>nul
if %ERRORLEVEL% EQU 0 (
    python main.py
    goto end
)

REM 2. Try py launcher
where py >nul 2>nul
if %ERRORLEVEL% EQU 0 (
    py main.py
    goto end
)

REM 3. Try user's specific local Python 3.13 installation
if exist "C:\Users\digvi\AppData\Local\Programs\Python\Python313-32\python.exe" (
    "C:\Users\digvi\AppData\Local\Programs\Python\Python313-32\python.exe" main.py
    goto end
)

echo ERROR: Could not locate Python executable.
echo Please ensure Python is installed and added to your PATH.
pause

:end
