@echo off
title Build Standalone EXE - Warehouse Dispatch Sticker Printer
cd /d "%~dp0"

echo =========================================================================
echo  Building Standalone Windows Executable (.exe) for Production Deployment
echo =========================================================================
echo.

REM 1. Detect Python
set "PY_CMD="

if exist "C:\Users\digvi\AppData\Local\Programs\Python\Python313-32\python.exe" (
    set "PY_CMD=C:\Users\digvi\AppData\Local\Programs\Python\Python313-32\python.exe"
) else (
    where python >nul 2>nul
    if %ERRORLEVEL% EQU 0 (
        set "PY_CMD=python"
    ) else (
        where py >nul 2>nul
        if %ERRORLEVEL% EQU 0 (
            set "PY_CMD=py"
        )
    )
)

if "%PY_CMD%"=="" (
    echo ERROR: Python not found on this system.
    echo Please install Python and ensure it is available in PATH.
    pause
    exit /b 1
)

echo Using Python: %PY_CMD%
echo.

REM 2. Run PyInstaller using spec file
echo Compiling application with PyInstaller...
"%PY_CMD%" -m PyInstaller "StickerPrintingSoftware.spec" --noconfirm --clean

if %ERRORLEVEL% NEQ 0 (
    echo.
    echo =========================================================================
    echo ERROR: Build failed. Please check the error messages above.
    echo =========================================================================
    pause
    exit /b 1
)

echo.
echo =========================================================================
echo BUILD SUCCESSFUL!
echo =========================================================================
echo Executable generated at:
echo   %~dp0dist\WarehouseStickerPrinter.exe
echo.
echo DEPLOYMENT INSTRUCTIONS FOR OTHER PCs:
echo 1. Copy 'dist\WarehouseStickerPrinter.exe' to any folder on the target PC.
echo 2. Run 'WarehouseStickerPrinter.exe'.
echo 3. Click 'SQL Server Config' (or click the SQL status pill at top right)
echo    to enter the target PC's SQL Server IP/hostname and credentials.
echo 4. Click 'Test Connection', then 'Save & Connect'.
echo    The settings are stored in 'db_config.json' next to the exe.
echo =========================================================================
echo.
pause
