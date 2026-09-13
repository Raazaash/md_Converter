@echo off
chcp 65001 >nul
cd /d "%~dp0"
title md_Converter - Markdown to DOCX ^& PDF Converter

echo ========================================================
echo   md_Converter: Modern Graphic Engine ^& DOCX/PDF
echo   (Vazirmatn Persian Typography ^& Mobile/Tablet Themes)
echo ========================================================
echo.

set "PYTHON_CMD="

if exist "%~dp0.venv\Scripts\python.exe" (
    set "PYTHON_CMD=%~dp0.venv\Scripts\python.exe"
) else if exist "%~dp0venv\Scripts\python.exe" (
    set "PYTHON_CMD=%~dp0venv\Scripts\python.exe"
) else (
    where.exe py >nul 2>&1
    if not errorlevel 1 (
        set "PYTHON_CMD=py -3"
    ) else (
        where.exe python >nul 2>&1
        if not errorlevel 1 (
            set "PYTHON_CMD=python"
        )
    )
)

if "%PYTHON_CMD%"=="" (
    echo.
    echo [ERROR] Python interpreter was not found on your system.
    echo         Please install Python and make sure it is added to your PATH.
    pause
    exit /b 1
)

%PYTHON_CMD% "%~dp0md_Converter.py" %*
set "EXIT_CODE=%ERRORLEVEL%"

if %EXIT_CODE% NEQ 0 (
    echo.
    echo [ERROR] Conversion failed.
    pause
    exit /b %EXIT_CODE%
)

set "HAS_GUI=0"
for %%a in (%*) do (
    if /i "%%~a"=="--gui" set "HAS_GUI=1"
    if /i "%%~a"=="--edit" set "HAS_GUI=1"
    if /i "%%~a"=="-e" set "HAS_GUI=1"
)

if %HAS_GUI% EQU 0 (
    if not "%~1"=="" (
        echo.
        pause
    )
)

