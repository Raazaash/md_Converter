@echo off
chcp 65001 >nul
title md2doc — تبدیل مارک‌دان به Word و PDF

echo ========================================================
echo   md2doc: Markdown to DOCX ^& PDF Converter
echo ========================================================
echo.

python "%~dp0md2doc.py" %*

if %ERRORLEVEL% NEQ 0 (
    echo.
    echo [خطا] اجرای تبدیل با خطا مواجه شد.
    pause
)
