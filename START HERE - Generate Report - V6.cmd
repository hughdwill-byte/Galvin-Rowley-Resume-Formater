@echo off
setlocal EnableExtensions
cd /d "%~dp0"

echo Galvin-Rowley Shortlist Report Generator - V6
echo =================================================
echo Source file expected: gre-shortlist-full-report.docx
echo.

set "PYTHON_CMD="
py --version >nul 2>&1
if not errorlevel 1 set "PYTHON_CMD=py"
if not defined PYTHON_CMD (
    python --version >nul 2>&1
    if not errorlevel 1 set "PYTHON_CMD=python"
)

if not defined PYTHON_CMD (
    echo ERROR: Python was not found.
    echo Install Python 3 from python.org or the Microsoft Store, then run this again.
    echo.
    pause
    exit /b 1
)

echo Using Python command: %PYTHON_CMD%
echo.
%PYTHON_CMD% run_formatter.py
set "RESULT=%ERRORLEVEL%"
echo.
if not "%RESULT%"=="0" (
    echo The report was not generated. Open formatter_run_log.txt for details.
) else (
    echo Finished successfully.
)
echo.
pause
exit /b %RESULT%
