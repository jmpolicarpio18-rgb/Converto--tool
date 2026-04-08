@echo off
setlocal enabledelayedexpansion

REM AFC SME Tool
REM Double-click this file to run the converter

cd /d "%~dp0"

set REQUIRED_PYTHON_MAJOR=3
set REQUIRED_PYTHON_MINOR=12
set REQUIRED_PYTHON=%REQUIRED_PYTHON_MAJOR%.%REQUIRED_PYTHON_MINOR%

REM Try to find the required Python version
set PYTHON_EXE=

if "!PYTHON_EXE!"=="" (
    if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" (
        set PYTHON_EXE=%LOCALAPPDATA%\Programs\Python\Python312\python.exe
    ) else if exist "C:\Program Files\Python312\python.exe" (
        set PYTHON_EXE=C:\Program Files\Python312\python.exe
    ) else if exist "%LOCALAPPDATA%\Microsoft\WindowsApps\python3.12.exe" (
        set PYTHON_EXE=%LOCALAPPDATA%\Microsoft\WindowsApps\python3.12.exe
    )
)

REM If not found yet, check python executables in PATH and keep only the required version
if "!PYTHON_EXE!"=="" (
    for /f "delims=" %%i in ('where python 2^>nul') do (
        "%%i" -c "import sys; raise SystemExit(0 if sys.version_info[:2] == (%REQUIRED_PYTHON_MAJOR%, %REQUIRED_PYTHON_MINOR%) else 1)" >nul 2>&1
        if not errorlevel 1 (
            set PYTHON_EXE=%%i
            goto :python_found
        )
    )
)

:python_found

REM If still not found, show error
if "!PYTHON_EXE!"=="" (
    echo Error: Python is not installed or not found in PATH
    echo.
    echo This tool requires Python %REQUIRED_PYTHON%.
    echo Please install Python %REQUIRED_PYTHON% from: https://www.python.org
    echo.
    pause
    exit /b 1
)

REM echo Using Python: !PYTHON_EXE!
echo.
echo   ____ ___  _   ___     _______ ____ _____ ___
echo  / ___/ _ \| \ | \ \   / / ____|  _ \_   _/ _ \
echo | |  | | | |  \| |\ \ / /|  _| | |_) || || | | |
echo | |__| |_| | |\  | \ V / | |___|  _ < | || |_| |
echo  \____\___/|_| \_|  \_/  |_____|_| \_\|_| \___/
echo.
echo Running AFC SME Tool...
echo Please wait...
echo.

REM Check if required packages are installed
"!PYTHON_EXE!" -c "import pypdfium2, pypdf, tkinter, PIL, win32com.client" >nul 2>&1
if %errorlevel% neq 0 (
    echo Installing required packages...
    "!PYTHON_EXE!" -m pip install -r "%~dp0requirements.txt" -q
    echo.
)

REM Run the Python script
"!PYTHON_EXE!" "%~dp0pdf_to_jpg.py"

if %errorlevel% neq 0 (
    echo.
    echo An error occurred. Press any key to close this window.
    pause
    exit /b 1
)
