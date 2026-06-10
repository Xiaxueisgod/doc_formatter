@echo off
setlocal

cd /d "%~dp0"
set "PYTHON=python"

if exist "%LocalAppData%\Programs\Python\Python313\python.exe" (
    set "PYTHON=%LocalAppData%\Programs\Python\Python313\python.exe"
)

"%PYTHON%" -c "import sys" >nul 2>&1
if errorlevel 1 (
    echo Python was not found. Installing Python 3.13 with winget...
    where winget >nul 2>&1
    if errorlevel 1 (
        echo.
        echo ERROR: winget is unavailable.
        echo Install Python 3.10 or newer from:
        echo https://www.python.org/downloads/windows/
        echo During installation, select "Add Python to PATH".
        pause
        exit /b 1
    )

    winget install --exact --id Python.Python.3.13 --scope user --accept-package-agreements --accept-source-agreements
    if errorlevel 1 (
        echo.
        echo ERROR: Python installation failed.
        pause
        exit /b 1
    )

    set "PYTHON=%LocalAppData%\Programs\Python\Python313\python.exe"
)

echo Installing Python dependencies...
"%PYTHON%" -m pip install -r requirements.txt
if errorlevel 1 (
    echo.
    echo ERROR: Dependency installation failed.
    echo Check the network connection and run this file again.
    pause
    exit /b 1
)

echo.
echo Windows dependencies are ready.
exit /b 0
