@echo off
setlocal

cd /d "%~dp0"
set PYINSTALLER_CONFIG_DIR=%CD%\.pyinstaller-cache

python -m pip install -r requirements.txt
if errorlevel 1 exit /b 1

python -m PyInstaller --clean --onefile --console --name word_formatter --distpath dist --workpath build --specpath . word_formatter.py
if errorlevel 1 exit /b 1

echo.
echo Build complete: %CD%\dist\word_formatter.exe
