@echo off
setlocal

cd /d "%~dp0"
set "PYTHON=python"

call install_windows_dependencies.bat
if errorlevel 1 exit /b 1

if exist "%LocalAppData%\Programs\Python\Python313\python.exe" (
    set "PYTHON=%LocalAppData%\Programs\Python\Python313\python.exe"
)

set DOC_FORMATTER_NO_AUTO_OPEN=1
start "" /b powershell -NoProfile -WindowStyle Hidden -Command "$url = 'http://127.0.0.1:8765/'; for ($i = 0; $i -lt 60; $i++) { try { Invoke-WebRequest -UseBasicParsing $url | Out-Null; Start-Process $url; break } catch { Start-Sleep -Milliseconds 250 } }"
"%PYTHON%" web_app.py
