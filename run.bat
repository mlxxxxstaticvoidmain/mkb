@echo off
setlocal
cd /d "%~dp0"

set "PY=python"
where py >nul 2>&1 && set "PY=py -3"

echo === MKB Act Generator ===
echo Installing dependencies...
%PY% -m pip install --disable-pip-version-check -r requirements.txt
if errorlevel 1 goto fail

echo.
echo Starting application...
%PY% app.py
if errorlevel 1 goto fail
exit /b 0

:fail
echo.
echo Could not start the application.
echo Make sure Python 3.10 or newer is installed and available in PATH.
pause
exit /b 1
