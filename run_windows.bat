@echo off
rem Double-click to start the Branch Report Consolidator.
rem First run: sets up a private Python environment in .venv (about a minute). Later runs start at once.
cd /d "%~dp0"

set "PY=python"
where py >nul 2>nul && set "PY=py -3"

if exist ".venv\installed.ok" goto start

echo First run: setting up, this takes about a minute...
%PY% -c "import sys; sys.exit(0 if sys.version_info >= (3, 11) else 1)" 2>nul
if errorlevel 1 goto nopython
%PY% -m venv .venv
if errorlevel 1 goto failed
".venv\Scripts\python.exe" -m pip install --quiet --upgrade pip
set "REQ=requirements.txt"
if not exist "%REQ%" set "REQ=..\lib\requirements.txt"
rem (the course submission keeps requirements.txt in lib\)
".venv\Scripts\python.exe" -m pip install --quiet -r "%REQ%"
if errorlevel 1 goto failed
echo ok> ".venv\installed.ok"

:start
start "" ".venv\Scripts\pythonw.exe" app.py %*
exit /b 0

:nopython
echo.
echo Python 3.11 or later is needed. Install it from https://www.python.org/downloads/
echo and tick "Add Python to PATH" during setup. Then double-click this file again.
pause
exit /b 1

:failed
echo.
echo Setting up failed. Check your internet connection and double-click this file again.
pause
exit /b 1
