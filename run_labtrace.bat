@echo off
setlocal
REM labtrace launcher (runs only on this PC, 127.0.0.1). ASCII only on purpose.
cd /d "%~dp0"
if "%LABTRACE_HOME%"=="" set "LABTRACE_HOME=%~dp0labhome"

set "PY="
py -3 -c "import sys; sys.exit(0 if sys.version_info>=(3,10) else 1)" >nul 2>nul && set "PY=py -3"
if not defined PY python -c "import sys; sys.exit(0 if sys.version_info>=(3,10) else 1)" >nul 2>nul && set "PY=python"
if not defined PY (
  echo [labtrace] ERROR: Python 3.10 or newer was not found.
  echo   Install it from https://www.python.org/downloads/
  echo   and tick "Add python.exe to PATH" in the installer, then run this file again.
  goto end
)
echo [labtrace] Python: %PY%

%PY% -c "import pptx" >nul 2>nul || (
  echo [labtrace] Installing python-pptx - first run only, download only...
  %PY% -m pip install --user python-pptx || goto end
)

if "%LABTRACE_DEMO%"=="1" if not exist "%LABTRACE_HOME%\labtrace.db" (
  echo [labtrace] Building demo data - synthetic data only...
  %PY% -m labtrace --home "%LABTRACE_HOME%" demo >nul || goto end
)

echo [labtrace] Data folder: %LABTRACE_HOME%
echo [labtrace] Opening http://127.0.0.1:8765/agent - keep this window open; close it to stop.
%PY% -m labtrace --home "%LABTRACE_HOME%" serve --port 8765 --open

:end
echo.
echo [labtrace] Stopped. If something went wrong, send the messages above.
pause
