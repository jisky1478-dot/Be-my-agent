@echo off
setlocal
REM labtrace demo with synthetic data, kept in a separate folder (labhome_demo).
cd /d "%~dp0"
set "PY="
py -3 -c "import sys; sys.exit(0 if sys.version_info>=(3,10) else 1)" >nul 2>nul && set "PY=py -3"
if not defined PY python -c "import sys; sys.exit(0 if sys.version_info>=(3,10) else 1)" >nul 2>nul && set "PY=python"
if not defined PY (
  echo [labtrace] ERROR: Python 3.10 or newer was not found.
  echo   Install it from https://www.python.org/downloads/
  echo   and tick "Add python.exe to PATH" in the installer, then run this file again.
  goto end
)
%PY% -c "import pptx, pypdf" >nul 2>nul || (
  echo [labtrace] Installing python-pptx and pypdf - first run only, download only...
  %PY% -m pip install --user python-pptx pypdf || goto end
)

if not exist "%~dp0labhome_demo\labtrace.db" (
  echo [labtrace] Building demo data - synthetic data only...
  %PY% -m labtrace --home "%~dp0labhome_demo" demo >nul || goto end
)
%PY% -m labtrace --home "%~dp0labhome_demo" app
:end
echo.
pause
