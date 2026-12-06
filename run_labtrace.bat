@echo off
setlocal
REM labtrace with a visible console (for troubleshooting). Normal use: the desktop icon.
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

%PY% -m labtrace app
:end
echo.
echo [labtrace] Stopped. If something went wrong, send the messages above.
pause
