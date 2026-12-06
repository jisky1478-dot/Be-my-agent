@echo off
setlocal
REM labtrace one-time setup: creates a desktop + Start menu shortcut (hotkey Ctrl+Alt+L).
REM After this, just double-click the "labtrace" icon. Nothing is sent outside this PC.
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

%PY% -m labtrace install --launch || goto end
echo.
echo [labtrace] Done. Use the desktop icon or press Ctrl+Alt+L from anywhere.
echo [labtrace] Keep this folder where it is: the shortcut runs the program from here.
:end
echo.
pause
