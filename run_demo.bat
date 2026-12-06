@echo off
REM labtrace demo with synthetic data (separate folder: labhome_demo).
set "LABTRACE_HOME=%~dp0labhome_demo"
set "LABTRACE_DEMO=1"
call "%~dp0run_labtrace.bat"
