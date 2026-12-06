@echo off
chcp 65001 >nul
REM labtrace — 이 PC 안에서만 동작합니다. 자료 폴더(기본: 이 파일 옆 labhome)를 바꾸려면 LABTRACE_HOME을 지정하세요.
cd /d "%~dp0"
if "%LABTRACE_HOME%"=="" set LABTRACE_HOME=%~dp0labhome
where py >nul 2>nul && (set PY=py -3) || (set PY=python)
%PY% -c "import pptx" 2>nul || (echo python-pptx 설치^(최초 1회, 패키지 내려받기만 함^) & %PY% -m pip install --user python-pptx)
start "" http://127.0.0.1:8765/agent
%PY% -m labtrace --home "%LABTRACE_HOME%" serve --port 8765
pause
