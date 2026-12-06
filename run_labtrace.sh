#!/usr/bin/env bash
# labtrace — 이 PC 안에서만 동작합니다(127.0.0.1). 자료 위치 기본값: ~/.local/share/labtrace (LABTRACE_HOME으로 변경)
set -e
cd "$(dirname "$0")"
python3 -c "import pptx, pypdf" 2>/dev/null || { echo "python-pptx·pypdf 설치(최초 1회, 패키지 내려받기만 함)"; python3 -m pip install --user python-pptx pypdf; }
exec python3 -m labtrace app
