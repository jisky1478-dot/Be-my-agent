#!/usr/bin/env bash
# labtrace — 이 PC 안에서만 동작합니다(127.0.0.1). 자료 폴더 기본값: 이 파일 옆 labhome
set -e
cd "$(dirname "$0")"
HOME_DIR="${LABTRACE_HOME:-$PWD/labhome}"
python3 -c "import pptx" 2>/dev/null || { echo "python-pptx 설치(최초 1회, 패키지 내려받기만 함)"; python3 -m pip install --user python-pptx; }
URL=http://127.0.0.1:8765/agent
if command -v xdg-open >/dev/null; then (sleep 1; xdg-open "$URL") >/dev/null 2>&1 &
elif command -v open >/dev/null; then (sleep 1; open "$URL") >/dev/null 2>&1 &
else echo "브라우저에서 $URL 을 여세요"; fi
exec python3 -m labtrace --home "$HOME_DIR" serve --port 8765
