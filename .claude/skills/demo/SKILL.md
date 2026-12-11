---
name: demo
description: 합성 데모 데이터로 labtrace를 띄워 보는 절차(로컬 웹 앱·CLI·배포용 프리로드). 화면 확인, 시연 준비, 기능을 직접 써 볼 때 사용.
---

# 데모 실행

모든 데모는 합성 데이터입니다. 실제 자료를 데모 홈에 넣지 않습니다.

- **Windows, 명령어 없이**: `run_demo.bat` 더블클릭 → `labhome_demo` 생성 후 브라우저에 앱이 열림.
- **CLI로 데모 홈 만들기**: `LABTRACE_NOW=2026-12-07T10:00:00 python -m labtrace --home labhome demo`
  - 찾기 `find m2` · 고칠 곳 `where --row m2` · 가정 미리 보기 `where --version v1 --set m4.value=25` · 정리 `brief cookie` / `brief --week this` (모두 `python -m labtrace --home labhome …`)
  - 웹: `python -m labtrace --home labhome serve` → `http://127.0.0.1:8765/`
- **배포와 같은 프리로드**: `python -m labtrace --home labhome_cloud preload-demo` 후 `python -m labtrace --home labhome_cloud verify`. 서버는 `python -m labtrace --home labhome_cloud cloud-serve --host 127.0.0.1 --port 8000 --preload-demo` (웹까지 보려면 `--mcp-only` 없이).
- 화면 확인은 Playwright(Chromium)로 스크린숏과 `pageerror`·`console.error` 0건을 봅니다.

데모 홈 폴더(`labhome*`)는 `.gitignore`에 있습니다. 커밋하지 않습니다.
