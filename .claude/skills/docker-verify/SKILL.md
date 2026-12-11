---
name: docker-verify
description: labtrace 배포 이미지(Dockerfile)를 빌드하고 컨테이너를 띄워 MCP·스모크 시험을 하는 절차. Dockerfile·cloud-serve·MCP 서버를 바꿨을 때 사용.
---

# Docker 이미지 확인

이 개발 환경에 Docker가 없으면 GitHub Actions의 `docker` 작업 결과로 대신 확인하고, VERIFICATION에 그렇게 적습니다.

1. 빌드(배포 기본값): `docker build -t labtrace:ci .` — `WITH_OFFICE` 기본값 0. 원본 모양 PPT 렌더링을 보려면 `--build-arg WITH_OFFICE=1`(이 이미지는 빌더 검수를 통과하지 못함).
2. **기본 CMD 확인**(배포 그대로: MCP 전용·읽기 전용):
   - `docker run -d --name lt_default -p 8001:8000 labtrace:ci`
   - `/health`는 `"status": "ok"`만, `/`·`/api/state`·`/api/upload`는 404여야 함. `tools/list`는 키 없이 200.
3. **업로드·렌더링 스모크 시험**(웹을 연 상태로 따로 실행):
   - `docker run -d --name lt -p 8000:8000 labtrace:ci python -m labtrace cloud-serve --host 0.0.0.0 --port 8000 --preload-demo`
   - `python scripts/ci_smoke.py --url http://127.0.0.1:8000 --expect simple` (`WITH_OFFICE=1`이면 `--expect render`)
4. 인증 키 강제: `-e LABTRACE_REQUIRE_API_KEY=1 -e LABTRACE_API_KEY=<16자 이상 시험용 값>` → 키 없는 `tools/call` 401, `X-Labtrace-Key` 헤더로 200. 시험용 값은 `ci-key-…`처럼 가짜임이 드러나게 짓습니다(실제 키 금지, `.gitleaks.toml` 허용 목록과 맞춤).
5. 정리: `docker rm -f lt lt_default`

Docker 없이 로컬에서 확인: `python scripts/ci_smoke.py --local` (+ `--render`).
