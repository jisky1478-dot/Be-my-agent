---
name: builder-deploy
description: Be My Agent 빌더(builder.be-myagent.ai)에 labtrace MCP 서버를 등록·배포하는 절차. 빌더 릴리즈, 운영자 검수, MCP 카드 설정을 물을 때 사용.
---

# 빌더 배포

화면 단계·시스템 프롬프트·시연 시나리오의 원본은 `docs/COMPETITION_GUIDE.md`입니다. 여기에는 순서와 실수하기 쉬운 점만 둡니다.

1. 배포 전 `test`·`docker-verify` 스킬이 통과했는지, GitHub Actions가 초록인지 확인.
2. 배포 브랜치에 푸시(빌더는 지정한 브랜치를 빌드). 브랜치 이름은 GUIDE Step 1 참고.
3. 빌더 `리소스 → MCP Server → Git 소스 빌드`: Dockerfile 경로 `Dockerfile`, 컨테이너 포트 **8000**, **빌드 인자 넣지 않음**(`WITH_OFFICE=0` 유지), 환경 변수 이름 `PORT`·`PATH`·`AGENTFLOW_*`·`KUBERNETES_*` 금지.
4. 인증 키: 빌더 **시크릿**에 `LABTRACE_API_KEY`(16자 이상)와 `LABTRACE_REQUIRE_API_KEY=1`. MCP 카드 헤더는 `X-Labtrace-Key`(플랫폼 게이트웨이가 `x-api-key`·`Authorization`을 덮어쓰기 때문). 키 값은 저장소·문서·채팅에 쓰지 않습니다.
5. `릴리즈 생성 → 운영자 검수 → 배포하기` → `운영 중` 확인. 에이전트 릴리즈는 MCP 서버가 `운영 중`이어야 만들 수 있습니다.
6. Playground에서 GUIDE의 재현 질문으로 확인하고 결과를 `docs/VERIFICATION.md`에 남깁니다. 빌더에 접속할 수 없는 환경이면 "미검증"으로 적습니다.

검수 반려 시: 반려 사유(취약점 ID 등)를 `docs/DECISIONS.md`에 쟁점으로 남기고 대응을 결정합니다.
