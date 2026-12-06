# 검증 기록

## v0.9 — 원본 모양 PPT 미리 보기 · 업로드 진행률 · 캘린더 · 구간 정리 개편 (2026-12-06)
명령: `pytest -q` → 159 통과, 2 건너뜀(기존과 같은 선택 시험). 새 시험: `tests/test_render.py`, `tests/test_calendar_period.py`.
측정 환경: Linux, 이 개발 환경(LibreOffice·poppler 설치됨). 시험 파일: 직접 만든 40장·50 MB PPTX(사진·표·병합 셀), 276쪽 글 PDF.

| 시험 | 기대값 | 관측값 | 결과 |
|---|---|---|---|
| 기존 미리 보기 문제 재현 | 원본과 다른 부분 확인 | 표가 슬라이드 오른쪽 밖으로 잘림, 병합 셀·셀 색·표 스타일(파란 머리글·줄무늬) 사라짐 | 문제 확인 |
| LibreOffice 렌더링 | 표 스타일·병합·셀 색이 원본대로 | 같음(Chromium 화면 확인) | 통과 |
| 숨긴 슬라이드 | 3장 중 1장 숨김 → PDF 2쪽, 번호 매핑 | 2쪽, 슬라이드 3 → 2쪽 | 통과 |
| 원본 보존 | 변환 전후 원본 바이트 동일, 자료함 사본 = 보낸 바이트, 수정 시각 보존 | 같음 | 통과 |
| 캐시 경로 접근 | sha 형식이 아니면(`../../…`) 404 | 같음 | 통과 |
| 변환 시간 | 50 MB·40장 PPTX | 7.6초(첫 변환), 이후 캐시 | 측정 |
| 업로드 서버 처리 | 50 MB PPTX / 276쪽 PDF | 0.50초 / 약 9초(pypdf) → 0.93초(30쪽 초과 PDF만 pdftotext, 쪽 수 확인 포함) | 개선 |
| 업로드 진행률 | 80 Mbps 제한에서 4개(57 MB) | 진행 중 38%·9.1 MB/s·남은 4초 표시, 6.9초에 완료, `.ppt`는 보내기 전에 '미지원' | 통과 |
| 동시 업로드 | 새 폴더에 6개 동시 저장 | 6개 모두 추가, 자료함 등록 1건(경쟁 없음) | 통과 |
| 캘린더 | 2026-11 달력, 18일 PDF 1·27일 엑셀 1, 읽지 못한 파일·수정일 기준 표시 | 같음 | 통과 |
| 구간 정리 | 날짜별 흐름, PPT 제목 흐름, 엑셀 `경도(N): 10~19 (평균 14.5, n=6)`, '확인할 점'에 읽기 실패 파일 | 같음 | 통과 |
| PDF 띄어쓰기 | pdftotext·pypdf 7.x는 글꼴 경계에 공백을 넣음('11 월 20 일') → 작은 PDF는 pypdf, 그리고 확실한 모양만 `tidy_ko_spacing`으로 되돌림 | '11월 20일'(pypdf 6.17·7.3·pdftotext 모두) | 통과 |
| 화면 오류 | 홈·캘린더·날짜 클릭·기간 정리·자료함·PPT 미리 보기·업로드에서 `pageerror`·`console.error` | 0건 | 통과 |

**GitHub Actions에서 실제로 실행한 확인** (`.github/workflows/verify.yml`, `scripts/ci_smoke.py`)

| 작업 | 결과 | 비고 |
|---|---|---|
| Docker `WITH_OFFICE=1` | 빌드 성공, 이미지 218 MB, 빌드 49초. 스모크 시험 통과 | 나눔 글꼴 5종 확인. 빌드 때 PPT 4개 미리 변환(실패 0) → 미리 보기 0.1초. 처음 보는 PPT 업로드 → 실행 중 LibreOffice 변환·JPEG 0.4초 |
| Docker `WITH_OFFICE=0` | 빌드 성공, 이미지 58 MB, 빌드 18초. 9/9 통과 | 엔진 없음 고지 + 단순 재현 |
| Windows(windows-latest, Python 3.12) | 한글 이름 업로드(한글·공백 홈 경로, 바이트 동일) 6/6. LibreOffice 설치 후 11/11 | soffice가 PATH에 없어도 `C:\Program Files\LibreOffice\program\soffice.exe`를 자동으로 찾음. Windows 서버엔 pdftoppm이 없어 PDF 보기로 대체되는 경로까지 확인 |
| Windows 전체 테스트 | 처음 1건 실패 → 고침 | 원인은 Windows가 아니라 새로 설치된 pypdf 7.3: 글꼴 경계에 공백을 넣음('11 월 20 일'). `tidy_ko_spacing`으로 확실한 모양만 되돌려 pypdf 6.17·7.3 결과가 같아짐(두 버전 모두 전체 테스트 통과) |

**아직 실행하지 못한 것(정직하게 남김)**
- PowerPoint로 PDF 변환(PowerShell COM): GitHub의 Windows 서버에는 Office가 없어 확인 불가. PowerPoint가 설치된 사용자 PC에서 확인해야 함.
- 시험 메모: 이 환경의 Chromium은 로캘이 비어 있으면 한글 이름 파일을 파일 선택 창으로 넘기지 못했다(`LANG=C.UTF-8`에서는 정상). 앱 문제가 아니라 시험 환경 문제로 판단.

---

## v0.8.1 — UX/UI 전면 개편 · 구간별 문서 내용 종합 정리 · 에이전트 워크스페이스 (2026-12-06)
**사용자 피드백 5건 해결**:
1. **맨 처음 화면(홈) 이동 부재** → 상단 브랜드 로고(`#btn-home`), `홈` 탭(`#tab-home`), 각 작업 패널 내 `← 홈` 버튼 추가.
2. **자료 추가 버튼 부재** → `cloud-serve` 기본값을 `readonly_web=False`로 전환해 `+ 자료 추가`(`#b-add`) 및 드래그앤드롭 색인(`/api/upload`)을 기본 활성화(원격 보안이 필요한 `/api/shutdown`·`/api/open`·`/api/open-library`는 여전히 403 차단, 읽기 전용 강제는 `--readonly-web` 옵션으로 분리).
3. **존재 이유가 모호한 상단 하드코딩 칩(`다음 주 마감`, `지난 주 일정`, `쿠키 경도`, `한천 겔`) 제거** → 상단 잡동사니 칩을 전면 제거하고 목적 중심 5개 탭(`홈`, `에이전트 대화`, `구간 내용 정리`, `영향 · 시뮬레이션`, `자료함`)으로 재설계.
4. **자료 찾기 외 에이전트 기능·일정 구간 내용 정리 부재** → `brief.period_content_brief()` 및 MCP `brief_schedule(..., include_content=True)` 확장으로 지정 기간의 **PDF·PPT·엑셀 문서 본문 + 실험 수치/정정 + 특이사항**을 한 번에 종합 요약하고 근거 미리보기를 자동 연결. 멀티턴 **에이전트 대화**(`#sec-agent`), 전용 **구간 내용 종합 정리** 빌더(`#sec-period`, `/api/period`), 노코드 **오류 영향 · What-if 시뮬레이터**(`#sec-impact`, `/api/whatif`) 추가.
5. **UX/UI 개선** → 좌측 에이전트 작업 공간 + 우측 실시간 근거 미리보기(PPT 슬라이드·엑셀 행·보고서 차트·PDF 쪽 강조) 분할 레이아웃 적용, Chromium(Playwright) 4개 핵심 화면 검증(`pageerror`·`console.error` 0건).

---

## v0.8 — Be My Agent 빌더 연동 · Streamable HTTP MCP · 데모 프리로드 (2026-12-06)
명령: `LABTRACE_MCP_PYTHON=<venv>/bin/python pytest -q` → 전체 통과(`tests/test_cloud_mcp.py` 6개 추가 + 공식 MCP Python SDK 2.3.0 `stdio`·`Streamable HTTP` 양방향 상호운용 포함).

| 시험 | 기대값 | 관측값 | 결과 |
|---|---|---|---|
| 프리로드(`ensure_demo`) | 빈 홈에서 `cookie`(v1 승인·v2 초안) + `gel`(g1 승인) + 엑셀·PPT·PDF 색인 구축, 재호출 시 `created=False`(멱등), `verify` 통과 | 같음 | 통과 |
| 기준일 고정 | `LABTRACE_NOW` 미지정 시 `2026-12-07T10:00:00` 기본 고정 → 심사 기간(12/15~12/18) 재실행 시에도 동일 주간 일정 반환 | 같음 | 통과 |
| MCP Streamable HTTP | `POST /mcp` 요청 200 JSON, 알림(`notifications/initialized`) 202 빈 본문, `GET /mcp`(`Accept: text/event-stream`) 405, `DELETE` 200, `OPTIONS` 204 CORS, 파싱 오류 400 `-32700` | 같음 | 통과 |
| 공식 SDK 상호운용 | MCP Python SDK 2.3.0 `streamable_http_client`로 `2025-11-25` `initialize` + 도구 6개 호출 및 `2026-07-28` `server/discover` 모두 통과 | 같음 | 통과 |
| API 키 인증 | `LABTRACE_API_KEY` 설정 시 무인증·오류 키 401, `x-api-key` 및 `Authorization: Bearer` 200, `/health` 프로브 200 | 같음 | 통과 |
| 원격 읽기 전용 보호 | 외부 `Host` 헤더 허용, `/api/shutdown`·`/api/open`·`/api/upload`·`/approve` 모두 403 차단, 기본 로컬 `web.H` 비오염 | 같음 | 통과 |
| 동시성·재현성 | 8개 워커 스레드에서 동시 24회 MCP 도구 호출 시 SQLite 오류 0건 및 결과 텍스트 100% 일치 | 같음 | 통과 |

---

## v0.7.2 — 시작·자료 추가 속도 (2026-12-06 사용자 질문: "추가하거나 다시 시작할 때 로딩이 오래 걸림")
**측정(Linux, 이 개발 환경)**: 질문 하나 5~30 ms(데모) / 1,800여 조각에서 '이수율' 143 ms. 시작 화면 3 ms. 모듈 불러오기 각 0.13~0.16 s. 300쪽 PDF(1.85 MB) 추가 3.9 s. 작은 파일 300개 추가: 수정 전 6.0 s(파일이 늘수록 1개당 10→24 ms로 증가) → 수정 후 3.5 s(9→13 ms로 거의 일정).
**원인 판단**:
1. 시작: 실행기가 포트 11개에 차례로 "labtrace 있나요?"를 물었음. Windows에서는 아무도 없는 포트에 연결하면 거절까지 약 1~2초가 걸리는 것으로 알려져 있어, 최대 약 6.6초(0.6초×11) 지연 가능 [Inference: Windows에서 측정 못 함, Linux에서는 5 ms]
2. 자료 추가: 파일 하나를 넣을 때마다 그 폴더 전체를 다시 훑었음(파일 수에 비례해 느려짐)
3. 큰 PDF: pypdf(순수 파이썬)가 쪽당 약 13 ms — 300쪽이면 약 4초(남은 한계)
**수정**: 먼저 포트를 열어 보고 이미 쓰이는 포트에만 물음(빈 포트 연결 시도 0회, 테스트로 확인). Windows에서 독점 바인드(SO_EXCLUSIVEADDRUSE)로 같은 포트 중복 실행 방지. 자료 추가는 넣은 파일 하나만 색인. 전체 다시 색인 시 기존 기록 보존 확인.
**시험**: 139 passed, 1 skipped.

---

## v0.7.1 — 설치 후 예전 화면이 뜨던 문제 (2026-12-06 사용자 보고)
**증상**: 새로 내려받아 설치했는데 PDF 검색·알림창 ✕ 버튼이 보이지 않음.
**원인**: 실행기가 "이미 켜져 있으면 창만 연다"로 되어 있어, 백그라운드에 남아 있던 v0.6 서버의 화면을 열었음(GitHub의 코드는 최신이었음을 확인). [Inference: 사용자 PC에서 직접 확인하지는 못함]
**수정**: 켜져 있는 서버의 버전·설치 위치를 비교해 다르면 종료 요청 후 새 버전으로 다시 켬. HTML 응답에 `Cache-Control: no-store`. 화면 아래에 버전 표시.
**시험**: 가짜 v0.6 서버를 띄운 뒤 실행 → 예전 서버 종료, 같은 포트에 v0.7.1이 뜸(`test_run_app_replaces_old_version`). 전체 136 passed, 1 skipped.

---

## v0.7 — PDF 읽기·찾기 (2026-12-06)
명령: `python -m pytest -q` → **134 passed, 1 skipped**(v0.7 10개 추가, `tests/test_pdf.py`). 합성 PDF 4개(`scripts/make_pdf_samples.py`, LibreOffice로 생성).

| 시험 | 기대값 | 관측값 | 결과 |
|---|---|---|---|
| 쪽 단위 읽기 | 3쪽 한글 실험 노트 → '1쪽~3쪽', 긴 쪽은 나눔 | 같음 | 통과 |
| 끌어다 놓기 + 검색 | "프로브 교체" → PDF 2쪽, 파일명 날짜 2026-11-18 | 같음 | 통과 |
| 띄어쓰기 | PPT에서 내보낸 PDF의 '연구자 1'을 '연구자1'로 찾음 | 같음(처음엔 2차 필터에서 탈락 → 같은 규칙 적용해 수정) | 통과 |
| 스캔본·암호·깨진 PDF | 글자 없음(OCR 안내) / 읽기 실패(암호 안내) / 읽기 실패 | 같음 | 통과 |
| 질문 해석 | "논문 PDF에서 젤란검 찾아줘" → 찾기, 종류 PDF, 검색어 '젤란검' | 같음 | 통과 |
| 미리 보기 | 해당 쪽으로 열기(#page=2), 전체 쪽 수, 찾은 쪽 글자에 검색어 표시 | 같음. Chromium(정식 모드)에서 PDF 보기가 2쪽을 여는 것을 스크린숏으로 확인 | 통과 |
| 알림창 닫기(v0.7.1) | ✕ 버튼·Esc로 닫힘. 모두 성공이면 8초 뒤 자동으로 닫히고, 실패가 있으면 직접 닫을 때까지 남음 | 같음(Chromium에서 확인) | 통과 |
| /api/file | 색인된 PDF만 제공, 엑셀 ID·없는 ID는 404, 다른 Host는 403 | 같음 | 통과 |

**미검증**: Windows Edge의 PDF 보기(Chromium과 같은 계열이라 같을 것으로 예상 [Inference]), 실제 논문(2단 편집·수식·표)의 추출 품질, 대용량 PDF(수백 쪽) 색인 시간.

---

## v0.6 — 바로가기 실행 · 끌어다 놓기 · 검색+미리 보기 화면 (2026-12-06)
명령: `python -m pytest -q` → **124 passed, 1 skipped**(v0.6 28개 추가, `tests/test_app.py`). Chromium(Playwright)으로 화면을 열어 스크린숏 확인, 콘솔 오류 0.

| 시험 | 기대값 | 관측값 | 결과 |
|---|---|---|---|
| 끌어다 놓기 | 복사 저장 + 즉시 색인 + 검색 결과에 파일 ID, 수정 시각 보존 | 같음 | 통과 |
| 같은 이름 규칙 | 같은 내용 → 이미 있음, 다른 내용 → '이름 (2)'로 둘 다 보존 | 같음 | 통과 |
| 거절 | ../·드라이브 경로 거부, .hwp/.md 미지원, ~$ 잠금 파일 건너뜀, 깨진 파일은 읽기 실패로 표시 | 같음 | 통과 |
| 화면 끌어다 놓기 | DataTransfer drop 이벤트로 한글 파일명 PPT 추가 | 추가됨 | 통과 |
| 미리 보기 | 엑셀 해당 행 강조·시트 탭, PPT 해당 슬라이드·노트·표, 보고서 해당 문장, 측정표·진행표 해당 행 | 같음 | 통과 |
| 보안 | 다른 Host 403, 사용자 지정 헤더 없는 업로드 403, 다른 Origin의 종료·승인 403 | 같음 | 통과 |
| 원본 열기 | 색인된 ID만 열기, 없는 ID 404 | 같음(실제 프로그램 실행은 가짜 함수로 대체) | 통과 |
| 실행기 | 두 번째 실행은 서버를 새로 켜지 않고 창만 엶. Windows 자료 위치 = LOCALAPPDATA | 같음 | 통과 |
| 외부 연결 0 | v0.5 시험에 업로드·화면 질문·미리 보기 추가 | 0건 | 통과 |

**미실행/미검증**:
- **Windows**: install_windows.bat, 바로가기 생성(PowerShell), Ctrl+Alt+L, pythonw 무콘솔 실행, Edge 앱 창, os.startfile로 엑셀·파워포인트 열기 — 이 개발 환경(Linux)에서 실행 불가
- 테스트 도구 한계: Playwright의 경로 기반 파일 선택에서 한글 경로 파일이 전달되지 않는 현상이 있어, 파일 선택은 메모리 파일·drop 이벤트로 확인함(앱 문제 아님으로 판단 [Inference])
- 실제 연구실 PPT(복잡한 그룹·SmartArt·테마 글꼴)의 미리 보기 품질 — 합성 파일로만 확인

---

## v0.5 — PC 로컬 에이전트 (2026-12-06)
명령: `python -m pytest -q` → **93 passed, 1 skipped**(v0.5 34개 추가, `tests/test_agent.py`). 건너뛴 1개는 v0.4의 공식 SDK 상호운용 테스트(별도 실행 조건).

| 시험 | 기대값 | 관측값 | 결과 |
|---|---|---|---|
| 질문 해석표 10문장 | 찾기·고칠 곳·미리 보기·일정·실험 정리·목록이 각각 맞는 도구로 | 같음 | 통과 |
| 기능어 제거 | "프로브 교체 언제였지" → "프로브 교체", "…불가라고 썼던 곳" → "배치 간 변동 추정 불가" | 같음(처음엔 둘 다 실패 → 어미·인용 조사 규칙 추가) | 통과 |
| 부분 일치 | "B3 늦게 나왔던 이유가 뭐였지?" AND 0건 → 부분 일치로 진행표 T1(오븐 예열 지연) 찾고 표시 | 같음 | 통과 |
| 모호 → 되묻기 | "실험 정리해줘"(실험 2개) → cookie·gel 제시하며 되물음 | 같음 | 통과 |
| 미리 보기 저장 안 함 | 버전 생략 시 최신 승인본(v1) 기준 표시, 버전 목록 불변 | 같음 | 통과 |
| 로컬 LLM 폴백 | 가짜 Ollama·OpenAI 호환 서버(127.0.0.1): 규칙으로 충분하면 호출 0회, 약할 때만 호출. 문자열 arguments 파싱. 모르는 도구 이름은 무시. 서버 꺼짐은 실패 문구 | 같음 | 통과 |
| 로컬 주소만 | 외부 도메인·사설 IP·ftp·`localhost.evil.com` 거부(생성·설정 저장·CLI 모두), 설정 파일 미생성 | 같음 | 통과 |
| **외부 연결 0** | 소켓 connect·DNS 조회를 감시한 채 데모 구축·폴더 색인·질문 11개·웹 POST /ask → 루프백 외 시도 0 | 0건 | 통과 |
| 질문 기록 | agent_log.jsonl 기록, 끄면 줄 수 불변 | 같음 | 통과 |
| 범위 제한 | allow=["gel"]이면 cookie 결과 미노출 | 같음 | 통과 |
| 시간대 대체 | zoneinfo 실패 시 UTC+9 | 같음 | 통과 |
| 설치 | `pip install .` 후 `labtrace ask 실험 목록` 실행 | 정상 출력 | 통과 |

**미실행/미검증**:
- **Windows에서 run_labtrace.bat 실행**(이 개발 환경은 Linux) — 미실행
- **실제 Ollama·LM Studio 연결**(가짜 로컬 서버로만 확인) — 미검증. 실제 소형 모델의 tool calling 품질도 미검증
- 실제 연구자 질문 표현에 대한 해석 정확도 — 합성 질문 10여 개로만 확인. 현장 질문 로그로 측정 필요
- 네트워크 격리 테스트는 Python 소켓 수준 감시이며, OS 방화벽 수준의 증명은 아님

---

## v0.4 — MCP 서버 · 신뢰 등급 (2026-12-05)
명령: `python -m pytest -q` → **59 passed, 1 skipped**. 건너뛴 1개는 공식 SDK 상호운용 테스트이며, `LABTRACE_MCP_PYTHON`을 지정해 별도로 실행했을 때 `tests/test_mcp.py` **10 passed**(mcp 2.3.0).

| 시험 | 기대값 | 관측값 | 결과 |
|---|---|---|---|
| 핸드셰이크 | 지원 버전은 그대로 돌려주고, 모르는 버전이면 2025-11-25. capabilities.tools. instructions에 외부 전달 고지 | 같음 | 통과 |
| 읽기 전용 | 도구 6개 모두 readOnlyHint=true, 쓰기 도구 없음 | 같음 | 통과 |
| 프로토콜 오류 | 모르는 메서드 -32601, 모르는 도구·잘못된 인자 -32602, 파싱 오류 -32700, 알림에는 무응답, 도구 실패는 isError | 같음 | 통과 |
| 노출 범위 | --allow-exp cookie: gel 결과 0, gel 요청 isError, 주간 정리에서 gel 제외, 미연결 폴더는 옵션을 줄 때만 노출 | 같음 | 통과 |
| 저장 안 함 | preview 후 버전 수·파일 목록 불변, MCP 정리는 briefs/에 파일을 쓰지 않음 | 같음 | 통과 |
| stdout 순수성 | stdout의 모든 줄이 JSON, 고지는 stderr | 같음 | 통과 |
| 신뢰 등급 | m2 폴더 일치 = 추정, 배합 이름만 = 모호, 같은 ID가 두 실험에 있으면 모호 | 같음(첫 규칙 "2자 이하 = 모호"는 테스트에서 오분류가 드러나 수정) | 통과 |
| **공식 SDK 상호운용** | ClientSession.initialize·list_tools·call_tool 성공, readOnlyHint 파싱, 범위 밖 요청은 isError | 같음 | 통과 |

**미검증**:
- Claude 데스크톱·Claude Code 같은 실제 클라이언트 앱
- 2026-07-28 계열(server/discover)
- MCP 명세 원문(네트워크 정책 차단 — SDK 스키마로 대체)
- 영향 지도 탐지율의 독립 정답 검증(순환성 문제, `docs/REFERENCE_REVIEW.md` 참고)

---

## v0.3 — 기존 폴더 색인 (2026-12-05)
명령: `python -m pytest -v` → **50 passed**(v0.3 12개 추가, `tests/test_folder_index.py`).
샘플 폴더(`fixtures/folder_sample`, 합성): openpyxl로 만든 뒤 LibreOffice로 다시 저장한 xlsx 2개(수식 캐시값 있음), python-pptx로 만든 pptx 1개, 구형 .ppt 흉내 파일, 잠금 파일(~$), 깨진 xlsx.

| 시험 | 기대값 | 관측값 | 결과 |
|---|---|---|---|
| xlsx 파싱 | 열 이름 결합, 행 번호, 날짜 서식 → 2026-11-27, 수식 캐시값(평균 12, 측정 수 3) | 같음 | 통과 |
| 계산값 없는 수식 | 추측하지 않고 "(수식 =AVERAGE(A2:A2), 계산값 없음)" | 같음 | 통과 |
| pptx 파싱 | 표 행, 발표자 노트, 차트 계열 값 | 같음 | 통과 |
| 색인 보고 | 새 3 · 미지원 1(.ppt) · 실패 1(깨진 파일) · 건너뜀 1(~$) | 같음 | 통과 |
| **원본 불변** | 색인 2회 + 검색 + where 뒤에도 모든 파일의 해시·수정 시각·목록이 같음 | 같음 | 통과 |
| 폴더 자료 찾기 | 노트 "재확인" → PPT 슬라이드 2 노트, "m2" → 엑셀 '원자료' 3행, 파일명 날짜 필터, 파일 이름 검색 | 같음 | 통과 |
| 다시 색인 | 변경 없음 5 / 내용 변경 → 갱신 1, 삭제 → '삭제됨'(검색 제외, 기록 보존) | 같음 | 통과 |
| 오래된 결과 표시 | 색인 후 변경 → "⚠색인 후 변경됨", 삭제 → "⚠파일 없음" | 같음 | 통과 |
| where 결합 | m2 → PPT 노트·엑셀 행을 "자동 갱신되지 않음, 직접 수정"으로 표시 | 같음 | 통과 |
| 독립 토큰 | m2 검색이 m20 행과 일치하지 않음 | 같음 | 통과 |
| 정리에 포함 | 연결된 실험의 정리에 관련 폴더 파일·상태 목록 | 같음 | 통과 |
| 홈 폴더 색인 거부 | ValueError | 같음 | 통과 |

**미검증**:
- 실제 Microsoft Excel·PowerPoint로 저장한 파일(이번에는 LibreOffice·openpyxl·python-pptx로 만든 파일만 확인)
- 암호가 걸린 파일
- 수천 개 파일 규모에서의 색인·검색 속도
- 한국어 동의어·띄어쓰기 변형 검색

---

## v0.2 — 시간 단축 기능 (2026-12-05)
명령: `python -m pytest -v` → **38 passed**(v0.1 23개 + v0.2 15개). 테스트 파일: `tests/test_timesaving.py`.

| 시험 | 기대값 | 실제 관측값 | 결과 |
|---|---|---|---|
| ① m2 찾기 | v1·v2의 m2 행을 따로 보여 주고(배치가 다름), 원본 줄 3·역할(최신 승인본/초안) 표시, ID 정확 일치가 먼저 | 같음. m3 행도 정정 사유("m2·m3도…")로 찾아지지만 m2보다 뒤에 나옴 | 통과 |
| ① 같은 내용 묶기 | v1·v2에서 같은 m5 행은 1건, 버전 [v1, v2] | 같음 | 통과 |
| ① 문장 찾기 | "배치 간 변동 추정 불가" → v2 초안 · 슬라이드 4 · `drafts/v2/report.html#limit.var.A` | 같음 | 통과 |
| ① 실험 간·필터 | 전체 검색에 두 실험 모두 포함, `--only-exp`, `--kind 작업`, `--since` 필터 동작 | 같음 | 통과 |
| ① 정정 사유 찾기 | "반복 측정" → 버전 v2 | 같음 | 통과 |
| ① 원본 변조 시 | 검색이 멈추지 않고 '검증 실패'를 결과로 보여 줌 | 같음 | 통과 |
| ② where --row m2 | v1: count.A·mean.A·캡션·A 한계·해석, 슬라이드 3·4·5. B 요소·질문·데이터 상태는 제외 | 같음 | 통과 |
| ② where --batch C10-2 | 겔 g1의 C10 요소만 | 같음 | 통과 |
| ② 가정 미리 보기 | 실제 propose와 같은 재검토 집합. DB 버전 수·파일 목록 변화 0 | 같음 | 통과 |
| ③ 실험 정리 | 승인본 수치 + 라벨, "A 독립 배치 수: 3 → 1", "값은 같지만 근거…", 기한 경과 T3, 다가오는 M1, 파일 경로, "유의하" 없음 | 같음 | 통과 |
| ③ 승인본 없음 | "승인본 없음", "⚠초안·미승인 수치" | 같음 | 통과 |
| ③ 미완료 실험 | "결과 미확정", 보류 행 이름, "보류 행 3개 처리" | 같음 | 통과 |
| ③ 주간 일정 | 두 실험의 이번 주 작업·회의 + 기간 밖 기한 경과 포함, 완료된 기간 밖 작업 제외 | 같음 | 통과 |
| 다중 실험 분리 | 두 실험에 같은 작업 ID(T3)가 있어도 충돌 없음, 알림 키는 실험별 | 같음 | 통과 |
| 웹 화면 | 9개 경로(검색, 정리, 주간 정리, 수정 위치 포함) HTTP 200 | 같음 | 통과 |

수동 확인: 검색 결과 화면과 정리 화면을 Playwright로 스크린샷해 표시를 확인했습니다. 데모의 계산 소요 시간은 찾기 약 3–5 ms, 정리 약 3 ms입니다(합성 데이터 2개 실험 기준, **연구자 작업 시간이 아님**).
미실행: 기존 방식(폴더·Excel·PPT) 대비 연구자 작업 시간 비교, 실제 연구실 자료 규모에서의 검색 속도, 동의어 검색.

---

## v0.1 — 2026-12-05 (Asia/Seoul)

환경: Linux 컨테이너, Python 3.13.18, python-pptx 1.0.2, pytest 9.1.1, LibreOffice(렌더링 확인용).
명령: `python -m pytest -v` → **23 passed**. 데모: `LABTRACE_NOW=2026-12-07T10:00:00 python -m labtrace --home labhome demo`.

## 코드 수준 검증 (자동 테스트)
| 시험 | 기대값 | 실제 관측값 | 결과 | 근거 |
|---|---|---|---|---|
| v1 수치 | A 12 N·배치 3·측정 3 / B 17 N·3·3 | 같음 (A 배치 간 SD 2.0) | 통과 | `test_v1_values_and_counts` |
| v1 보고서 | 5개 절, 배치 수·측정 수 별도 표기, 승인본 표시 | 같음 | 통과 | `test_v1_published_report_and_5_slide_deck` |
| v1 PPTX 구조 | 5장, 제목 순서, 모든 장에 '버전 v1·승인본', 그림 캡션 | 같음 (python-pptx로 다시 읽어 확인) | 통과 | 같은 테스트 |
| 원본 비임베드 | embeddings/xlsx/csv 없음, 측정표 문자열 없음 | 없음 | 통과 | `test_v1_deck_has_no_embedded_raw_data` |
| v2 수치 | A 12 N·배치 1·측정 3, B 17 N·3·3, A 배치 간 변동 = 추정 불가(None, 0 아님) | 같음 | 통과 | `test_v2_expected_values` |
| v2 원본 불변 | 측정값·원본 해시 동일, 배치 연결만 변경 | 같음 | 통과 | `test_v2_measurements_unchanged_only_batch_link` |
| 유의성 자동 주장 금지 | "유의하다/효과가 있다" 없음 | 없음 ("유의성 검정 하지 않음"만 있음) | 통과 | `test_v2_expected_values` |
| v2는 초안, v1 바이트 보존 | v2 미발행, v1 파일 해시 불변 | 같음 | 통과 | `test_v2_is_draft_and_v1_bytes_preserved` |
| 영향 지도: 재검토 대상 | A 캡션·A 막대·count.A·A/B 비교·연구자 해석·A 한계, 슬라이드 3·4 | 모두 '재검토 필요' (+ mean.A, decision.next, 슬라이드 5, 정정 기록) | 통과 | `test_impact_map_identifies_exactly_the_right_items` |
| 영향 지도: 오인 금지 | B 막대·count.B·mean.B·B 한계·질문·설계, 슬라이드 1 | 모두 '영향 없음'; `B.*` 키 변경 0 | 통과 | 같은 테스트 |
| 변경 이유·출처 | m2·m3 배치 A2/A3→A1, 사유·정정자 | 표시됨 | 통과 | 같은 테스트 |
| 승인 후 각각 재현 | v1·v2 모두 재생성 바이트 해시 = manifest | 일치 | 통과 | `test_after_approval_both_versions_reproduce` |
| 승인본 불변·승인은 사람 | 승인본 수정/재발행 거부, 확인·이름 없으면 승인 거부 | 거부됨 | 통과 | `test_approved_version_is_immutable`, `test_approval_requires_explicit_human_confirmation` |
| 단위 없는 행 | 조용히 포함 안 함(보류) | m7 보류, 그래프 점에 없음 | 통과 | `test_unitless_row_not_silently_included` |
| 빈칸 ≠ 0 | 값 None, 보류 | 같음 | 통과 | `test_blank_is_not_zero` |
| 무단 제외 금지 | 자동 제외 0, 보류 행 있으면 승인 차단, 사유 없는 제외 거부 | 같음; 사유를 남겨 처리한 뒤 승인 성공 | 통과 | `test_no_exclusion_without_user_and_blocks_approval` |
| 중복 후보 | 표시만, 포함 유지 | m5·m10 표시, 포함 | 통과 | `test_duplicate_candidate_flagged_not_removed` |
| 미완료 주간 | '없는 것'·'결정 요청' 출력, 그림 없음, 5장 덱 | 같음 | 통과 | `test_incomplete_week_still_outputs_missing_and_decisions` |
| 중복 알림 없음 | 2회 실행해도 1건 | 1건; 기한 변경 시 낡은 알림 해제 후 새 알림 1건, 완료 시 해제 | 통과 | `test_no_duplicate_notifications_and_stale_cleared` |
| 기한 경과 ≠ 완료 | '진행 (기한 경과)' | 같음 | 통과 | `test_overdue_is_not_done` |
| 원본 변경/삭제 | '검증 실패', 계산·승인 차단 | 같음 (0444 확인) | 통과 | `test_raw_changed_or_missing_is_verification_failure` |
| 승인 후 원본 변조 | 재현 '검증 실패' | 같음 | 통과 | `test_reproduce_fails_if_raw_tampered_after_approval` |
| 설계 카드 점검 | 빠진 항목·제조일 교란·배치 1개 질문 | 같음 | 통과 | `test_design_card_questions` |
| 실험 단위 미확정 | 추론 안 함, n 정의 안 함 | 같음 | 통과 | `test_experimental_unit_missing_not_inferred` |
| 지원 외 형식 | 거부 | FormatError | 통과 | `test_wrong_format_rejected` |

## 수동 확인 (이번 세션에서 실행)
| 항목 | 방법 | 결과 |
|---|---|---|
| PPTX가 실제로 열림 | LibreOffice로 PDF→PNG 렌더, v1 승인본·v2 초안 5장 육안 확인 | 열림. 그림·캡션·꼬리말 버전 표시 정상. v2 초안에 '초안 — 검토 전' 빨간 표시, ⚠재검토 표시 위치 정상 |
| 웹 UI | `serve` 후 5개 경로 HTTP 200, 경로 조작 400, 확인 없는 승인 POST 거부 | 정상 |
| 영향 지도 화면 | Playwright 스크린샷 | 표시 정상(재검토 항목 우선 정렬) |
| CLI | `verify` 통과(exit 0), `approve` (`--yes` 없이) 거부(exit 1) | 정상 |

## 미실행 / 미검증
- **현장 검증 미실행**: 실제 연구자가 쓰기 편한지, 입력 부담, 시간 감소율, 불필요 경고 비율. 사용자 수치가 없습니다.
- Microsoft PowerPoint에서 열어 보지는 않았습니다(LibreOffice로만 확인). 'Malgun Gothic'이 없는 환경에서는 대체 글꼴이 쓰입니다.
- 경쟁 도구 문서는 다시 확인하지 못했습니다(docs/DECISIONS.md §4).
