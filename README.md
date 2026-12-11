# labtrace — 내 문서(엑셀·PPT·PDF) 찾기·정리 에이전트 & MCP 서버 (v0.9, 로컬 PC · Be My Agent 빌더 호환)

> **v0.9.5–v0.9.6 (2026-12-10) — 보안 강화(데이터 반출 대응)**: 공모전 운영사무국의 보안 정책 강화 공지에 맞춰 배포 서버를 잠갔습니다.
> - 배포 기본값 `--mcp-only`: `/mcp`·`/health`만 열고 웹 탐색기·파일 내려받기 경로는 404. `/health`는 상태·버전만 반환.
> - 도구 결과에서 외부 URL·마크다운 이미지/링크·HTML 태그를 `〔외부 주소 제거됨〕`으로 바꿈(링크·이미지를 통한 자료 유출 차단).
> - `/mcp` 본문 1 MB·도구 인자 1,000자 상한, CORS 기본 차단(`LABTRACE_CORS_ORIGINS`로 허용 목록), 원격 오류에서 서버 경로 숨김, 보안 응답 헤더.
> - 도구 호출 인증: `LABTRACE_REQUIRE_API_KEY=1` + 시크릿 `LABTRACE_API_KEY`(16자 이상, 쉼표로 여러 개). 키는 전용 헤더 `X-Labtrace-Key`로 보냅니다(`x-api-key`·`Authorization: Bearer`도 허용, 상수 시간 비교). Be My Agent 빌더는 `x-api-key`·`Authorization`을 플랫폼 인증 값으로 바꿔 보내므로 MCP 카드 헤더에는 `X-Labtrace-Key`를 씁니다. 연결·도구 목록(`initialize`·`tools/list`)은 빌더 자동 검수를 위해 키 없이 응답하고, 자료가 나가는 `tools/call`만 잠급니다. 키 시크릿이 빠지면 서버는 꺼지지 않고 도구 호출만 모두 거부합니다.
> - 빌더 배포: MCP labtrace-tools v1.0.8, 에이전트 v1.2(지시문에 반출 방지 절 추가). 키 값은 저장소에 두지 않습니다. 결정 이유는 `docs/DECISIONS.md` 6장.
>
> **v0.9.3 (2026-12-08) — 숫자 대조(교차 검증)**: "숫자 맞는지 확인해줘" → 엑셀 정리본·랩미팅 PPT의 **표·차트·측정 행 숫자**를 승인본/초안 계산값과 표시 자릿수 기준(예: `12.0`은 ±0.05)으로 맞대어 `불일치`(옮겨 적다 틀림 의심) · `초안에서 바뀜`(초안 승인 후 고칠 곳) · `초안과 일치`(승인 전 숫자가 먼저 퍼짐) · `일치`로 나눕니다. 카드를 누르면 그 셀·슬라이드가 열립니다. 파일은 고치지 않습니다. MCP 도구 `audit_numbers`(8번째, 읽기 전용). 한계: PDF·자유 문장 속 숫자는 대조하지 않으며('A 배치 간 SD 2.0 N' 형식만 예외), 열 이름에 반응변수 이름·단위가 없으면 놓칩니다. 데모에는 일부러 넣은 오류 하나(`쿠키경도_정리본_20261203.xlsx` m4 경도 16, 원자료 15)가 있습니다.
>
> **v0.9.1 (2026-12-08) — 공모전 배포 점검 반영**
> - 웹 화면: 어두운 대화형 테마(가운데 큰 둥근 입력창 · 예시 칩 · 카드 없는 답변 · 둥근 보내기 버튼), 모바일 폭 넘침 수정, 알림 `aria-live`·버튼 `aria-label` 추가. 아이디·문구·API는 그대로입니다.
> - 읽기 전용 배포(`--readonly-web`)에서 홈 안내가 "[＋ 자료 추가]로 올려 보세요"라고 하고 추가 버튼이 보이던 문제 → 읽기 전용임을 알리고 버튼을 숨김.
> - 검색 결과의 부분 일치 항목에서 위치가 두 번 찍히던 문제("시트 'TA_raw' · 8행 · 시트 'TA_raw' · 8행") 수정.
> - MCP: 결과에서 서버 작업 공간의 절대 경로(예: `/app/demo_home/`)를 빼고 상대 경로만 반환. `where_to_fix`는 문장을 200자까지 보여 줌(70자에서 정정 사유·정정자가 잘려 빌더 LLM이 "출력이 잘렸다"고 답한 문제).
>
> **v0.9 변경 (2026-12-06 사용자 피드백 반영)** — 연구자 전용이 아니라 문서를 다루는 누구나 쓸 수 있게 화면 문구를 바꿨습니다.
> - **근거 모으기 도구(`gather_evidence`, MCP)**: 빌더·Claude 같은 MCP 클라이언트의 LLM이 "왜?", "뭐야?" 같은 설명형 질문에 답할 때 쓰는 도구. 질문 원문에서 핵심어를 뽑아 번호 붙은 원문 근거 [E1]…(파일·위치·날짜·최신 여부)와 답변 규칙(문장마다 [E번호], 근거 밖 추측 금지, 일반 지식은 따로 표시)을 돌려줍니다.
> - **PPT 미리 보기를 원본 모양으로**: 슬라이드를 PowerPoint(Windows, 설치 시) 또는 LibreOffice로 실제로 그려 이미지로 보여 줍니다. 표 스타일·병합 셀·셀 색·글꼴 줄바꿈이 원본대로 나옵니다. 검색어 위치는 `글자·검색어 강조` 탭에서 봅니다. 둘 다 없으면 단순 재현으로 보여 주고 그 사실을 화면에 표시합니다.
> - **업로드 진행률(%)**: 전체 %, 파일별 전송 %·색인 중, 속도(MB/s), 남은 시간. 3개 파일 동시 전송, 지원하지 않는 형식은 보내기 전에 걸러 냄. 30쪽이 넘는 PDF는 `pdftotext`가 있으면 그것으로 읽어 276쪽 PDF 업로드·색인이 약 9초→0.9초(작은 PDF는 띄어쓰기가 더 자연스러운 pypdf 유지).
> - **캘린더 · 구간 정리 탭**: 파일 날짜(이름의 날짜, 없으면 수정일 — 화면에 ⓜ로 구분)로 달력에 표시. 날짜 클릭 = 그날 파일, 두 날짜 클릭 = 그 기간 정리.
> - **구간 정리 개편**: 한눈에 보기 → 날짜별 흐름과 문서 요지(PPT 제목 흐름·엑셀 숫자 열 통계·신호어 문장 원문 발췌) → 여러 문서에 함께 나온 주제 → 확인할 점(수정일 기준 문서·읽지 못한 파일).
> - **영향·시뮬레이션 탭 제거**(웹 화면에서만). 기능 자체와 MCP 도구(`where_to_fix`, `preview_correction`)는 그대로 남아 있습니다.
> - ⚠ 확인 범위: LibreOffice 렌더링·진행률·캘린더는 Linux Chromium에서 화면으로 확인했습니다. Docker 이미지 빌드(`WITH_OFFICE=1`·`0`)와 컨테이너 시험은 GitHub Actions(`.github/workflows/verify.yml`)에서 실행해 통과했습니다. **Windows의 PowerPoint 변환은 아직 확인하지 못했습니다.**


> **2026 비 마이 에이전트(Be My Agent) 공모전 배포 모드(v0.8)**: 원격 **MCP Streamable HTTP (`/mcp`)** + **합성 데모 데이터 자동 프리로드(`--preload-demo`)** + 빌더 `Git 소스 빌드`용 [`Dockerfile`](Dockerfile)(포트 `8000`)을 지원합니다. 빌더 에디터 연결·시스템 프롬프트·기획서 재현 시나리오는 [`docs/COMPETITION_GUIDE.md`](docs/COMPETITION_GUIDE.md)를 참고하세요.
> ```bash
> python -m labtrace --home labhome_cloud cloud-serve --host 0.0.0.0 --port 8000 --preload-demo
> ```

> **v0.9 — 숫자 대조(교차 검증)**: "숫자 맞는지 확인해줘" → 엑셀 정리본·랩미팅 PPT의 **표·차트·측정 행 숫자**를 승인본/초안 계산값과 표시 자릿수 기준(예: `12.0`은 ±0.05)으로 맞대어 `불일치`(옮겨 적다 틀림 의심) · `초안에서 바뀜`(초안 승인 후 고칠 곳) · `초안과 일치`(승인 전 숫자가 먼저 퍼짐) · `일치`로 나눕니다. 카드를 누르면 그 셀·슬라이드가 열립니다. 파일은 고치지 않습니다. MCP 도구 `audit_numbers`. 한계: PDF·자유 문장 속 숫자는 대조하지 않으며('A 배치 간 SD 2.0 N' 형식만 예외), 열 이름에 반응변수 이름·단위가 없으면 놓칩니다. 데모에는 일부러 넣은 오류 하나(정리본 m4 경도 16, 원자료 15)가 있습니다. 판단 근거: [docs/DECISIONS.md](docs/DECISIONS.md) v0.9(숫자 대조) 절.

## 왜 만드는가 (정체성)
연구자는 다음 세 순간에 시간을 가장 많이 잃습니다. labtrace는 이 세 순간을 줄이는 것을 목표로 합니다.

| 순간 | 지금 하는 일 | labtrace |
|---|---|---|
| ① 예전 자료를 다시 찾을 때 | 폴더·엑셀·PPT를 하나씩 열어 봄 | `find` — 모든 실험의 측정행·문장·슬라이드·일정·정정 사유를 한 번에 검색하고, **어느 버전·보고서 절·슬라이드에 있는지** 함께 보여 줌 |
| ② 고쳐야 하는데 어디를 고칠지 찾을 때 | 보고서와 발표를 처음부터 다시 읽음 | `where` — 측정행·배치·배합이 쓰인 문장·그림·슬라이드 목록. `--set`으로 **고치기 전에 가정 미리 보기**(저장 안 함). 고친 뒤에는 `impact`로 영향 지도 확인 |
| ③ "그 실험/이번 주 일정 정리해 줘"라는 요청을 받았을 때 | 자료를 모아 새로 작성함 | `brief` — 질문·현재 상태·핵심 수치(라벨 포함)·초안에서 바뀌는 점·일정(기한 경과, 다가오는 마감)·결정 필요·파일 위치를 **바로 붙여 넣을 수 있는 텍스트**로 냄 |

**기존 폴더 자료도 찾습니다(v0.3).** 연구실 폴더의 엑셀 원자료(.xlsx)와 랩미팅 PPT(.pptx)를 **읽기 전용**으로 색인하면, `find`와 `where`가 그 파일들까지 함께 찾아 줍니다.

이 세 기능은 아래 원칙 위에서 작동합니다. 이 원칙이 있어야 찾은 자료와 정리한 수치를 믿을 수 있습니다.
- 원본은 읽기 전용으로 둡니다.
- 정정은 사유와 함께 새 버전으로만 합니다.
- 승인본은 바꾸지 않습니다.
- 수치는 코드가 계산합니다.

모든 예시는 **합성 데이터**입니다. 라이브 AI·API 키·외부 전송 없이 작동합니다. 웹 화면은 `127.0.0.1`에만 열립니다.

## 설치와 사용 (v0.6) ★ — 명령어 없이
1. **Python 3.10 이상 설치**(python.org, 설치 화면에서 **"Add python.exe to PATH"** 체크). 처음 한 번만 하면 됩니다.
2. 이 폴더의 **`install_windows.bat`를 더블클릭**합니다(처음 한 번). 바탕화면과 시작 메뉴에 **"labtrace 연구자료"** 아이콘이 생기고 바로 실행됩니다.
3. 이후로는 **아이콘을 더블클릭**하거나, 어느 화면에서든 **`Ctrl+Alt+L`**을 누르면 됩니다. 이미 켜져 있으면 창만 다시 엽니다.

- **자료 추가**: 탐색기에서 엑셀(.xlsx)·PPT(.pptx)·**PDF** 파일이나 **폴더째 창에 끌어다 놓으면** 바로 검색됩니다. 원본은 그대로 두고 이 PC의 자료함에 복사합니다. 같은 파일을 다시 넣으면 "이미 있음"으로 처리하고, 이름은 같은데 내용이 다르면 둘 다 남깁니다.
- **검색 화면**: 왼쪽에는 결과(파일명·날짜·위치·내용), 오른쪽에는 **그 파일 화면**이 나옵니다. 엑셀은 시트 격자에서 해당 행을, PPT는 해당 슬라이드를 강조하고, **PDF는 찾은 쪽을 바로 엽니다**(브라우저 내장 PDF 보기 + '찾은 쪽 글자' 탭에서 검색어 표시). [원본 열기]를 누르면 엑셀·파워포인트에서 바로 열립니다.
- **바로 정리**: 상단 버튼(이번 주 일정, 실험별 정리)을 누르면 즉시 정리가 나오고, [복사]로 바로 붙여 넣을 수 있습니다.
- 자료 위치: `%LOCALAPPDATA%\labtrace`(OneDrive로 동기화되는 '문서' 폴더를 일부러 피했습니다). 화면 아래 "자료함 폴더 열기"로 열 수 있습니다.
- 종료: 화면 오른쪽 위 ⏻ 버튼. 이 프로그램 폴더를 옮기면 바로가기가 끊기므로, `install_windows.bat`를 다시 실행하세요.
- 데모(합성 데이터): `run_demo.bat`. 문제 해결용 콘솔 실행: `run_labtrace.bat`.
- ⚠ 확인 범위: 검색·미리 보기·끌어다 놓기는 Linux의 Chromium에서 화면을 직접 확인하고 테스트했습니다. GitHub Actions의 Windows 서버에서 전체 테스트, 한글 이름 파일 업로드, LibreOffice 자동 찾기·원본 모양 렌더링을 실행해 통과했습니다(`docs/VERIFICATION.md`). **PowerPoint로 변환, 바로가기 생성, Ctrl+Alt+L, Edge 앱 창, 원본 열기(엑셀·파워포인트 실행)는 Office가 있는 실제 Windows PC에서 아직 확인하지 못했습니다.**
- 미리 보기의 한계: PPT는 PowerPoint(설치 시) 또는 LibreOffice가 있으면 실제로 그린 '원본 모양'으로 보여 줍니다. LibreOffice로 그릴 때 원본 글꼴이 PC에 없으면 대체 글꼴로 줄바꿈이 조금 다를 수 있습니다. 둘 다 없으면 글자·표·그림 위치만 단순 재현하며 그 사실을 화면에 표시합니다(무료 LibreOffice를 설치하면 원본 모양으로 바뀝니다). 구형 .xls/.ppt, 한글(.hwp)은 아직 추가할 수 없습니다. PDF는 글자가 들어 있는 PDF만 검색됩니다 — 스캔한 이미지 PDF는 '글자 없음', 암호 PDF는 '읽기 실패'로 표시합니다(글자 인식 OCR 미지원). 2단 편집 논문은 줄 순서가 섞여 문장 단위 검색이 덜 정확할 수 있습니다.

## 한국어 질문 해석 (v0.5)
개인 연구 자료는 PC 밖으로 나가지 않아야 합니다. v0.5의 에이전트는 **이 PC 안에서만** 질문을 해석하고 답합니다.

**실행(Windows)**
1. Python 3.10 이상 설치(python.org, 설치 화면에서 **"Add python.exe to PATH"** 체크).
2. 처음 시험: `run_demo.bat` 더블클릭 → 합성 데이터로 `labhome_demo`를 만들고 브라우저에 `http://127.0.0.1:8765/agent`가 열립니다.
3. 실제 사용: `run_labtrace.bat` 더블클릭(자료 폴더 기본값: 이 파일 옆 `labhome`, 환경변수 `LABTRACE_HOME`으로 변경).
- 검은 창은 서버입니다. **창을 닫으면 에이전트가 꺼집니다.** 오류가 나면 창이 멈춰 메시지를 보여 줍니다.
- macOS/Linux: `./run_labtrace.sh`

```bash
pip install .
```

```bash
labtrace --home labhome ask m2 어디 있었지?
```

```bash
labtrace --home labhome chat
```

| 이렇게 물으면 | 에이전트가 고르는 도구 |
|---|---|
| "m2 어디 있었지?" / "프로브 교체 언제였지" / "랩미팅 PPT에서 재확인 찾아줘" | 찾기(`find`) |
| "m2 고치면 어디 바뀌어?" | 고칠 곳(`where_to_fix`) |
| "m2 배치를 A1로 바꾸면?" | 정정 미리 보기(저장 안 함, 최신 승인본 기준) |
| "쿠키 실험 정리해줘" / "이번 주 일정 정리해줘" | 실험 정리 / 일정 정리 |

- **기본은 규칙 기반**: 언어모델 없이, DB에 있는 실험 이름·측정 ID·배치·배합 어휘로 질문을 해석합니다. 답의 첫 줄(`🔎 해석: …`)에 어떤 도구를 어떤 인자로 불렀는지 항상 보여 주므로, 잘못 해석했으면 바로 알 수 있습니다.
- 모든 단어가 일치하는 결과가 없으면 **부분 일치**로 다시 찾고, 그 사실을 답에 표시합니다. 해석이 모호하면(예: "실험 정리해줘"인데 실험이 2개) 되묻습니다.
- **선택: 로컬 LLM 보조** — PC에 Ollama나 LM Studio(OpenAI 호환)가 있으면, 규칙으로 해석이 약할 때만 **도구 선택**을 맡깁니다. 수치·문장은 여전히 labtrace 코드가 만듭니다. 주소는 `localhost/127.0.0.1/::1`만 허용하고, 시스템 프록시를 거치지 않습니다.

```bash
labtrace --home labhome llm --ollama 모델이름 --test
```

- 질문은 `labhome/agent_log.jsonl`에 기록됩니다(PC 안). 끄려면 `labtrace --home labhome llm --no-log`.
- ⚠ 확인 범위: 외부 연결이 없다는 것은 테스트(`tests/test_agent.py::test_no_non_loopback_connections`)로 확인했습니다. **Windows 실행과 실제 Ollama/LM Studio 연결은 이 개발 환경에서 실행하지 못했습니다**(가짜 로컬 서버로만 확인).

## 요구 사항
- Python 3.10+ (3.13에서 검증), `python-pptx`(덱 생성), `pypdf`(PDF 읽기), `pytest`(테스트). 그 외는 표준 라이브러리(SQLite, http.server).
- 선택(권장): LibreOffice(`soffice`) — PPT를 원본 모양으로 미리 보기. `pdftoppm`·`pdftotext`(poppler) — 슬라이드 이미지와 빠른 PDF 읽기. 없으면 각각 단순 재현·PDF 보기·pypdf로 대체합니다.
- 보안 환경 변수(원격 배포): `LABTRACE_MCP_ONLY=1`(`--mcp-only`), `LABTRACE_REQUIRE_API_KEY=1`(`--require-api-key`), `LABTRACE_API_KEY=<시크릿>`, `LABTRACE_CORS_ORIGINS=<허용 출처,...>`(`--cors-origin`).
- 환경 변수: `LABTRACE_RENDERER=off|libreoffice|powerpoint`, `LABTRACE_SOFFICE=<soffice 경로>`, `LABTRACE_PDF_ENGINE=pypdf`(pdftotext 끄기).

```bash
pip install python-pptx pypdf pytest
```

## 바로 실행 (데모: 실험 2개)

```bash
LABTRACE_NOW=2026-12-07T10:00:00 python -m labtrace --home labhome demo
```

쿠키 경도(`cookie`: v1 승인 → v2 정정 초안)와 한천 겔 강도(`gel`: g1 승인) 두 실험을 만든 뒤, ① `find`, ② `where`, ③ `brief`를 차례로 보여 줍니다.

### 시간 단축 3종 명령

```bash
python -m labtrace --home labhome find m2
```

```bash
python -m labtrace --home labhome find 배치 간 변동 --kind 문장 --latest
```

```bash
python -m labtrace --home labhome where --row m2
```

```bash
python -m labtrace --home labhome where --version v1 --set m4.value=25
```

```bash
python -m labtrace --home labhome brief cookie
```

```bash
python -m labtrace --home labhome brief --week this
```

### 기존 폴더 색인 (엑셀 원자료 · 랩미팅 PPT)

```bash
python -m labtrace --home labhome index "D:/연구/2026-11_쿠키" --link-exp cookie
```

```bash
python -m labtrace --home labhome index
```

```bash
python -m labtrace --home labhome sources
```

- `index <폴더>`: 폴더를 등록하고 색인합니다. 실험 연결(`--link-exp`)은 선택입니다. 폴더 없이 `index`만 실행하면 등록된 폴더를 모두 다시 색인하는데, 바뀐 파일만 다시 읽습니다.
- **읽는 내용**:
  - xlsx: 시트·행 단위. 첫 행이 글자 위주이면 열 이름으로 씁니다(예: "측정ID: m2 | 경도(N): 12"). 날짜 서식은 2026-11-27 형태로 바꾸고, 수식은 저장된 계산값을 씁니다.
  - pptx: 슬라이드별 제목·텍스트·표·차트(항목·계열 값)와 발표자 노트.
- **읽지 못하는 것**: 이미지 속 글자(개수만 표시), .xls/.ppt 구형 형식("미지원 형식"으로 표시), 손상 파일("읽기 실패"로 표시).
  - 수식에 계산값이 저장돼 있지 않으면 값을 추측하지 않고 "(수식 =…, 계산값 없음)"으로 표시합니다.
- **안전 장치**: 원본 파일은 읽기만 합니다. 테스트로 해시·수정 시각이 바뀌지 않음을 확인했습니다. 색인 뒤 파일이 바뀌거나 사라지면 검색 결과에 "⚠색인 후 변경됨"이나 "⚠파일 없음"이 붙습니다. 폴더에서 사라진 파일은 "삭제됨"으로 기록만 남기고 검색에서는 뺍니다.
- **날짜 필터**: `--since/--until`은 파일 이름의 날짜(2026-11-27, 20261127, 261127)를 쓰고, 이름에 날짜가 없으면 수정일을 씁니다.
- **수정 위치 찾기**: `where --row m2`는 labtrace 산출물 외에 그 값이 적힌 **폴더 파일(시트·행 / 슬라이드·노트)**도 "직접 고쳐야 할 곳"으로 따로 보여 줍니다.

- `find`: 검색어를 모두 포함하는 자료를 찾습니다(AND). ID가 정확히 일치하는 결과가 먼저 나오고, 여러 버전에 같은 내용이 있으면 하나로 묶습니다. 옵션: `--kind`(실험/설계/작업/버전/문장/측정행/원본/알림/엑셀/PPT), `--since`, `--until`, `--only-exp`.
- `where`: 버전마다 그 자료에 의존하는 문장·그림·보고서 절·슬라이드·파일 경로를 보여 줍니다. `--set`/`--exclude`는 가정 미리 보기이며 DB와 파일을 바꾸지 않습니다.
- `brief`: 실험 하나(`brief <실험ID>`) 또는 기간 일정(`--week this|next|last`, `--from/--to`)을 정리합니다. 결과는 `labhome/briefs/`에 .md/.html로 저장되고, 소요 시간(ms)이 함께 표시됩니다.

생성물:

| 위치 | 내용 |
|---|---|
| `labhome/published/v1/` | 승인본(읽기 전용): `report.html`, `deck.pptx`, `figure1.svg`, `result.json`, `elements.json`, `manifest.json` |
| `labhome/drafts/v2/` | v2 초안(검토 전, ⚠재검토 표시 포함) |
| `labhome/impact_v1_v2.json` | 영향 지도 원자료 |
| `labhome/raw/<sha256>.csv` | 읽기 전용 원본 사본 |

웹 화면(127.0.0.1 전용):

```bash
python -m labtrace --home labhome serve
```

`http://127.0.0.1:8765/` → 모든 화면 상단의 **자료 찾기** 검색창, 실험 목록과 **정리하기**, **이번 주 일정 정리**, **어디를 고쳐야 하나**(측정행·배치 입력) 화면이 있습니다. 실험별 설계 카드·진행표, 버전, 영향 지도, 승인 폼도 있습니다. 정리 화면에는 복사용 텍스트 상자가 있습니다.

## 테스트

```bash
python -m pytest -q
```

공식 MCP SDK 상호운용 테스트(선택, SDK는 labtrace 실행에 필요하지 않음):

```bash
python -m venv .mcpvenv && .mcpvenv/bin/pip install mcp
```

```bash
LABTRACE_MCP_PYTHON=.mcpvenv/bin/python python -m pytest -q tests/test_mcp.py
```

## 직접 쓰는 순서 (CLI)
실험별 명령에는 `--exp <실험ID>`를 붙입니다(기본값 `main`, 환경 변수 `LABTRACE_EXP`로도 지정 가능). 버전 ID는 홈 전체에서 고유해야 합니다.

```bash
python -m labtrace --home labhome --exp cookie design fixtures/design.json --by 연구자1
python -m labtrace --home labhome --exp cookie tasks fixtures/tasks.json
python -m labtrace --home labhome notify
python -m labtrace --home labhome import fixtures/cookie_hardness_dirty.csv --by 연구자1
python -m labtrace --home labhome --exp cookie create d1 --raw raw-<id> --by 연구자1
python -m labtrace --home labhome show d1
python -m labtrace --home labhome correct d1 m7 unit N --reason "측정기 단위 확인" --by 연구자1
python -m labtrace --home labhome exclude d1 m8 --reason "측정 실패" --by 연구자1
python -m labtrace --home labhome interpret d1 "B가 더 단단한 경향" --by 연구자1
python -m labtrace --home labhome render d1
python -m labtrace --home labhome approve d1 --by 연구자1 --yes
python -m labtrace --home labhome propose d1 d2 --by 연구자1 --reason "배치 재확인" --set m2.batch_id=A1
python -m labtrace --home labhome impact d1 d2
python -m labtrace --home labhome reproduce d1
python -m labtrace --home labhome verify
```

## CSV 형식 (첫 버전은 이 한 종류만)
헤더가 정확히 `measurement_id,formulation,batch_id,value,unit` 이어야 합니다. 허용 단위는 설계 카드에 적은 반응변수 단위 하나뿐입니다(예: N, g). 단위 환산은 하지 않습니다.
단위 없음·빈칸·배치 불명·ID 중복 → **보류**(분석 미포함 + 승인 차단). 사유를 남긴 정정/제외로만 풀 수 있습니다. 중복 후보는 표시만 합니다.

## 핵심 규칙
- 평균 = 배치 내 평균 → 배치 평균 동일 가중. 배치 간 SD는 배치 2개 이상일 때만; 1개면 **추정 불가(0 아님)**.
- 유의성 검정·검정력·표본수 권고 없음. 실험 단위는 설계 카드에 연구자가 적은 값만 사용(추론 안 함).
- 문장마다 라벨: 직접 관찰 / 연구자 해석 / 가설 / 미확인 / 한계 / 결정 요청 / 계획·진행·처리 기록.
- 승인본은 덮어쓰지 않음(파일 0444, manifest 해시). 정정은 새 버전 초안 → 사람 승인 → 발행.
- PPTX 그림은 도형으로 그림 — 차트 워크북·원본·측정표를 임베드하지 않음.
- 영향 지도는 **이 도구가 만든 산출물만** 추적합니다. 외부에서 편집한 PPT는 추적하지 않습니다.

## 구조
```
labtrace/
  rawstore.py   원본 반입(sha256, 0444)·검증 실패 표시
  dataset.py    CSV 파싱·정제 규칙·이슈 표시
  analysis.py   결과 객체(결정적 계산)·영향 추적용 평탄화(값+근거)
  claims.py     문서 요소(문장·그림) + 의존 키 + 보고서 절/슬라이드 위치
  figure.py     그림 1 (SVG / PPTX 도형)
  report.py     HTML 보고서        deck.py   5장 PPTX(결정적 바이트)
  versions.py   버전·정정·승인·발행·재현
  impact.py     수정 영향 지도      schedule.py  진행표·알림(중복 없음)
  design.py     설계 카드 점검      web.py    로컬 웹 UI      cli.py
  experiments.py 여러 실험
  search.py     ① 다시 찾기        locate.py ② 고칠 곳 찾기     brief.py ③ 즉시 정리
  folder_index.py 기존 폴더 색인(xlsx·pptx, 읽기 전용)
  mcp_server.py MCP 서버(stdio·Streamable HTTP, 읽기 전용 도구 7개, 표준 라이브러리)
scripts/make_folder_sample.py  합성 연구실 폴더 fixture 생성기
fixtures/       합성 CSV·설계 카드·진행표 (쿠키 경도, 한천 겔 강도), folder_sample/(엑셀·PPT·미지원·깨진 파일)
tests/          합격 시험·실패 시험
docs/           DECISIONS.md(판단 기록) · VERIFICATION.md(검증 표) · REFERENCE_REVIEW.md(참고 시스템 검토)
```

## 선택: MCP 서버 (v0.4) — ⚠ 외부 전송 주의
**개인 자료라면 위의 로컬 에이전트를 쓰세요.** MCP로 Claude 데스크톱 등 외부 모델에 연결하면 도구 결과가 **그 모델 제공자에게 전송됩니다.**

MCP 클라이언트(예: Claude 데스크톱, Claude Code)에 연결하면 이렇게 물을 수 있습니다.
- "m2 어디 있었지?" → `find`
- "m2 배치를 A1로 고치면 뭐가 바뀌어?" → `preview_correction`(저장 안 함)
- "쿠키 실험 정리해 줘" / "이번 주 일정 정리해 줘" → `brief_experiment` / `brief_schedule`

수치·위치·정리 내용은 labtrace 코드가 만들고, 언어모델은 그것을 말로 옮기기만 합니다.

```bash
python -m labtrace --home labhome mcp-serve --allow-exp cookie
```

- **읽기 전용**: 도구 7개(gather_evidence, find, where_to_fix, preview_correction, brief_experiment, brief_schedule, list_experiments)는 모두 읽기 전용입니다. 승인·정정·발행·반입은 MCP로 할 수 없고, 연구자가 CLI나 웹에서 직접 합니다.
- ⚠ **데이터 전송**: 도구 결과는 연결한 클라이언트와 **그 모델 제공자에게 전달됩니다.** 미공개 데이터는 `--allow-exp`로 범위를 좁히세요. 실험에 연결되지 않은 폴더 자료는 `--include-unlinked-folders`를 줄 때만 노출됩니다.
- **클라이언트 설정 예시**: 아래 명령은 **이 세션에서 실행해 확인하지 않았습니다.** 각 클라이언트 문서를 확인하세요.

```bash
claude mcp add labtrace -- python -m labtrace --home /절대경로/labhome mcp-serve --allow-exp cookie
```

- 프로토콜 확인 근거: 공식 MCP Python SDK 2.3.0 클라이언트로 상호운용을 테스트했습니다(`tests/mcp_interop_client.py`).
- 왜 이렇게 설계했는지: `docs/REFERENCE_REVIEW.md`(awesome-ai-agents 검토)
