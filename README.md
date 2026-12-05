# labtrace — 연구실 실험·보고 추적 시제품 (v0.1, 로컬 단일 사용자)

> 성공 질문: **발표 직전 데이터의 의미가 바뀌었을 때, 지난 발표를 보존하면서 어떤 그림과 결론을 누가 다시 검토해야 하는지 찾을 수 있는가?**

설계 카드 → 진행표·알림 → CSV 원본(읽기 전용) → 정제 규칙 → 결과 객체 → 그림·보고서(HTML)·5장 PPTX → 정정 초안 → **수정 영향 지도**를 한 흐름으로 잇는 최소 시제품입니다.
모든 예시는 **합성 데이터**입니다. 라이브 AI·API 키·외부 전송 없이 작동합니다.

## 요구 사항
- Python 3.10+ (3.13에서 검증), `python-pptx`(덱 생성), `pytest`(테스트). 그 외는 표준 라이브러리(SQLite, http.server).
- 선택: LibreOffice(`soffice`) + `pdftoppm` — PPTX 렌더링 확인용.

```bash
pip install python-pptx pytest
```

## 바로 실행 (고정 합격 시험 시나리오)

```bash
LABTRACE_NOW=2026-12-07T10:00:00 python -m labtrace --home labhome demo
```

v1 승인·발행 → v2 정정 초안(m2·m3 → A1) → 영향 지도가 터미널에 출력됩니다. 생성물:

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

`http://127.0.0.1:8765/` → 개요(설계 카드·점검 질문·진행표·알림) / 버전 / `v1→v2` 영향 지도 / 승인 폼.

## 테스트

```bash
python -m pytest -q
```

## 직접 쓰는 순서 (CLI)

```bash
python -m labtrace --home labhome design fixtures/design.json --by 연구자1
python -m labtrace --home labhome tasks fixtures/tasks.json
python -m labtrace --home labhome notify
python -m labtrace --home labhome import fixtures/cookie_hardness_dirty.csv --by 연구자1
python -m labtrace --home labhome create d1 --raw raw-<id> --by 연구자1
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
헤더가 정확히 `measurement_id,formulation,batch_id,value,unit` 이어야 합니다. 허용 단위: `N`(환산 없음).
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
fixtures/       합성 CSV·설계 카드·진행표
tests/          합격 시험·실패 시험
docs/           DECISIONS.md(판단 기록) · VERIFICATION.md(검증 표)
```
