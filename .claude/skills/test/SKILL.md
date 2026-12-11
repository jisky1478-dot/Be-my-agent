---
name: test
description: labtrace의 린트·테스트·비밀값 검사를 실행하고 결과를 읽는 절차. 코드를 고친 뒤, 커밋 전에, 또는 "테스트 돌려줘"라고 할 때 사용.
---

# 린트·테스트 실행

1. 설치(처음 한 번): `python -m pip install -e '.[test]' ruff`
2. 린트: `ruff check .` — 규칙은 `pyproject.toml`의 `[tool.ruff]`(문법 오류·정의 안 된 이름·안 쓰는 import/변수). 자동 수정은 `ruff check --fix .` 후 diff를 읽고 확인.
3. 전체 테스트: `python -m pytest -q` (약 40초). 한 파일만: `python -m pytest -q tests/test_security.py`
4. 비밀값 검사: `python scripts/check_secrets.py --all`
5. 저장소 규칙(버전 일치·검증 기록·Dockerfile 배포 제약): `python scripts/check_repo_rules.py`

## 결과 읽기
- `N skipped`는 선택 시험(LibreOffice·poppler 등 외부 도구가 없을 때)입니다. 건너뛴 수가 늘었으면 `pytest -rs`로 이유를 확인합니다.
- 기준일이 필요한 시험은 `tests/conftest.py`가 `LABTRACE_NOW`를 고정합니다. 날짜 때문에 실패하면 이 고정이 빠졌는지 봅니다.
- Windows·Docker에서만 생기는 문제는 여기서 재현되지 않습니다. `docker-verify` 스킬 또는 GitHub Actions 결과를 봅니다.

`git commit` 때는 훅(`.claude/hooks/guard_bash.py`)이 2~5번을 자동으로 실행하고, 실패하면 커밋을 막습니다. 같은 검사를 CI(`checks` 작업)가 모든 푸시에서 다시 합니다.
