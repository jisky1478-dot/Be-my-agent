---
name: release
description: labtrace 새 버전을 낼 때의 절차(버전 번호·검증 기록·README·판단 기록 갱신). "버전 올려", "v0.x.y로 정리", 기능 묶음을 마무리할 때 사용.
---

# 버전 내기

1. **버전 번호**를 두 곳에서 같이 바꿉니다: `labtrace/__init__.py`의 `__version__`, `pyproject.toml`의 `version`. (CI의 `check_repo_rules.py`가 두 값이 다르면 실패시킵니다.)
2. **`docs/VERIFICATION.md` 맨 위**에 항목을 추가합니다. 제목에 `vX.Y.Z`를 넣습니다(현재 버전 항목이 없으면 CI 실패). 형식:
   ```
   ## vX.Y.Z — 한 줄 요약 (YYYY-MM-DD, 계기)
   명령: `python -m pytest -q` → N 통과, M 건너뜀.
   | 시험 | 기대값 | 관측값 | 결과 |
   ```
   실행하지 못한 확인은 **미검증**으로 따로 적습니다.
3. **판단이 있었으면** `docs/DECISIONS.md`에 `### vX.Y.Z 판단 — 주제 (날짜, 계기)` 표(쟁점 | 결정 | 이유 / 반론)를 추가합니다. 이전 결정을 되돌렸으면 그렇다고 씁니다.
4. **사용자에게 보이는 변화**가 있으면 `README.md` 상단 변경 안내를 갱신합니다. 빌더 배포·시연에 영향이 있으면 `docs/COMPETITION_GUIDE.md`도 고칩니다.
5. `test` 스킬로 린트·테스트를 돌린 뒤 커밋합니다. 커밋 메시지 끝에 `(vX.Y.Z)`.
6. 푸시 후 GitHub Actions(`verify`)의 checks·docker·windows 결과를 확인하고, 결과를 VERIFICATION 항목에 반영합니다.
