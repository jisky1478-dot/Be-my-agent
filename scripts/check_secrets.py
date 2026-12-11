"""비밀값·.env가 저장소에 들어가지 않게 막는 검사(Claude 커밋 훅과 CI가 같이 씀).

사용
  python scripts/check_secrets.py            # 스테이징된 변경만(커밋 직전)
  python scripts/check_secrets.py --pending  # 커밋 훅: 스테이징 + 수정분 + 무시되지 않은 새 파일(곧 add될 수 있는 것)
  python scripts/check_secrets.py --all      # 추적 중인 모든 파일(CI)

걸리면 파일·줄·규칙 이름만 찍고(값은 찍지 않음) 종료 코드 1.
시험용 가짜 키는 ci-key- / contest-key- / wrong-key- / old-key- 로 시작하게 짓는다(허용 목록).
"""
from __future__ import annotations

import re
import subprocess
import sys
from pathlib import PurePosixPath

# 경로만으로 막는 파일
BLOCKED_NAME = re.compile(
    r"^(\.env(\..+)?|.*\.pem|.*\.key|.*\.p12|.*\.pfx|id_rsa.*|id_ed25519.*|\.credentials\.json|credentials.*\.json|\.netrc)$",
    re.I)
ALLOWED_NAME = re.compile(r"^\.env\.(example|sample|template)$", re.I)

# 내용으로 막는 패턴(이 파일 자신이 걸리지 않게 일부는 이어 붙여 만든다)
RULES = [
    ("private-key", re.compile("-----BEGIN" + r"[A-Z ]*PRIVATE KEY-----")),
    ("aws-access-key", re.compile(r"\bAKIA[0-9A-Z]{16}\b")),
    ("github-token", re.compile(r"\b(gh[pousr]_[A-Za-z0-9]{36,}|github_pat_[A-Za-z0-9_]{40,})\b")),
    ("anthropic-key", re.compile(r"\bsk-ant-[A-Za-z0-9_\-]{20,}")),
    ("openai-style-key", re.compile(r"\bsk-(proj-)?[A-Za-z0-9]{32,}\b")),
    ("slack-token", re.compile(r"\bxox[abprs]-[A-Za-z0-9-]{10,}")),
    ("google-api-key", re.compile(r"\bAIza[0-9A-Za-z_\-]{35}\b")),
    ("labtrace-api-key", re.compile(
        r"LABTRACE_API_KEY\s*[=:]\s*['\"]?(?!ci-key-|contest-key-|wrong-key-|old-key-|<|\$|\{)[A-Za-z0-9_\-]{16,}")),
]
BINARY = {".pdf", ".pptx", ".xlsx", ".xlsm", ".png", ".jpg", ".jpeg", ".gif", ".zip", ".db", ".ico", ".woff", ".woff2"}


def git(*args: str) -> str:
    return subprocess.run(["git", *args], capture_output=True, text=True, encoding="utf-8", check=True).stdout


def _z(*args: str) -> set[str]:
    return {p for p in git(*args).split("\0") if p}


def changed_paths(mode: str) -> list[str]:
    if mode == "all":
        return sorted(_z("ls-files", "-z"))
    paths = _z("diff", "--cached", "--name-only", "--diff-filter=ACMR", "-z")
    if mode == "pending":
        # 같은 명령 줄의 `git add -A && git commit`은 훅이 도는 시점에 아직 스테이징 전 → 곧 들어갈 수 있는 파일까지 본다
        paths |= _z("diff", "--name-only", "--diff-filter=ACMR", "-z")
        paths |= _z("ls-files", "--others", "--exclude-standard", "-z")
    return sorted(paths)


def read(path: str, mode: str) -> str | None:
    if PurePosixPath(path).suffix.lower() in BINARY:
        return None
    try:
        if mode == "staged":
            data = subprocess.run(["git", "show", f":{path}"], capture_output=True, check=True).stdout
        else:
            with open(path, "rb") as f:
                data = f.read()
    except (OSError, subprocess.CalledProcessError):
        return None
    if len(data) > 5 * 2**20:   # 5 MB 넘는 글 파일은 생성물로 보고 건너뜀(gitleaks가 CI에서 따로 봄)
        return None
    if b"\0" in data[:4096]:
        return None
    return data.decode("utf-8", "replace")


def main(argv: list[str]) -> int:
    mode = "all" if "--all" in argv else "pending" if "--pending" in argv else "staged"
    problems = []
    for path in changed_paths(mode):
        name = PurePosixPath(path).name
        if BLOCKED_NAME.match(name) and not ALLOWED_NAME.match(name):
            problems.append(f"{path}: 커밋하면 안 되는 파일 종류({name})")
            continue
        text = read(path, mode)
        if text is None:
            continue
        for i, line in enumerate(text.splitlines(), 1):
            for rule, rx in RULES:
                if rx.search(line):
                    problems.append(f"{path}:{i}: 비밀값으로 보임({rule})")
    if problems:
        print("비밀값 검사 실패 — 값은 표시하지 않습니다:", file=sys.stderr)
        for p in problems:
            print("  " + p, file=sys.stderr)
        print("실제 키라면 커밋에서 빼고 키를 교체하세요. 시험용이면 ci-key- 등 가짜임이 드러나는 이름으로 바꾸세요.", file=sys.stderr)
        return 1
    print(f"비밀값 검사 통과({mode})")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
