"""Claude Code PreToolUse 훅(Bash): 위험한 명령을 막고, git commit 전에 필수 검사를 강제한다.

- settings.json의 deny 규칙은 글자 패턴이라 빈틈이 있다 → 여기서 한 번 더 막는다.
- git commit이 들어 있으면: ruff → 저장소 규칙 → 비밀값 → pytest. 하나라도 실패하면 커밋을 막는다(종료 코드 2).
이 훅은 Claude가 실행하는 명령에만 걸린다. 사람이 직접 하는 커밋·푸시는 CI(verify.yml의 checks 작업)가 같은 검사를 한다.
"""
from __future__ import annotations

import json
import os
import re
import shlex
import subprocess
import sys

ROOT = os.environ.get("CLAUDE_PROJECT_DIR") or os.getcwd()

DANGEROUS = [
    (r"\bgit\s+push\b[^|;&]*\s(--force(?!-with-lease)|-f)\b", "강제 푸시(--force/-f)는 막혀 있습니다. 필요하면 --force-with-lease를 쓰고 사용자에게 먼저 묻습니다."),
    (r"\bgit\s+push\b[^|;&]*\s(\S*:)?(refs/heads/)?(main|master)(\s|$)", "main 브랜치로 직접 푸시할 수 없습니다. 작업 브랜치에 푸시하고 PR로 합칩니다."),
    (r"\bgit\s+reset\s+[^|;&]*--hard\b", "git reset --hard는 커밋하지 않은 작업을 지웁니다. 사용자에게 먼저 묻습니다."),
    (r"\bgit\s+clean\s+[^|;&]*-[a-zA-Z]*f", "git clean -f는 추적하지 않는 파일을 지웁니다. 사용자에게 먼저 묻습니다."),
    (r"\bgh\s+repo\s+delete\b", "저장소 삭제는 막혀 있습니다."),
    (r"\bgh\s+api\b[^|;&]*(-X|--method)\s*DELETE\b", "GitHub API 삭제 요청은 막혀 있습니다."),
    (r"\bdocker\s+push\b", "이미지 게시(docker push)는 막혀 있습니다. 빌더는 Git 소스 빌드로 배포합니다."),
]
RM_PROTECTED = {"/", "/*", "~", "~/", "$HOME", "${HOME}", ".", "./", "..", "*", ".git", "fixtures", "labtrace", "docs"}
SENSITIVE = re.compile(r"(^|[\s/'\"=<])(\.env(\.(?!example\b|sample\b|template\b)[\w.-]+)?|\.credentials\.json|id_rsa|id_ed25519|[\w.-]+\.pem)(?=$|[\s'\"|;&)])")


def block(msg: str) -> None:
    print(msg, file=sys.stderr)
    sys.exit(2)


def check_rm(cmd: str) -> None:
    for part in re.split(r"&&|\|\||;|\|", cmd):
        try:
            toks = shlex.split(part)
        except ValueError:
            toks = part.split()
        if not toks or os.path.basename(toks[0]) != "rm":
            continue
        flags = "".join(t[1:] for t in toks[1:] if t.startswith("-") and not t.startswith("--"))
        recursive = "r" in flags.lower() or "--recursive" in toks
        if recursive and any(t.rstrip("/") in {p.rstrip("/") for p in RM_PROTECTED} or t in RM_PROTECTED
                             for t in toks[1:] if not t.startswith("-")):
            block(f"보호된 경로를 재귀 삭제하려는 명령입니다: {part.strip()}")


def run_checks(cmd: str) -> None:
    py = sys.executable or "python3"
    steps = [
        ("ruff", ["ruff", "check", "."]),
        ("저장소 규칙", [py, "scripts/check_repo_rules.py"]),
        ("비밀값", [py, "scripts/check_secrets.py", "--pending"]),
        ("pytest", [py, "-m", "pytest", "-q", "-x", "-p", "no:cacheprovider"]),
    ]
    for name, argv in steps:
        try:
            r = subprocess.run(argv, cwd=ROOT, capture_output=True, text=True, encoding="utf-8", errors="replace")
        except FileNotFoundError:
            block(f"커밋 전 검사 '{name}'을 실행할 수 없습니다({argv[0]} 없음). `python -m pip install -e '.[test]'` 후 다시 시도하세요.")
        if r.returncode != 0:
            tail = "\n".join((r.stdout + r.stderr).strip().splitlines()[-25:])
            block(f"커밋 전 검사 실패: {name}\n{tail}\n고친 뒤 다시 커밋하세요(검사를 끄거나 우회하지 마세요).")


def main() -> None:
    try:
        data = json.load(sys.stdin)
    except ValueError:
        return
    cmd = (data.get("tool_input") or {}).get("command") or ""
    for pat, msg in DANGEROUS:
        if re.search(pat, cmd):
            block(msg)
    check_rm(cmd)
    if SENSITIVE.search(cmd):
        block(".env·키 파일을 명령으로 읽거나 다루는 것은 막혀 있습니다(값이 대화 기록·로그에 남음). 필요한 설정 이름만 사용자에게 물어보세요.")
    if re.search(r"\bgit\s+(-\S+\s+)*commit\b", cmd) and "--dry-run" not in cmd:
        run_checks(cmd)


if __name__ == "__main__":
    main()
