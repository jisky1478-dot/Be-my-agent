"""Claude Code PreToolUse 훅(Read·Edit·Write 등): .env·키 파일을 열지 못하게 막는다.

파일 내용을 읽으면 값이 대화 기록에 남는다. settings.json의 deny 규칙과 같은 목적의 두 번째 잠금.
.env.example·.env.sample·.env.template 은 허용.
"""
from __future__ import annotations

import json
import os
import re
import sys

BLOCKED = re.compile(r"^(\.env(\.(?!example$|sample$|template$).+)?|.*\.pem|.*\.p12|.*\.pfx|id_rsa.*|id_ed25519.*|\.credentials\.json|\.netrc)$", re.I)


def main() -> None:
    try:
        data = json.load(sys.stdin)
    except ValueError:
        return
    ti = data.get("tool_input") or {}
    for key in ("file_path", "notebook_path", "path"):
        p = ti.get(key)
        if p and BLOCKED.match(os.path.basename(str(p).rstrip("/"))):
            print(f"{os.path.basename(p)}: 비밀값이 들어 있을 수 있는 파일이라 열 수 없습니다. 필요한 설정 이름만 사용자에게 물어보세요.", file=sys.stderr)
            sys.exit(2)


if __name__ == "__main__":
    main()
