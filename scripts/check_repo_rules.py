"""CLAUDE.md의 규칙 중 기계로 확인할 수 있는 것을 검사한다(Claude 커밋 훅과 CI가 같이 씀).

- 버전 번호: labtrace/__init__.py 와 pyproject.toml 이 같아야 함
- 검증 기록: docs/VERIFICATION.md 에 현재 버전 항목이 있어야 함(v0.8.2처럼 기록이 빠지는 일 방지)
- Dockerfile 배포 제약: 포트 8000(8080 금지), 금지 환경 변수 이름, WITH_OFFICE=0, MCP 전용·읽기 전용 CMD
"""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FORBIDDEN_ENV = re.compile(r"^(PORT|PATH|AGENTFLOW_\w*|KUBERNETES_\w*)$")


def main() -> int:
    errors = []
    init = (ROOT / "labtrace" / "__init__.py").read_text(encoding="utf-8")
    pyproj = (ROOT / "pyproject.toml").read_text(encoding="utf-8")
    v_init = re.search(r'__version__\s*=\s*"([^"]+)"', init)
    v_proj = re.search(r'(?m)^version\s*=\s*"([^"]+)"', pyproj)
    v_init, v_proj = (v_init and v_init.group(1)), (v_proj and v_proj.group(1))
    if not v_init or v_init != v_proj:
        errors.append(f"버전 불일치: labtrace/__init__.py={v_init}, pyproject.toml={v_proj}")
    else:
        ver = v_init
        short = ver[:-2] if ver.endswith(".0") else ver
        verif = (ROOT / "docs" / "VERIFICATION.md").read_text(encoding="utf-8")
        heads = [ln for ln in verif.splitlines() if ln.startswith("## ")]
        if not any(re.search(rf"v{re.escape(v)}(?![\d.])", h) for h in heads for v in {ver, short}):
            errors.append(f"docs/VERIFICATION.md에 v{ver} 항목(## 제목)이 없음 — release 스킬 2번 참고")

    docker = (ROOT / "Dockerfile").read_text(encoding="utf-8")
    code = "\n".join(ln for ln in docker.splitlines() if not ln.lstrip().startswith("#"))
    if not re.search(r"(?m)^EXPOSE\s+8000\s*$", code):
        errors.append("Dockerfile: EXPOSE 8000 이 없음")
    if re.search(r"\b8080\b", code):
        errors.append("Dockerfile: 8080은 빌더가 거부하는 포트")
    for m in re.finditer(r"(?m)^\s*(?:ENV|ARG)\s+(.+?)(?<!\\)$", code.replace("\\\n", " ")):
        for name in re.findall(r"([A-Za-z_][A-Za-z0-9_]*)\s*=", m.group(1)) or [m.group(1).split()[0]]:
            if FORBIDDEN_ENV.match(name):
                errors.append(f"Dockerfile: 빌더 금지 환경 변수 이름 {name}")
    if not re.search(r"(?m)^ARG\s+WITH_OFFICE=0\s*$", code):
        errors.append("Dockerfile: ARG WITH_OFFICE=0 이어야 함(CVE-2026-6653로 빌더 검수 반려)")
    cmd = re.search(r"(?m)^CMD\s+(\[.*\])\s*$", code)
    try:
        args = json.loads(cmd.group(1)) if cmd else []
    except ValueError:
        args = []
    for flag in ("--mcp-only", "--readonly-web"):
        if flag not in args:
            errors.append(f"Dockerfile: 기본 CMD에 {flag} 가 없음(배포는 MCP 전용·읽기 전용)")

    if errors:
        print("저장소 규칙 검사 실패:", file=sys.stderr)
        for e in errors:
            print("  " + e, file=sys.stderr)
        return 1
    print(f"저장소 규칙 검사 통과(v{v_init})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
