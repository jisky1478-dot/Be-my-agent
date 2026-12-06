"""PPTX '원본 모양' 렌더링: 슬라이드를 실제 오피스 엔진으로 그려 이미지로 보여 준다(읽기 전용, 캐시).

왜 필요한가
- python-pptx로 글상자·표를 HTML로 '흉내' 내면 표 스타일(테마 색·줄무늬), 병합 셀, 셀 색, 글꼴 줄바꿈,
  레이아웃·마스터 상속이 빠져 원본과 다르게 보이고, 일부가 슬라이드 밖으로 잘린다.
- 그래서 PPTX → PDF 변환은 오피스 엔진에 맡긴다.
  1) Windows + PowerPoint 설치: PowerPoint 자체로 PDF 저장(가장 원본에 가까움). ※ Windows가 없어 실행 확인 못 함.
  2) LibreOffice(soffice): 무료 오피스. 글꼴이 PC에 없으면 대체 글꼴로 그려 줄바꿈이 약간 다를 수 있다.
  3) 둘 다 없으면 None → 호출한 쪽이 단순 재현(HTML)으로 대체하고 그 사실을 화면에 알린다.
- PDF → 슬라이드 이미지(JPEG)는 pdftoppm(poppler)로 만든다. 없으면 브라우저 내장 PDF 보기로 연다.

원칙
- 원본 파일은 읽기만 한다. 변환은 임시 폴더의 사본으로 하고, 결과는 <홈>/cache/slides/<원본 sha256>.* 에만 쓴다.
- 캐시 키가 내용 해시라서 파일이 바뀌면 자동으로 새로 변환된다.
- 숨긴 슬라이드는 PDF에 들어가지 않는다(PowerPoint·LibreOffice 공통) → 슬라이드 번호와 PDF 쪽 번호를 따로 매핑한다.
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
from pathlib import Path

from .util import sha256_file

SHA_RE = re.compile(r"^[0-9a-f]{64}$")
CONVERT_TIMEOUT = int(os.environ.get("LABTRACE_RENDER_TIMEOUT", "240"))
IMG_LONG_SIDE = 1600

_convert_lock = threading.Lock()          # 오피스 엔진은 한 번에 하나만 돌린다(CPU·프로필 잠금 충돌 방지)
_jobs: dict[str, threading.Event] = {}    # sha → 변환 완료 이벤트(같은 파일을 두 번 변환하지 않음)
_jobs_lock = threading.Lock()
_fail: dict[str, str] = {}                # sha → 실패 사유(같은 파일로 계속 재시도하지 않음)
_pages: dict[str, int] = {}


def cache_dir(home) -> Path:
    d = home.path / "cache" / "slides"
    d.mkdir(parents=True, exist_ok=True)
    return d


# ------------------------------------------------------------------ 엔진 찾기

def find_soffice() -> str | None:
    env = os.environ.get("LABTRACE_SOFFICE")
    if env:
        return env if Path(env).exists() else None
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    cands = []
    if sys.platform.startswith("win"):
        for base in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)")):
            if base:
                cands.append(Path(base) / "LibreOffice" / "program" / "soffice.exe")
    elif sys.platform == "darwin":
        cands.append(Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"))
    return next((str(c) for c in cands if c.exists()), None)


def find_pdftoppm() -> str | None:
    return os.environ.get("LABTRACE_PDFTOPPM") or shutil.which("pdftoppm")


def _has_powerpoint() -> bool:
    if not sys.platform.startswith("win"):
        return False
    try:
        import winreg  # type: ignore
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application"))
        return True
    except Exception:
        return False


def engine() -> str | None:
    """사용할 변환 엔진 이름. LABTRACE_RENDERER=off|libreoffice|powerpoint 로 강제할 수 있다."""
    want = (os.environ.get("LABTRACE_RENDERER") or "").lower()
    if want in ("off", "none", "0"):
        return None
    if want in ("", "powerpoint") and _has_powerpoint():
        return "PowerPoint"
    if want in ("", "libreoffice") and find_soffice():
        return "LibreOffice"
    return None


# ------------------------------------------------------------------ 변환

_PS_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject PowerPoint.Application
$pres = $app.Presentations.Open($args[0], $true, $false, $false)
try { $pres.SaveAs($args[1], 32) } finally { $pres.Close() }
if ($app.Presentations.Count -eq 0) { $app.Quit() }
"""


def _convert_powerpoint(src: Path, out_pdf: Path) -> None:
    ps = out_pdf.with_suffix(".ps1")
    ps.write_text(_PS_SCRIPT, "utf-8-sig")
    r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", str(ps),
                        str(src), str(out_pdf)], capture_output=True, timeout=CONVERT_TIMEOUT)
    if r.returncode != 0 or not out_pdf.exists():
        raise RuntimeError("PowerPoint 변환 실패: " + (r.stderr or r.stdout).decode("utf-8", "replace")[-300:])


def _convert_libreoffice(home, src: Path, out_dir: Path) -> Path:
    exe = find_soffice()
    if not exe:
        raise RuntimeError("LibreOffice(soffice)를 찾지 못함")
    profile = (home.path / "cache" / "lo_profile").resolve()   # 첫 실행 프로필 생성 비용을 한 번만 치르도록 재사용
    profile.mkdir(parents=True, exist_ok=True)
    cmd = [exe, "--headless", "--norestore", "--nolockcheck", "--nodefault", "--nologo",
           f"-env:UserInstallation={profile.as_uri()}", "--convert-to", "pdf", "--outdir", str(out_dir), str(src)]
    r = subprocess.run(cmd, capture_output=True, timeout=CONVERT_TIMEOUT)
    pdf = out_dir / (src.stem + ".pdf")
    if not pdf.exists():
        raise RuntimeError("LibreOffice 변환 실패: " + (r.stderr or r.stdout).decode("utf-8", "replace")[-300:])
    return pdf


def _convert(home, src: Path, sha: str) -> Path:
    dest = cache_dir(home) / f"{sha}.pdf"
    eng = engine()
    if not eng:
        raise RuntimeError("변환 엔진 없음")
    with _convert_lock, tempfile.TemporaryDirectory(prefix="labtrace_render_") as td:
        tdp = Path(td)
        work = tdp / "in.pptx"            # 한글·공백 경로 문제를 피하려고 ASCII 이름 사본으로 변환
        shutil.copyfile(src, work)
        if eng == "PowerPoint":
            try:
                _convert_powerpoint(work, tdp / "in.pdf")
                pdf = tdp / "in.pdf"
            except Exception:
                if not find_soffice():
                    raise
                pdf = _convert_libreoffice(home, work, tdp)
        else:
            pdf = _convert_libreoffice(home, work, tdp)
        tmp = dest.with_suffix(".pdf.part")
        shutil.move(str(pdf), tmp)
        os.replace(tmp, dest)
        (cache_dir(home) / f"{sha}.engine").write_text(eng, "utf-8")
    return dest


def cached_pdf(home, sha: str) -> Path | None:
    if not SHA_RE.match(sha or ""):
        return None
    p = cache_dir(home) / f"{sha}.pdf"
    return p if p.exists() else None


def engine_used(home, sha: str) -> str:
    p = cache_dir(home) / f"{sha}.engine"
    return p.read_text("utf-8").strip() if p.exists() else (engine() or "")


def start(home, src: Path, sha: str | None = None) -> tuple[str, threading.Event | None]:
    """변환을 (필요하면) 백그라운드로 시작한다. 반환: (sha, 완료 이벤트 또는 None=이미 있음/불가)."""
    src = Path(src)
    sha = sha or sha256_file(src)
    if cached_pdf(home, sha) or sha in _fail or not engine():
        return sha, None
    with _jobs_lock:
        ev = _jobs.get(sha)
        if ev is not None:
            return sha, ev
        ev = _jobs[sha] = threading.Event()

    def run():
        try:
            _convert(home, src, sha)
        except Exception as e:  # 손상 파일·시간 초과 등: 사유를 남기고 단순 재현으로 대체
            _fail[sha] = f"{type(e).__name__}: {e}"[:300]
        finally:
            ev.set()
            with _jobs_lock:
                _jobs.pop(sha, None)
    threading.Thread(target=run, daemon=True, name=f"render-{sha[:8]}").start()
    return sha, ev


def ensure_pdf(home, src: Path, sha: str | None = None, wait: float | None = 20.0) -> tuple[str, Path | None, str]:
    """반환: (sha, PDF 경로 또는 None, 상태 'ok'|'pending'|'failed'|'unavailable')."""
    sha, ev = start(home, src, sha)
    if ev is not None:
        ev.wait(wait)
    pdf = cached_pdf(home, sha)
    if pdf:
        return sha, pdf, "ok"
    if sha in _fail:
        return sha, None, "failed"
    if not engine():
        return sha, None, "unavailable"
    return sha, None, "pending"


def failure(sha: str) -> str:
    return _fail.get(sha, "")


def page_count(pdf: Path) -> int:
    key = f"{pdf}:{pdf.stat().st_mtime_ns}"
    if key not in _pages:
        from pypdf import PdfReader
        _pages[key] = len(PdfReader(str(pdf)).pages)
    return _pages[key]


def slide_image(home, sha: str, page: int) -> Path | None:
    """PDF n쪽 → JPEG(캐시). pdftoppm이 없으면 None(호출 쪽에서 PDF 보기로 대체)."""
    pdf = cached_pdf(home, sha)
    exe = find_pdftoppm()
    if not pdf or not exe or page < 1:
        return None
    out = cache_dir(home) / f"{sha}-{page}.jpg"
    if out.exists():
        return out
    with tempfile.TemporaryDirectory(prefix="labtrace_img_") as td:
        base = Path(td) / "p"
        r = subprocess.run([exe, "-f", str(page), "-l", str(page), "-singlefile", "-jpeg", "-jpegopt", "quality=88",
                            "-scale-to", str(IMG_LONG_SIDE), str(pdf), str(base)], capture_output=True, timeout=120)
        made = base.with_suffix(".jpg")
        if r.returncode != 0 or not made.exists():
            return None
        tmp = out.with_suffix(".jpg.part")
        shutil.move(str(made), tmp)
        os.replace(tmp, out)
    return out


def prerender_library(home, wait: bool = False) -> dict:
    """색인된 PPT 전부를 미리 변환한다(데모 프리로드·배포 이미지 빌드용). 반환: {ok, failed, skipped}."""
    from . import library
    rep = {"ok": 0, "failed": 0, "skipped": 0, "engine": engine() or "없음"}
    rows = home.q("SELECT f.id FROM ext_files f WHERE f.kind='PPT' AND f.status='색인됨'")
    for r in rows:
        rec = library.file_record(home, r["id"])
        p = Path(rec["full"])
        if not p.exists():
            rep["skipped"] += 1
            continue
        _, pdf, st = ensure_pdf(home, p, rec["sha256"], wait=CONVERT_TIMEOUT if wait else 0)
        rep["ok" if pdf else "failed" if st == "failed" else "skipped"] += 1
    for deck in sorted(list(home.path.glob("published/*/deck.pptx")) + list(home.path.glob("drafts/*/deck.pptx"))):
        _, pdf, st = ensure_pdf(home, deck, None, wait=CONVERT_TIMEOUT if wait else 0)   # 보고서의 '슬라이드' 탭
        rep["ok" if pdf else "failed" if st == "failed" else "skipped"] += 1
    return rep
