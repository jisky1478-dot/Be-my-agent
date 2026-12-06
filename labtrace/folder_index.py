"""기존 연구 폴더 색인 (읽기 전용): Excel 원자료(.xlsx) · 랩미팅 PPT(.pptx).

원칙
- 원본 폴더의 파일은 읽기만 한다(쓰기·이동·잠금 파일 생성 없음). 색인 결과는 labtrace DB에만 저장.
- 다시 색인하면 크기·수정 시각·sha256이 바뀐 파일만 다시 읽는다. 사라진 파일은 '삭제됨'으로 표시하고 지우지 않는다.
- 지원하지 않는 형식(.xls/.ppt 등)이나 읽기 실패는 숨기지 않고 상태로 남긴다.
- xlsx는 표준 라이브러리(zipfile+XML)로 읽는다: 공유 문자열·인라인 문자열·수식 캐시값·날짜 서식·1904 날짜 체계.
  수식에 캐시값이 없으면 '(수식 =…, 계산값 없음)'으로 표시하고 값을 추측하지 않는다.
- pdf는 pypdf로 쪽마다 글자를 읽는다. 글자가 없는 스캔 PDF는 '글자 없음'으로 표시(OCR 미지원). 암호 PDF는 읽기 실패.
- pptx는 python-pptx로 읽는다: 제목·텍스트·표·그룹 도형·차트(제목·계열·항목)·발표자 노트. 이미지 속 글자는 읽지 못한다(개수만 표시).
"""
from __future__ import annotations

import os
import re
import time
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path
from xml.etree import ElementTree as ET

from .util import TZ, now_iso, sha256_file

SUPPORTED = {".xlsx": "엑셀", ".xlsm": "엑셀", ".pptx": "PPT", ".pdf": "PDF"}
KNOWN_UNSUPPORTED = {".xls": "구형 엑셀(.xls) — .xlsx로 저장하면 색인 가능",
                     ".ppt": "구형 PPT(.ppt) — .pptx로 저장하면 색인 가능",
                     ".csv": "CSV — labtrace import로 원본 반입 권장",
                     ".docx": "Word — 다음 단계 지원 예정", ".hwp": "한글(.hwp) — 미지원"}
MAX_ROWS_PER_SHEET = 50000

SCHEMA = """
CREATE TABLE IF NOT EXISTS sources(id INTEGER PRIMARY KEY AUTOINCREMENT, path TEXT UNIQUE, experiment_id TEXT,
  added_at TEXT, last_scan_at TEXT);
CREATE TABLE IF NOT EXISTS ext_files(id INTEGER PRIMARY KEY AUTOINCREMENT, source_id INTEGER, relpath TEXT, kind TEXT,
  size INTEGER, mtime REAL, sha256 TEXT, status TEXT, message TEXT, scanned_at TEXT, date_hint TEXT, n_chunks INTEGER,
  UNIQUE(source_id, relpath));
CREATE TABLE IF NOT EXISTS ext_chunks(file_id INTEGER, ord INTEGER, loc TEXT, text TEXT, text_lower TEXT);
CREATE INDEX IF NOT EXISTS ext_chunks_file ON ext_chunks(file_id);
"""


def init(home):
    with home._lock:
        home.conn.executescript(SCHEMA)
        home.conn.commit()


# ------------------------------------------------------------------ xlsx

def _local(tag):
    return tag.rsplit("}", 1)[-1]


def _children(el, name):
    return [c for c in el if _local(c.tag) == name]


def _text_of(el):
    """<si>/<is>: 직접 <t> 또는 <r><t> 들을 이어 붙임. 후리가나(<rPh>)는 제외."""
    out = []
    for c in el:
        n = _local(c.tag)
        if n == "t":
            out.append(c.text or "")
        elif n == "r":
            out += [(t.text or "") for t in c if _local(t.tag) == "t"]
    return "".join(out)


_BUILTIN_DATE = set(range(14, 23)) | {45, 46, 47}


def _is_date_fmt(code: str) -> bool:
    code = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', "", code.lower())
    return bool(re.search(r"[ymdh]", code)) and "general" not in code


def _fmt_num(s: str) -> str:
    try:
        x = float(s)
    except ValueError:
        return s
    if x.is_integer() and abs(x) < 1e15:
        return str(int(x))
    return f"{x:.10g}"


def _col_letters(ref: str) -> str:
    return re.match(r"[A-Z]+", ref).group(0) if ref and re.match(r"[A-Z]+", ref) else ""


def iter_xlsx(path: Path):
    """시트 행을 차례로 낸다: (시트 이름, 행 번호 문자열, [(열 문자, 값)]). 빈 행은 건너뜀."""
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        shared = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            shared = [_text_of(si) for si in root if _local(si.tag) == "si"]
        date_styles, date1904 = set(), False
        if "xl/styles.xml" in names:
            st = ET.fromstring(z.read("xl/styles.xml"))
            custom = {}
            for el in st.iter():
                if _local(el.tag) == "numFmt":
                    custom[int(el.get("numFmtId"))] = el.get("formatCode", "")
            xfs = next((el for el in st if _local(el.tag) == "cellXfs"), None)
            if xfs is not None:
                for i, xf in enumerate(_children(xfs, "xf")):
                    fid = int(xf.get("numFmtId", 0))
                    if fid in _BUILTIN_DATE or (fid in custom and _is_date_fmt(custom[fid])):
                        date_styles.add(i)
        wbx = ET.fromstring(z.read("xl/workbook.xml"))
        for el in wbx.iter():
            if _local(el.tag) == "workbookPr" and el.get("date1904") in ("1", "true"):
                date1904 = True
        rels = {}
        relx = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        for r in relx:
            t = r.get("Target", "")
            t = t.lstrip("/") if t.startswith("/") else "xl/" + t
            rels[r.get("Id")] = os.path.normpath(t).replace(os.sep, "/")
        sheets = []
        for el in wbx.iter():
            if _local(el.tag) == "sheet":
                rid = next((v for k, v in el.attrib.items() if k.endswith("}id")), None)
                sheets.append((el.get("name"), rels.get(rid)))
        epoch = date(1904, 1, 1) if date1904 else date(1899, 12, 30)
        for sname, target in sheets:
            if not target or target not in names:
                continue
            for _, row in ET.iterparse(z.open(target)):
                if _local(row.tag) != "row":
                    continue
                rnum = row.get("r", "?")
                cells = []
                for c in _children(row, "c"):
                    t, sidx = c.get("t"), int(c.get("s", 0))
                    v = next((x.text for x in c if _local(x.tag) == "v"), None)
                    f = next((x.text for x in c if _local(x.tag) == "f"), None)
                    if t == "s" and v is not None:
                        val = shared[int(v)] if int(v) < len(shared) else ""
                    elif t == "inlineStr":
                        is_ = next((x for x in c if _local(x.tag) == "is"), None)
                        val = _text_of(is_) if is_ is not None else ""
                    elif t == "b":
                        val = "TRUE" if v == "1" else "FALSE"
                    elif t in ("str", "e"):
                        val = v or ""
                    elif v is not None:
                        val = _fmt_num(v)
                        if sidx in date_styles:
                            try:
                                d = datetime.combine(epoch, datetime.min.time()) + timedelta(days=float(v))
                                val = d.date().isoformat() if float(v).is_integer() else d.isoformat(timespec="minutes")
                            except (ValueError, OverflowError):
                                pass
                    elif f:
                        val = f"(수식 ={f}, 계산값 없음)"
                    else:
                        val = ""
                    if val != "":
                        cells.append((_col_letters(c.get("r", "")), val))
                row.clear()
                if cells:
                    yield sname, rnum, cells




def read_xlsx(path: Path) -> list[dict]:
    """반환: [{loc, text}] — 시트의 행 하나가 한 조각. 첫 행이 글자 위주면 열 이름으로 쓴다."""
    chunks, state = [], {}
    for sname, rnum, cells in iter_xlsx(path):
        st = state.setdefault(sname, {"header": None, "n": 0, "stop": False})
        if st["stop"]:
            continue
        st["n"] += 1
        if st["n"] > MAX_ROWS_PER_SHEET:
            chunks.append({"loc": f"시트 '{sname}'", "text": f"(행 {MAX_ROWS_PER_SHEET}개 초과 — 이후 행은 색인하지 않음)"})
            st["stop"] = True
            continue
        if st["header"] is None:
            texty = sum(1 for _, v in cells if not re.fullmatch(r"-?[\d.]+(e-?\d+)?", v))
            if texty * 2 >= len(cells):
                st["header"] = dict(cells)
                chunks.append({"loc": f"시트 '{sname}' · {rnum}행(열 이름)", "text": " | ".join(v for _, v in cells)})
                continue
            st["header"] = {}
        parts = [f"{st['header'][col]}: {v}" if st["header"].get(col) else v for col, v in cells]
        chunks.append({"loc": f"시트 '{sname}' · {rnum}행", "text": " | ".join(parts)})
    return chunks


# ------------------------------------------------------------------ pptx

def read_pptx(path: Path) -> list[dict]:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    prs = Presentation(str(path))
    chunks = []

    def walk(shapes, acc, counts):
        for sh in shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                walk(sh.shapes, acc, counts)
                continue
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                counts["img"] += 1
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
                t = sh.text_frame.text.strip()
                if t:
                    acc.append(t.replace("\n", " / "))
            if getattr(sh, "has_table", False) and sh.has_table:
                for r in sh.table.rows:
                    acc.append("표: " + " | ".join(c.text.strip() for c in r.cells))
            if getattr(sh, "has_chart", False) and sh.has_chart:
                ch = sh.chart
                parts = []
                if ch.has_title and ch.chart_title.has_text_frame:
                    parts.append(ch.chart_title.text_frame.text)
                try:
                    plot = ch.plots[0]
                    parts.append("항목 " + ", ".join(str(c) for c in plot.categories))
                    for s in plot.series:
                        parts.append(f"계열 {s.name}: " + ", ".join(_fmt_num(str(v)) for v in s.values))
                except (IndexError, Exception):
                    pass
                acc.append("차트: " + " · ".join(parts))

    for i, s in enumerate(prs.slides, 1):
        acc, counts = [], {"img": 0}
        walk(s.shapes, acc, counts)
        title = s.shapes.title.text.strip() if s.shapes.title is not None and s.shapes.title.has_text_frame else ""
        if counts["img"]:
            acc.append(f"(이미지 {counts['img']}개 — 이미지 속 글자는 검색 안 됨)")
        loc = f"슬라이드 {i}" + (f" '{title}'" if title else "")
        chunks.append({"loc": loc, "text": " · ".join(acc) or "(텍스트 없음)"})
        if s.has_notes_slide:
            nt = s.notes_slide.notes_text_frame.text.strip() if s.notes_slide.notes_text_frame else ""
            if nt:
                chunks.append({"loc": f"슬라이드 {i} 발표자 노트", "text": nt.replace("\n", " / ")})
    return chunks


# ------------------------------------------------------------------ pdf

PDF_CHUNK = 600
NO_TEXT = "글자 없음"
NO_TEXT_MSG = "글자가 없는 PDF(스캔 이미지로 보임) — 글자 인식(OCR)은 지원하지 않아 검색되지 않습니다"


# 글꼴이 바뀌는 곳(숫자·영문 글꼴 ↔ 한글 글꼴)에 추출기가 공백을 넣는 경우가 있다: pdftotext, pypdf 7.x.
# 예) '11 월 20 일', '24 시간', '4 °C 에서', '( 배치 3 개 )'. 확실한 모양만 되돌린다 — 'G2 배치', 'TA.XT 텍스처'처럼
# 원래 띄어 쓴 곳은 건드리지 않도록 '숫자 + 단위 한 단어', '기호 단위 + 조사 한 단어', 괄호 안쪽 공백만 붙인다.
_B = r"(?=[\s.,;:!?)\]~·/-]|$)"                       # 단위·조사 뒤는 단어 경계여야 한다('3 번째'·'배치'는 제외)
_KO_UNIT = re.compile(r"(\d) (시간|가지|년|월|일|시|분|초|번|개|쪽|회|차|주|명|배|장|층|건|권|종|점|곳|줄|행|열|도|세)" + _B)
_KO_PARTICLE = re.compile(r"(°C|°F|%|\)) (에서|에게|으로|로|에|의|은|는|이|가|을|를|와|과|보다)" + _B)
_PAREN_IN = (re.compile(r"\( (?=\S)"), re.compile(r"(?<=\S) \)"))
_PAREN_UNIT = re.compile(r"([가-힣]) (\([A-Za-z0-9%°/.·]{1,8}\))")   # '경도 (N)' → '경도(N)'


def tidy_ko_spacing(ln: str) -> str:
    ln = _KO_UNIT.sub(r"\1\2", ln)
    ln = _KO_UNIT.sub(r"\1\2", ln)                    # '11 월 20 일'처럼 겹친 경우
    ln = _KO_PARTICLE.sub(r"\1\2", ln)
    ln = _PAREN_IN[1].sub(")", _PAREN_IN[0].sub("(", ln))
    return _PAREN_UNIT.sub(r"\1\2", ln)


def _clean_pdf_text(t: str) -> list[str]:
    t = t.replace("\x00", "").replace("\r", "\n")
    t = re.sub(r"(\w)-\n(\w)", r"\1\2", t)          # 줄 끝 하이픈으로 끊긴 영어 단어 잇기
    return [tidy_ko_spacing(ln.strip()) for ln in t.split("\n") if ln.strip()]


def _pdftotext_pages(path: Path) -> list[str] | None:
    """poppler의 pdftotext가 있으면 쪽별 글자를 빠르게 뽑는다(276쪽 글 PDF 기준 pypdf 8.7초 → 0.6초, 이 개발 환경 측정).
    없거나 실패(암호 PDF 등)하면 None → pypdf로 읽는다. LABTRACE_PDF_ENGINE=pypdf 로 끌 수 있다."""
    import shutil
    import subprocess
    if os.environ.get("LABTRACE_PDF_ENGINE", "").lower() == "pypdf":
        return None
    exe = os.environ.get("LABTRACE_PDFTOTEXT") or shutil.which("pdftotext")
    if not exe:
        return None
    try:
        r = subprocess.run([exe, "-enc", "UTF-8", "-eol", "unix", str(path), "-"], capture_output=True, timeout=300)
    except (OSError, subprocess.SubprocessError):
        return None
    if r.returncode != 0:
        return None
    pages = r.stdout.decode("utf-8", "replace").split("\f")
    if pages and not pages[-1].strip():
        pages = pages[:-1]   # 마지막 쪽 뒤의 쪽 나눔 문자
    return pages


def _chunk_pages(pages_lines) -> list[dict]:
    chunks = []
    for i, lines in pages_lines:
        if isinstance(lines, str):          # 이 쪽을 읽지 못한 사유
            chunks.append({"loc": f"{i}쪽", "text": lines})
            continue
        buf = ""
        for ln in lines:
            if buf and len(buf) + len(ln) > PDF_CHUNK:
                chunks.append({"loc": f"{i}쪽", "text": buf})
                buf = ""
            buf = (buf + ln) if ln[:1] in ")]},.;:" else f"{buf} {ln}".strip()   # 다음 줄로 밀린 닫는 괄호·문장부호
        if buf:
            chunks.append({"loc": f"{i}쪽", "text": buf})
    return chunks


FAST_PDF_MIN_PAGES = int(os.environ.get("LABTRACE_FAST_PDF_PAGES", "30"))


def _page_count(path: Path) -> int | None:
    try:
        from pypdf import PdfReader
        r = PdfReader(str(path))
        return None if r.is_encrypted else len(r.pages)
    except Exception:
        return None


def read_pdf(path: Path) -> list[dict]:
    """반환: [{loc: 'N쪽', text}] — 쪽마다 줄을 모아 약 600자씩 나눈다.
    쪽이 많은 PDF(기본 30쪽 초과)만 pdftotext로 읽는다: pypdf가 느린 경우다. 작은 PDF는 pypdf가 충분히 빠르고,
    pdftotext(그리고 pypdf 7.x)는 글꼴이 바뀌는 곳에 공백을 넣는 일이 있어('11월'→'11 월') tidy_ko_spacing으로
    확실한 모양만 되돌린다.
    (검색은 PDF 글자의 공백 없는 사본도 함께 색인하므로 어느 쪽이든 찾아진다.)"""
    n = _page_count(path)
    if n is not None and n > FAST_PDF_MIN_PAGES:
        fast = _pdftotext_pages(path)
        if fast is not None:
            return _chunk_pages((i, _clean_pdf_text(t)) for i, t in enumerate(fast, 1))
    try:
        from pypdf import PdfReader
    except ImportError as e:
        raise RuntimeError("PDF를 읽으려면 pypdf가 필요합니다(설치 파일을 다시 실행하세요).") from e
    r = PdfReader(str(path))
    if r.is_encrypted:
        try:
            ok = r.decrypt("")
        except Exception as e:
            if "cryptography" in str(e).lower():
                raise ValueError("AES 암호화 PDF입니다 — 암호를 풀어 저장하거나 'pip install cryptography'를 설치해 주세요.") from e
            ok = 0
        if not ok:
            raise ValueError("암호가 걸린 PDF입니다 — 암호를 풀어 저장한 뒤 넣어 주세요.")
    def pages():
        for i, page in enumerate(r.pages, 1):
            try:
                yield i, _clean_pdf_text(page.extract_text() or "")
            except Exception as e:
                yield i, f"(이 쪽은 글자를 읽지 못함: {type(e).__name__})"
    return _chunk_pages(pages())


# ------------------------------------------------------------------ scan

def _search_text(rel: str, c: dict, kind: str) -> str:
    """검색용 소문자 글. PDF는 글자 사이에 공백이 끼는 경우가 많아('연구자 1') 공백을 뺀 사본을 덧붙인다."""
    t = (Path(rel).name + " " + c["loc"] + " " + c["text"]).lower()
    if kind == "PDF":
        t += " \x1f " + re.sub(r"\s+", "", c["text"].lower())
    return t


_DATE_PATS = [(r"(20\d\d)[-_.](\d\d)[-_.](\d\d)", lambda m: (m[1], m[2], m[3])),
              (r"(?<!\d)(20\d\d)(\d\d)(\d\d)(?!\d)", lambda m: (m[1], m[2], m[3])),
              (r"(?<!\d)(2\d)(\d\d)(\d\d)(?!\d)", lambda m: ("20" + m[1], m[2], m[3]))]


def date_basis(relpath: str) -> str:
    """date_hint가 무엇을 근거로 했는지: '파일명'(이름에 날짜가 있음) 또는 '수정일'(이름에 날짜가 없어 파일 수정 시각 사용)."""
    name = Path(relpath).name
    for pat, fn in _DATE_PATS:
        m = re.search(pat, name)
        if m:
            try:
                date(*(int(x) for x in fn(m)))
                return "파일명"
            except ValueError:
                pass
    return "수정일"


def date_hint(relpath: str, mtime: float) -> str:
    name = Path(relpath).name
    for pat, fn in _DATE_PATS:
        m = re.search(pat, name)
        if m:
            y, mo, d = fn(m)
            try:
                return date(int(y), int(mo), int(d)).isoformat()
            except ValueError:
                pass
    return datetime.fromtimestamp(mtime, TZ).date().isoformat()


def add_source(home, folder, exp: str | None = None, managed: bool = False) -> int:
    """managed=True: labtrace 자료함(홈/library) 안의 폴더 — 끌어다 놓기로 복사해 온 파일."""
    init(home)
    p = Path(folder).expanduser().resolve()
    if not p.is_dir():
        raise ValueError(f"폴더가 아님: {p}")
    lib = (home.path / "library").resolve()
    inside_lib = p == lib or lib in p.parents
    if (home.path.resolve() == p or home.path.resolve() in p.parents) and not (managed and inside_lib):
        raise ValueError("labtrace 홈 폴더 안은 색인하지 않습니다.")
    r = home.one("SELECT id FROM sources WHERE path=?", (str(p),))
    if r:
        if exp:
            home.x("UPDATE sources SET experiment_id=? WHERE id=?", (exp, r["id"]))
        return r["id"]
    cur = home.x("INSERT INTO sources(path,experiment_id,added_at) VALUES(?,?,?)", (str(p), exp, now_iso()))
    return cur.lastrowid


def _index_one(home, src, root: Path, p: Path, rep: dict) -> str | None:
    """파일 하나를 색인(바뀐 경우만). 반환: 색인 대상이면 상대 경로, 건너뛰면 None."""
    if not p.is_file():
        return None
    rel = p.relative_to(root).as_posix()
    if p.name.startswith(("~$", ".")) or any(part.startswith(".") for part in p.relative_to(root).parts):
        rep["skipped"] += 1
        return None
    ext = p.suffix.lower()
    if ext not in SUPPORTED and ext not in KNOWN_UNSUPPORTED:
        rep["skipped"] += 1
        return None
    st = p.stat()
    old = home.one("SELECT * FROM ext_files WHERE source_id=? AND relpath=?", (src["id"], rel))
    if old and old["size"] == st.st_size and old["mtime"] == st.st_mtime and old["status"] != "삭제됨":
        rep["unchanged"] += 1
        return rel
    digest = sha256_file(p)
    if old and old["sha256"] == digest and old["status"] != "삭제됨":
        home.x("UPDATE ext_files SET mtime=?, size=? WHERE id=?", (st.st_mtime, st.st_size, old["id"]))
        rep["unchanged"] += 1
        return rel
    kind = SUPPORTED.get(ext, "미지원")
    chunks, status, msg = [], "색인됨", ""
    if ext in KNOWN_UNSUPPORTED:
        status, msg = "미지원 형식", KNOWN_UNSUPPORTED[ext]
        rep["unsupported"].append(rel)
    else:
        try:
            chunks = {"엑셀": read_xlsx, "PPT": read_pptx, "PDF": read_pdf}[kind](p)
            if kind == "PDF" and not any(not c["text"].startswith("(") for c in chunks):
                chunks, status, msg = [], NO_TEXT, NO_TEXT_MSG
                rep["failed"].append(f"{rel}: {msg}")
        except Exception as e:  # 손상·암호화 파일 등
            status, msg = "읽기 실패", f"{type(e).__name__}: {e}"[:300]
            rep["failed"].append(f"{rel}: {msg}")
    dh = date_hint(rel, st.st_mtime)
    if old:
        fid = old["id"]
        home.x("UPDATE ext_files SET kind=?, size=?, mtime=?, sha256=?, status=?, message=?, scanned_at=?, date_hint=?, n_chunks=? WHERE id=?",
               (kind, st.st_size, st.st_mtime, digest, status, msg, now_iso(), dh, len(chunks), fid))
        home.x("DELETE FROM ext_chunks WHERE file_id=?", (fid,))
        if status == "색인됨":
            rep["updated"].append(rel)
    else:
        cur = home.x("INSERT INTO ext_files(source_id,relpath,kind,size,mtime,sha256,status,message,scanned_at,date_hint,n_chunks)"
                     " VALUES(?,?,?,?,?,?,?,?,?,?,?)",
                     (src["id"], rel, kind, st.st_size, st.st_mtime, digest, status, msg, now_iso(), dh, len(chunks)))
        fid = cur.lastrowid
        if status == "색인됨":
            rep["new"].append(rel)
    with home._lock:
        home.conn.executemany("INSERT INTO ext_chunks VALUES(?,?,?,?,?)",
                              [(fid, i, c["loc"], c["text"], _search_text(rel, c, kind)) for i, c in enumerate(chunks)])
        home.conn.commit()
    return rel


def index_file(home, source_id: int, path: Path) -> dict:
    """끌어다 놓은 파일 하나만 색인한다(폴더 전체를 다시 훑지 않음 → 파일 수가 늘어도 추가 시간이 일정)."""
    init(home)
    src = home.one("SELECT * FROM sources WHERE id=?", (source_id,))
    rep = {"new": [], "updated": [], "unchanged": 0, "removed": [], "failed": [], "unsupported": [], "skipped": 0}
    root = Path(src["path"])
    _index_one(home, src, root, Path(path), rep)
    home.x("UPDATE sources SET last_scan_at=? WHERE id=?", (now_iso(), source_id))
    return rep


def scan(home, source_id: int | None = None) -> dict:
    init(home)
    t0 = time.perf_counter()
    rep = {"new": [], "updated": [], "unchanged": 0, "removed": [], "failed": [], "unsupported": [], "skipped": 0}
    srcs = home.q("SELECT * FROM sources" + (" WHERE id=?" if source_id else ""), (source_id,) if source_id else ())
    for src in srcs:
        root = Path(src["path"])
        seen = set()
        if not root.is_dir():
            rep["failed"].append(f"{root}: 폴더를 찾을 수 없음")
            continue
        for p in sorted(root.rglob("*")):
            if not p.is_file():
                continue
            rel = _index_one(home, src, root, p, rep)
            if rel:
                seen.add(rel)
        for r in home.q("SELECT id, relpath FROM ext_files WHERE source_id=? AND status!='삭제됨'", (src["id"],)):
            if r["relpath"] not in seen:
                home.x("UPDATE ext_files SET status='삭제됨', message='원본 폴더에서 사라짐(색인 기록은 보존)', scanned_at=? WHERE id=?",
                       (now_iso(), r["id"]))
                rep["removed"].append(r["relpath"])
        home.x("UPDATE sources SET last_scan_at=? WHERE id=?", (now_iso(), src["id"]))
    rep["elapsed_ms"] = round((time.perf_counter() - t0) * 1000, 1)
    return rep


def list_sources(home) -> list[dict]:
    init(home)
    out = []
    for s in home.q("SELECT * FROM sources ORDER BY id"):
        files = [dict(r) for r in home.q("SELECT * FROM ext_files WHERE source_id=? ORDER BY relpath", (s["id"],))]
        out.append({**dict(s), "files": files})
    return out


def freshness(path: Path, size, mtime) -> str:
    if not path.exists():
        return "⚠파일 없음"
    st = path.stat()
    if st.st_size != size or st.st_mtime != mtime:
        return "⚠색인 후 변경됨(재색인 필요)"
    return ""


def search_chunks(home, terms: list[str], exp: str | None = None, kinds=None, since=None, until=None,
                  exact_tokens: bool = False) -> list[dict]:
    """폴더 자료 검색. terms 모두 포함(AND). exact_tokens=True면 각 검색어가 독립 토큰으로 있어야 함(m2≠m20)."""
    init(home)
    if not terms:
        return []
    sql = ("SELECT c.loc, c.text, c.ord, f.id AS file_id, f.relpath, f.kind, f.size, f.mtime, f.date_hint, s.path AS root, s.experiment_id "
           "FROM ext_chunks c JOIN ext_files f ON f.id=c.file_id JOIN sources s ON s.id=f.source_id WHERE f.status='색인됨'")
    args = []
    for t in terms:
        sql += " AND instr(c.text_lower, ?) > 0"
        args.append(t.lower())
    if exp:
        sql += " AND s.experiment_id=?"; args.append(exp)
    if since:
        sql += " AND f.date_hint>=?"; args.append(since)
    if until:
        sql += " AND f.date_hint<=?"; args.append(until)
    out = []
    for r in home.q(sql + " ORDER BY f.date_hint DESC, f.relpath, c.ord", args):
        if kinds and r["kind"] not in kinds:
            continue
        hay = (Path(r["relpath"]).name + " " + r["loc"] + " " + r["text"]).lower()
        if exact_tokens and not all(re.search(rf"(?<![\w]){re.escape(t.lower())}(?![\w])", hay) for t in terms):
            continue
        full = Path(r["root"]) / r["relpath"]
        out.append({"kind": r["kind"], "exp": r["experiment_id"] or "폴더", "where": f"{r['relpath']} · {r['loc']}",
                    "date": r["date_hint"], "text": r["text"], "path": str(full), "file_id": r["file_id"], "file": r["relpath"], "loc": r["loc"],
                    "role": ("폴더 자료 " + freshness(full, r["size"], r["mtime"])).strip()})
    return out
