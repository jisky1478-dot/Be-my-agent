"""검색 결과 오른쪽 화면: 파일을 '그 파일처럼' 보여 준다(읽기 전용, 저장 없음).

- 엑셀: 시트 격자(열 문자·행 번호), 찾은 행 강조, 검색어 표시. 시트 탭.
- PPT: 슬라이드 비율 그대로 글상자·표·그림·도형을 배치한 HTML. 차트는 막대로 단순화했다고 표시.
  이미지 속 글자·애니메이션·특수 효과·테마 글꼴은 재현하지 않는다(원본 열기 버튼 제공).
- PDF: 브라우저에 내장된 PDF 보기로 해당 쪽을 열고, 그 쪽의 글자를 검색어 표시와 함께 보여 준다.
- 내부 기록: 보고서(해당 문장으로 이동), 슬라이드(만든 덱), 측정표(해당 행 강조), 진행표(해당 작업 강조), 설계 카드.
"""
from __future__ import annotations

import base64
import re
from html import escape
from pathlib import Path

from . import experiments, folder_index, library, schedule, versions
from .design import FIELDS

MAX_GRID_ROWS = 400
MAX_SLIDES = 120


def _mark(text: str, terms: list[str]) -> str:
    s = escape(text)
    for t in sorted({t for t in terms if t}, key=len, reverse=True):
        s = re.sub(re.escape(escape(t)), lambda m: f"<mark>{m.group(0)}</mark>", s, flags=re.I)
    return s


def _notice(msg: str) -> str:
    return f"<div class='pv-note'>{escape(msg)}</div>"


# ------------------------------------------------------------------ 엑셀

def _col_index(col: str) -> int:
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch) - 64)
    return n


def _col_name(i: int) -> str:
    s = ""
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def render_xlsx(path: Path, loc: str = "", terms=(), sheet: str | None = None) -> str:
    m = re.match(r"시트 '(.+?)'(?: · (\d+)행)?", loc or "")
    want_sheet = sheet or (m.group(1) if m else None)
    want_row = int(m.group(2)) if m and m.group(2) else None
    # 큰 시트도 빨리 열리도록: 시트 이름은 목차에서만 읽고, 고른 시트 하나를 필요한 행 근처까지만 읽고 멈춘다.
    sheets = folder_index.xlsx_sheet_names(path)
    if not sheets:
        return _notice("빈 통합 문서입니다.")
    if want_sheet not in sheets:
        want_sheet = sheets[0]
    num = lambda r: int(r) if str(r).isdigit() else 0
    start = max(0, want_row - MAX_GRID_ROWS // 3) if want_row else 0
    head_row, shown, more_below = None, [], False
    if start > 1:   # 열 이름 줄(첫 줄)은 항상 맨 위에 보여 준다
        for _, rnum, cells in folder_index.iter_xlsx(path, only_sheet=want_sheet):
            head_row = (num(rnum), cells) if num(rnum) < start else None
            break
    for _, rnum, cells in folder_index.iter_xlsx(path, only_sheet=want_sheet, skip_before=start):
        if len(shown) >= MAX_GRID_ROWS:
            more_below = True
            break
        shown.append((num(rnum), cells))
    if not shown and head_row is None:
        return _notice(f"시트 '{want_sheet}'에 내용이 없습니다.")
    lo = (shown[0][0] - 1) if (shown and start > 1) else 0
    if head_row:
        shown = [head_row] + shown
    maxcol = max((_col_index(c) for _, cells in shown for c, _ in cells if c), default=1)
    maxcol = min(maxcol, 60)
    tabs = "".join(
        f"<button class='sheet-tab{' on' if n == want_sheet else ''}' data-sheet='{escape(n)}'>{escape(n)}</button>"
        for n in sheets)
    head = "<tr><th class='corner'></th>" + "".join(f"<th>{_col_name(i)}</th>" for i in range(1, maxcol + 1)) + "</tr>"
    body = []
    for r, cells in shown:
        vals = {_col_index(c): v for c, v in cells if c}
        hit = r == want_row
        tds = []
        for i in range(1, maxcol + 1):
            v = vals.get(i, "")
            num = bool(re.fullmatch(r"-?[\d.,]+(e-?\d+)?", v))
            tds.append(f"<td class='{'num' if num else ''}'>{_mark(v, terms)}</td>")
        body.append(f"<tr class='{'hit' if hit else ''}' {'id=pv-target' if hit else ''}><th>{r}</th>{''.join(tds)}</tr>")
    more = []
    if lo > 1:
        more.append(f"{(head_row[0] + 1) if head_row else 1}~{lo}행 생략(열 이름 줄은 위에 고정)")
    if more_below:
        more.append("아래쪽 행 더 있음")
    note = _notice(" · ".join(more) + " — 전체는 [원본 열기]로 확인하세요.") if more else ""
    return (f"<div class='xl'>{note}<div class='xl-grid'><table>{head}{''.join(body)}</table></div>"
            f"<div class='xl-tabs'>{tabs}</div></div>")


# ------------------------------------------------------------------ PPT

EMU_PER_PT = 12700


def _rgb(obj) -> str | None:
    try:
        if obj.type is not None and obj.rgb is not None:
            return "#" + str(obj.rgb)
    except Exception:
        return None
    return None


def _fill(sh) -> str | None:
    try:
        from pptx.enum.dml import MSO_FILL
        if sh.fill.type == MSO_FILL.SOLID:
            return _rgb(sh.fill.fore_color)
    except Exception:
        return None
    return None


def _group_xform(grp):
    """그룹 안 좌표 → 바깥 좌표 변환 (오프셋·배율)."""
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    x = grp._element.find(".//a:xfrm", ns)
    try:
        off, ext = x.find("a:off", ns), x.find("a:ext", ns)
        choff, chext = x.find("a:chOff", ns), x.find("a:chExt", ns)
        ox, oy, ex, ey = (int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy")))
        cx, cy, cex, cey = (int(choff.get("x")), int(choff.get("y")), int(chext.get("cx")) or 1, int(chext.get("cy")) or 1)
        return lambda X, Y, W, H: (ox + (X - cx) * ex / cex, oy + (Y - cy) * ey / cey, W * ex / cex, H * ey / cey)
    except Exception:
        return lambda X, Y, W, H: (X, Y, W, H)


def _text_html(tf, sw_pt, terms, default_pt, bullets=False):
    from pptx.enum.text import PP_ALIGN
    out = []
    for p in tf.paragraphs:
        runs = []
        for r in p.runs:
            f = r.font
            st = []
            size = f.size.pt if f.size else None
            if size:
                st.append(f"font-size:{size / sw_pt * 100:.3f}cqw")
            if f.bold:
                st.append("font-weight:700")
            if f.italic:
                st.append("font-style:italic")
            c = _rgb(f.color) if f.color is not None else None
            if c:
                st.append(f"color:{c}")
            runs.append(f"<span style='{';'.join(st)}'>{_mark(r.text, terms)}</span>")
        txt = "".join(runs) or "&nbsp;"
        align = {PP_ALIGN.CENTER: "center", PP_ALIGN.RIGHT: "right", PP_ALIGN.JUSTIFY: "justify"}.get(p.alignment, "left")
        lvl = p.level or 0
        bullet = "• " if bullets and "".join(r.text for r in p.runs).strip() else ""
        out.append(f"<p style='text-align:{align};margin-left:{lvl * 1.6}em'>{bullet}{txt}</p>")
    return f"<div class='tx' style='font-size:{default_pt / sw_pt * 100:.3f}cqw'>{''.join(out)}</div>"


def _chart_svg(ch) -> str:
    try:
        plot = ch.plots[0]
        cats = [str(c) for c in plot.categories]
        series = [(s.name, [float(v) if v is not None else 0.0 for v in s.values]) for s in plot.series]
    except Exception:
        return "<div class='pv-chart-x'>차트(내용을 읽지 못함)</div>"
    title = ch.chart_title.text_frame.text if ch.has_title and ch.chart_title.has_text_frame else ""
    vmax = max((v for _, vs in series for v in vs), default=1) or 1
    W, H, pad = 400, 240, 30
    n = max(len(cats), 1)
    k = max(len(series), 1)
    bw = (W - 2 * pad) / n / (k + 1)
    pal = ["#2f6f8f", "#c2733b", "#5b8a3c", "#8a5b9c", "#9c3b4a"]
    bars, labels = [], []
    for j, (_, vs) in enumerate(series):
        for i, v in enumerate(vs[:n]):
            h = (H - 2 * pad) * v / vmax
            x = pad + i * (W - 2 * pad) / n + (j + 0.5) * bw
            bars.append(f"<rect x='{x:.1f}' y='{H - pad - h:.1f}' width='{bw * .9:.1f}' height='{h:.1f}' fill='{pal[j % 5]}'/>")
    for i, c in enumerate(cats):
        x = pad + (i + .5) * (W - 2 * pad) / n
        labels.append(f"<text x='{x:.1f}' y='{H - pad + 14}' font-size='11' text-anchor='middle'>{escape(c)}</text>")
    legend = " ".join(f"<tspan fill='{pal[j % 5]}'>■</tspan> {escape(str(nm))}" for j, (nm, _) in enumerate(series))
    return (f"<svg viewBox='0 0 {W} {H}' preserveAspectRatio='none' class='pv-chart'><title>차트(막대로 단순화한 미리 보기)</title>"
            f"<text x='{W / 2}' y='16' font-size='13' text-anchor='middle' font-weight='700'>{escape(title)}</text>"
            f"<line x1='{pad}' y1='{H - pad}' x2='{W - pad}' y2='{H - pad}' stroke='#999'/>{''.join(bars)}{''.join(labels)}"
            f"<text x='{pad}' y='{H - 4}' font-size='10'>{legend}</text></svg>")


IMG_BUDGET = 12 * 1024 * 1024      # 단순 재현에 그림을 직접 넣는 총량 상한(큰 발표 파일에서 화면이 멈추지 않게)
IMG_MAX_ONE = 3 * 1024 * 1024
# PowerPoint 기본 표 스타일(보통 스타일 2 - 강조 1)을 흉내 낸 색. 실제 테마 색은 '원본 모양' 탭에서 정확히 보인다.
TBL_HEAD, TBL_BAND1, TBL_BAND2 = "#4472C4", "#CFD5EA", "#E9EBF5"


def _cell_html(cell, tag, terms, sw_pt, extra_style=""):
    from pptx.enum.text import PP_ALIGN
    st = [extra_style] if extra_style else []
    bg = _fill(cell)
    if bg:
        st.append(f"background:{bg}")
    paras = []
    for p in cell.text_frame.paragraphs:
        runs = []
        for r in p.runs:
            f, rs = r.font, []
            if f.size:
                rs.append(f"font-size:{f.size.pt / sw_pt * 100:.3f}cqw")
            if f.bold:
                rs.append("font-weight:700")
            c = _rgb(f.color) if f.color is not None else None
            if c:
                rs.append(f"color:{c}")
            runs.append(f"<span style='{';'.join(rs)}'>{_mark(r.text, terms)}</span>")
        align = {PP_ALIGN.CENTER: "center", PP_ALIGN.RIGHT: "right"}.get(p.alignment)
        paras.append(f"<div{f' style=text-align:{align}' if align else ''}>{''.join(runs) or '&nbsp;'}</div>")
    span = ""
    if cell.is_merge_origin:
        span = (f" colspan={cell.span_width}" if cell.span_width > 1 else "") + (f" rowspan={cell.span_height}" if cell.span_height > 1 else "")
    return f"<{tag}{span} style='{';'.join(st)}'>{''.join(paras)}</{tag}>"


def _table_html(sh, terms, sw_pt, pos):
    tbl = sh.table
    widths = [c.width or 0 for c in tbl.columns]
    tot = sum(widths) or 1
    cols = "".join(f"<col style='width:{w / tot * 100:.2f}%'>" for w in widths)
    first = getattr(tbl, "first_row", True)
    band = getattr(tbl, "horz_banding", True)
    trs = []
    for ri, row in enumerate(tbl.rows):
        head = first and ri == 0
        base = (f"background:{TBL_HEAD};color:#fff;font-weight:700" if head else
                f"background:{TBL_BAND1 if (ri - (1 if first else 0)) % 2 == 0 else TBL_BAND2}" if band else "")
        cells = [_cell_html(c, "th" if head else "td", terms, sw_pt, base) for c in row.cells if not c.is_spanned]
        h = row.height or 0
        trs.append(f"<tr style='height:{h / (sh.height or 1) * 100:.2f}%'>{''.join(cells)}</tr>")
    return (f"<div class='sh tbl' style='{pos};font-size:{12 / sw_pt * 100:.3f}cqw'>"
            f"<table><colgroup>{cols}</colgroup>{''.join(trs)}</table></div>")


def _slide_html(slide, sw, shh, terms, no, target, budget=None, embed_images=True):
    from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
    sw_pt = sw / EMU_PER_PT
    items = []
    budget = budget if budget is not None else [IMG_BUDGET]

    def place(X, Y, W, H):
        return (f"left:{X / sw * 100:.3f}%;top:{Y / shh * 100:.3f}%;width:{W / sw * 100:.3f}%;height:{H / shh * 100:.3f}%")

    def walk(shapes, xf):
        for sh in shapes:
            if sh.left is None or sh.width is None:
                continue
            X, Y, W, H = xf(sh.left, sh.top, sh.width, sh.height)
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                inner = _group_xform(sh)
                walk(sh.shapes, lambda a, b, c, d, inner=inner: xf(*inner(a, b, c, d)))
                continue
            pos = place(X, Y, W, H)
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    img = sh.image
                    size = len(img.blob)
                    ok_type = img.content_type in ("image/png", "image/jpeg", "image/gif", "image/bmp", "image/svg+xml")
                    if embed_images and ok_type and size <= IMG_MAX_ONE and size <= budget[0]:
                        budget[0] -= size
                        b64 = base64.b64encode(img.blob).decode()
                        items.append(f"<img class='sh pic' style='{pos}' src='data:{img.content_type};base64,{b64}' alt=''>")
                    else:
                        why = "글자 보기에서는 생략" if not embed_images else ("미리 보기 불가" if not ok_type else "용량이 커서 생략")
                        items.append(f"<div class='sh pic pv-img-x' style='{pos}'>그림 — {why}</div>")
                except Exception:
                    items.append(f"<div class='sh pic pv-img-x' style='{pos}'>그림</div>")
                continue
            if getattr(sh, "has_chart", False) and sh.has_chart:
                items.append(f"<div class='sh' style='{pos}'>{_chart_svg(sh.chart)}</div>")
                continue
            if getattr(sh, "has_table", False) and sh.has_table:
                items.append(_table_html(sh, terms, sw_pt, pos))
                continue
            bg = _fill(sh)
            style = pos + (f";background:{bg}" if bg else "")
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame and sh.text_frame.text.strip():
                default, bullets = 18, False
                if sh.is_placeholder:
                    try:
                        pt = sh.placeholder_format.type
                        if pt in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
                            default = 36 if pt == PP_PLACEHOLDER.CENTER_TITLE else 30
                        elif pt in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT):
                            bullets = True
                    except Exception:
                        pass
                items.append(f"<div class='sh' style='{style}'>{_text_html(sh.text_frame, sw_pt, terms, default, bullets)}</div>")
            elif bg:
                items.append(f"<div class='sh' style='{style}'></div>")

    walk(slide.shapes, lambda a, b, c, d: (a, b, c, d))
    bg = None
    try:
        from pptx.enum.dml import MSO_FILL
        if slide.background.fill.type == MSO_FILL.SOLID:
            bg = _rgb(slide.background.fill.fore_color)
    except Exception:
        pass
    ratio = f"{sw}/{shh}"
    return (f"<figure class='slide-wrap{' target' if no == target else ''}' {'id=pv-target' if no == target else ''}>"
            f"<figcaption>슬라이드 {no}{_hidden_tag(slide)}</figcaption>"
            f"<div class='slide' style='aspect-ratio:{ratio}{';background:' + bg if bg else ''}'>{''.join(items)}</div>"
            f"{_notes_html(slide, terms)}</figure>")


def _is_hidden(slide) -> bool:
    return slide._element.get("show") in ("0", "false")


def _hidden_tag(slide) -> str:
    return " · 숨긴 슬라이드" if _is_hidden(slide) else ""


def _notes_html(slide, terms) -> str:
    try:
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
            nt = slide.notes_slide.notes_text_frame.text.strip()
            if nt:
                return f"<div class='notes'><b>발표자 노트</b> {_mark(nt, terms)}</div>"
    except Exception:
        pass
    return ""


def _slide_text(slide) -> str:
    out = []
    for sh in slide.shapes:
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
            out.append(sh.text_frame.text)
        if getattr(sh, "has_table", False) and sh.has_table:
            out += [c.text for r in sh.table.rows for c in r.cells]
    return " ".join(out).lower()


def _simple_deck(prs, sw, shh, terms, target, embed_images=True) -> str:
    out, budget = [], [IMG_BUDGET]
    for i, s in enumerate(prs.slides, 1):
        if i > MAX_SLIDES:
            out.append(_notice(f"슬라이드 {MAX_SLIDES}장 이후는 생략 — [원본 열기]로 확인하세요."))
            break
        try:
            out.append(_slide_html(s, sw, shh, terms, i, target, budget, embed_images))
        except Exception as e:
            out.append(_notice(f"슬라이드 {i}: 미리 보기 실패({type(e).__name__})"))
    return "".join(out)


def render_pptx(path: Path, loc: str = "", terms=(), slide_no: int | None = None, home=None, sha: str | None = None,
                wait: float = 20.0) -> str:
    """home이 주어지고 변환 엔진(PowerPoint/LibreOffice)이 있으면 '원본 모양'(실제 렌더링 이미지)을 기본으로 보여 주고,
    '글자·검색어 강조' 탭에 단순 재현을 둔다. 엔진이 없으면 단순 재현만 보여 주고 그 사실을 알린다."""
    from pptx import Presentation
    from . import render
    prs = Presentation(str(path))
    m = re.match(r"슬라이드 (\d+)", loc or "")
    target = slide_no or (int(m.group(1)) if m else 1)
    sw, shh = prs.slide_width or 12192000, prs.slide_height or 6858000
    simple_caveat = _notice("단순 재현: 글자·표·그림 위치만 옮긴 화면입니다. 표 색·글꼴·차트 모양은 원본과 다를 수 있습니다.")
    if home is None:
        return f"<div class='deck'>{simple_caveat}{_simple_deck(prs, sw, shh, terms, target)}</div>"
    sha, pdf, st = render.ensure_pdf(home, Path(path), sha, wait=wait)
    if not pdf:
        why = {"unavailable": "이 PC에 변환 엔진(LibreOffice 또는 PowerPoint)이 없어 원본 모양으로 그릴 수 없습니다. "
                              "지금 화면은 단순 재현(글자·표·그림 위치만 옮긴 것)입니다. LibreOffice(무료)를 설치하면 원본과 같은 모양으로 보입니다.",
               "pending": "원본 모양으로 변환하는 중입니다 — 끝나면 자동으로 다시 열립니다. 그동안 단순 재현을 보여 드립니다.",
               "failed": f"원본 모양 변환에 실패했습니다({render.failure(sha)}). 단순 재현을 보여 드립니다."}[st]
        cls = " pv-pending" if st == "pending" else ""
        return (f"<div class='deck{cls}' data-pending='{1 if st == 'pending' else 0}'>{_notice(why)}"
                f"{_simple_deck(prs, sw, shh, terms, target)}</div>")
    n_pages = render.page_count(pdf)
    slides = list(prs.slides)
    visible = [i for i, s in enumerate(slides, 1) if not _is_hidden(s)]
    page_of = {sno: k for k, sno in enumerate(visible, 1)}
    eng = render.engine_used(home, sha)
    tip = ("PowerPoint로 변환한 화면입니다." if eng == "PowerPoint" else
           "LibreOffice로 그린 화면입니다. 원본 글꼴이 이 PC에 없으면 비슷한 글꼴로 그려 줄바꿈이 조금 다를 수 있습니다.")
    notes = [tip]
    if n_pages != len(visible):
        notes.append(f"⚠ 슬라이드 {len(visible)}장과 변환 쪽 {n_pages}쪽이 달라 번호가 어긋날 수 있습니다.")
    if terms:
        hits = [i for i, s in enumerate(slides, 1) if all(t.lower() in _slide_text(s) for t in terms)]
        if hits:
            notes.append("검색어가 있는 슬라이드: " + ", ".join(map(str, hits[:20])) + " — 글자 위치는 [글자·검색어 강조] 탭에서 표시됩니다.")
    use_img = bool(render.find_pdftoppm())
    figs = []
    if use_img:
        for i, s in enumerate(slides, 1):
            if i > MAX_SLIDES:
                figs.append(_notice(f"슬라이드 {MAX_SLIDES}장 이후는 생략 — [원본 열기]로 확인하세요."))
                break
            tgt = i == target
            head = (f"<figure class='slide-wrap{' target' if tgt else ''}' {'id=pv-target' if tgt else ''}>"
                    f"<figcaption>슬라이드 {i}{_hidden_tag(s)}</figcaption>")
            pg = page_of.get(i)
            if pg and pg <= n_pages:
                body = (f"<div class='slide rendered' style='aspect-ratio:{sw}/{shh}'>"
                        f"<img loading='{'eager' if abs(i - target) <= 1 else 'lazy'}' src='/api/slide?sha={sha}&n={pg}' "
                        f"alt='슬라이드 {i}'></div>")
            else:
                body = _notice("숨긴 슬라이드는 원본 렌더링에 포함되지 않습니다 — [글자·검색어 강조] 탭에서 내용을 볼 수 있습니다.")
            figs.append(head + body + _notes_html(s, terms) + "</figure>")
        original = "".join(figs)
    else:
        pg = page_of.get(target, 1)
        original = (f"<iframe class='pv-frame pdf' src='/api/slidepdf?sha={sha}#page={pg}&navpanes=0&view=FitH' "
                    f"title='슬라이드 {target}'></iframe>")
    simple = _simple_deck(prs, sw, shh, terms, target, embed_images=False)
    return (f"<div class='deck-switch'><div class='deck-tabs'>"
            f"<button class='deck-tab on' data-i='0'>원본 모양</button><button class='deck-tab' data-i='1'>글자·검색어 강조</button></div>"
            f"<div class='deck-pane' data-i='0'><div class='deck'>{_notice(' '.join(notes))}{original}</div></div>"
            f"<div class='deck-pane' data-i='1' hidden><div class='deck'>{simple_caveat}{simple}</div></div></div>")


# ------------------------------------------------------------------ PDF

def render_pdf(path: Path, file_id: int, loc: str = "", terms=()) -> str:
    """브라우저 내장 PDF 보기로 해당 쪽을 연다 + 그 쪽의 글자(검색어 표시)."""
    m = re.match(r"(\d+)쪽", loc or "")
    page = int(m.group(1)) if m else 1
    lines = []
    try:
        from pypdf import PdfReader
        r = PdfReader(str(path))
        if r.is_encrypted:
            r.decrypt("")
        n = len(r.pages)
        page = min(max(page, 1), n)
        lines = folder_index._clean_pdf_text(r.pages[page - 1].extract_text() or "")
    except Exception as e:
        n = None
        lines = [f"(글자를 읽지 못함: {type(e).__name__})"]
    text = "".join(f"<p>{_mark(ln, terms)}</p>" for ln in lines) or "<p>(이 쪽에는 글자가 없습니다)</p>"
    frame = (f"<iframe class='pv-frame pdf' src='/api/file?id={file_id}#page={page}&navpanes=0&view=FitH' "
             f"title='PDF {page}쪽'></iframe>")
    total = f" / 전체 {n}쪽" if n else ""
    heads = (f"<button class='pv-tab on' data-i='0'>PDF 화면 ({page}쪽{total})</button>"
             f"<button class='pv-tab' data-i='1'>찾은 쪽 글자</button>")
    return (f"<div class='pv-tabs'>{heads}</div><div class='pv-pane' data-i='0'>{frame}</div>"
            f"<div class='pv-pane' data-i='1' hidden><div class='doc pdf-text'>{text}</div></div>")


# ------------------------------------------------------------------ 내부 기록

def _exp_title(home, exp):
    try:
        return experiments.get(home, exp)["title"]
    except Exception:
        return exp


def render_rows(home, vid, row=None, terms=()):
    ctx = versions.context(home, vid)
    st = {"included": "포함", "held_out": "보류", "excluded": "제외"}
    trs = []
    for r in ctx["rows"]:
        hit = row and r["row_ref"] == row
        ch = "; ".join(f"{c['field']} {c['from']}→{c['to']} ({c['reason']})" for c in r["changes"])
        trs.append(f"<tr class='{'hit' if hit else ''}' {'id=pv-target' if hit else ''}><th>{r['line']}</th>"
                   f"<td>{_mark(r['row_ref'], terms)}</td><td>{escape(r['formulation'] or '')}</td><td>{escape(r['batch_id'] or '—')}</td>"
                   f"<td class='num'>{escape(str(r['value']) if r['value'] is not None else '(빈칸)')}</td><td>{escape(r['unit'] or '—')}</td>"
                   f"<td>{st[r['status']]}</td><td>{_mark(ch, terms)}</td></tr>")
    return (f"<div class='xl'><div class='xl-grid'><table><tr><th class='corner'>줄</th><th>측정 ID</th><th>배합</th><th>배치</th>"
            f"<th>값</th><th>단위</th><th>상태</th><th>정정</th></tr>{''.join(trs)}</table></div></div>")


def render_exp(home, exp, task=None, terms=()):
    d = versions.get_design(home, exp)
    rows = "".join(f"<tr><th>{escape(label)}</th><td>{_mark(str(d.get(k, '')), terms)}</td></tr>" for k, label in FIELDS)
    trs = []
    for t in schedule.list_tasks(home, exp):
        hit = task and t["id"] == task
        trs.append(f"<tr class='{'hit' if hit else ''}' {'id=pv-target' if hit else ''}><td>{t['id']}</td><td>{_mark(t['name'], terms)}</td>"
                   f"<td>{escape(t['assignee'] or '')}</td><td>{t['planned_start']}~{t['planned_end']}</td>"
                   f"<td>{t['actual_start'] or '—'}~{t['actual_end'] or '—'}</td><td>{escape(schedule.display_status(t))}</td>"
                   f"<td>{_mark(t['deviation'] or '', terms)}</td></tr>")
    return (f"<div class='doc'><h3>진행표</h3><table class='plain'><tr><th>ID</th><th>작업</th><th>담당</th><th>예정</th><th>실제</th>"
            f"<th>상태</th><th>일탈·메모</th></tr>{''.join(trs)}</table><h3>설계 카드</h3><table class='plain'>{rows}</table></div>")


def render_raw(home, raw_id, terms=()):
    r = home.one("SELECT * FROM raw_files WHERE id=?", (raw_id,))
    if not r:
        return _notice("원본 기록을 찾을 수 없습니다.")
    p = home.path / r["stored_path"] if not Path(r["stored_path"]).is_absolute() else Path(r["stored_path"])
    import csv
    try:
        lines = list(csv.reader(p.read_text("utf-8-sig").splitlines()))
    except OSError as e:
        return _notice(f"원본을 읽을 수 없습니다: {e}")
    head = "<tr><th class='corner'></th>" + "".join(f"<th>{escape(h)}</th>" for h in (lines[0] if lines else [])) + "</tr>"
    body = "".join(f"<tr><th>{i}</th>" + "".join(f"<td>{_mark(c, terms)}</td>" for c in row) + "</tr>"
                   for i, row in enumerate(lines[1:MAX_GRID_ROWS], 2))
    return f"<div class='xl'><div class='xl-grid'><table>{head}{body}</table></div></div>"


def output_path(home, vid, name):
    v = versions.get_version(home, vid)
    folder = "published" if v["status"] == "approved" else "drafts"
    p = home.path / folder / vid / name
    return (p, f"/files/{folder}/{vid}/{name}") if p.exists() else (None, None)


def render(home, q: dict) -> dict:
    """q: t=file|report|rows|exp|raw 와 식별자. 반환 {html, title, sub, actions}"""
    terms = [t for t in (q.get("q") or "").split() if t]
    t = q.get("t")
    if t == "file":
        rec = library.file_record(home, int(q["id"]))
        if not rec:
            return {"title": "없음", "html": _notice("파일 기록을 찾을 수 없습니다.")}
        p = Path(rec["full"])
        meta = {"title": Path(rec["relpath"]).name, "sub": f"{rec['date_hint']} · {rec['relpath']}",
                "actions": ["open", "reveal"], "file_id": rec["id"]}
        if not p.exists():
            return {**meta, "html": _notice("⚠ 파일이 원래 위치에 없습니다(옮겨지거나 삭제됨). 색인된 글자만 검색됩니다.")}
        warn = folder_index.freshness(p, rec["size"], rec["mtime"])
        try:
            if rec["kind"] == "엑셀":
                body = render_xlsx(p, q.get("loc", ""), terms, q.get("sheet"))
            elif rec["kind"] == "PDF":
                body = render_pdf(p, rec["id"], q.get("loc", ""), terms)
            else:
                body = render_pptx(p, q.get("loc", ""), terms, home=home, sha=rec.get("sha256"))
        except Exception as e:
            body = _notice(f"미리 보기를 만들 수 없습니다({type(e).__name__}: {e}). [원본 열기]로 확인하세요.")
        return {**meta, "html": (_notice(warn) if warn else "") + body, "pending": "pv-pending" in body}
    if t == "report":
        vid = q["v"]
        v = versions.get_version(home, vid)
        rp, rurl = output_path(home, vid, "report.html")
        dp, _ = output_path(home, vid, "deck.pptx")
        st = "최신 승인본" if v["status"] == "approved" else "초안(검토 전)"
        meta = {"title": f"{_exp_title(home, v['experiment_id'])} — 보고서 {vid}", "sub": st}
        tabs = []
        if rurl:
            tabs.append(("보고서", f"<iframe class='pv-frame' src='{rurl}#{escape(q.get('el', ''))}' "
                                   f"data-el='{escape(q.get('el', ''))}'></iframe>"))
        if dp:
            tabs.append((f"슬라이드{' ' + q['slide'] if q.get('slide') else ''}",
                         render_pptx(dp, "", terms, int(q["slide"]) if q.get("slide") else None, home=home)))
        if not tabs:
            return {**meta, "html": _notice("이 버전의 보고서·슬라이드 파일이 아직 만들어지지 않았습니다(render로 생성).")}
        first = 1 if (q.get("slide") and len(tabs) > 1 and q.get("prefer") == "slide") else 0
        heads = "".join(f"<button class='pv-tab{' on' if i == first else ''}' data-i='{i}'>{escape(n)}</button>" for i, (n, _) in enumerate(tabs))
        panes = "".join(f"<div class='pv-pane' data-i='{i}' {'hidden' if i != first else ''}>{h}</div>" for i, (_, h) in enumerate(tabs))
        return {**meta, "html": f"<div class='pv-tabs'>{heads}</div>{panes}", "pending": "pv-pending" in panes}
    if t == "rows":
        v = versions.get_version(home, q["v"])
        return {"title": f"{_exp_title(home, v['experiment_id'])} — 측정표 {q['v']}", "sub": "원본 + 정정·제외 적용 결과",
                "html": render_rows(home, q["v"], q.get("row"), terms)}
    if t == "exp":
        return {"title": f"{_exp_title(home, q['exp'])} — 진행표·설계", "sub": q["exp"],
                "html": render_exp(home, q["exp"], q.get("task"), terms)}
    if t == "raw":
        return {"title": "원본 측정 파일(읽기 전용 사본)", "sub": q["id"], "html": render_raw(home, q["id"], terms)}
    return {"title": "", "html": _notice("미리 볼 수 없는 항목입니다.")}
