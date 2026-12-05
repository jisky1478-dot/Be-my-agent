"""5장 PPTX: 질문/설계 · 진행/일탈 · 결과 · 한계 · 결정 요청.
결정적 출력: 문서 속성 시각을 승인 시각으로 고정하고 zip 항목 시각을 고정한다.
원본·측정표는 임베드하지 않는다(그림은 도형, 표 데이터 없음)."""
from __future__ import annotations

import io
import zipfile
from datetime import datetime

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Emu, Inches, Pt

from . import figure
from .claims import SLIDE_TITLES

FONT = "Malgun Gothic"
ZIP_TIME = (2000, 1, 1, 0, 0, 0)


def _text(slide, x, y, w, h, paras, size=16, bold_first=False, color=None):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    for i, t in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = t
        p.font.size = Pt(size)
        p.font.name = FONT
        if color:
            p.font.color.rgb = RGBColor.from_string(color)
        if bold_first and i == 0:
            p.font.bold = True
    return tb


def build(ctx: dict) -> bytes:
    v, els, result = ctx["version"], ctx["elements"], ctx["result"]
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    blank = prs.slide_layouts[6]
    status = (f"승인본 · {v['approved_by']} · {v['approved_at']}" if v["status"] == "approved"
              else "초안 — 검토 전 · 배포 금지")
    footer = f"버전 {v['id']} · {status} · 원본 sha256:{ctx['provenance']['원본 sha256'][:12]} · 합성 데이터"
    for n in range(1, 6):
        s = prs.slides.add_slide(blank)
        _text(s, Inches(0.5), Inches(0.3), Inches(12.3), Inches(0.8), [f"{n}. {SLIDE_TITLES[n]}"], 28, True)
        mine = [e for e in els if e["slide"] == n]
        flags = ctx.get("review_flags", set())
        if v["status"] != "approved":
            _text(s, Inches(8.8), Inches(0.35), Inches(4.2), Inches(0.5), ["초안 — 검토 전 · 배포 금지"], 16, True, "C00000")
        shown = [e for e in mine if not e["id"].startswith("fig.bar.")]
        if n == 3 and result and result["complete"]:
            figure.draw_pptx(s, result, Inches(0.5), Inches(1.2), Inches(6.2), Inches(4.4))
            cap = next(e for e in shown if e["id"] == "fig.caption")
            _text(s, Inches(0.5), Inches(5.65), Inches(6.2), Inches(1.2),
                  [("⚠재검토 " if cap["id"] in flags else "") + cap["text"]], 10)
            shown = [e for e in shown if e["id"] != "fig.caption"]
            body_x, body_w = Inches(7.0), Inches(5.8)
        else:
            body_x, body_w = Inches(0.5), Inches(12.3)
        paras = [("⚠재검토 " if e["id"] in flags else "") + f"[{e['label']}] {e['text']}" for e in shown]
        _text(s, body_x, Inches(1.2), body_w, Inches(5.4), paras, 13 if n == 3 else 15)
        _text(s, Inches(0.5), Inches(6.9), Inches(12.3), Inches(0.4), [footer], 10, color="666666")
        s.notes_slide.notes_text_frame.text = "연결 요소: " + ", ".join(e["id"] for e in mine)
    cp = prs.core_properties
    stamp = datetime.fromisoformat(v["approved_at"] or v["created_at"]).replace(tzinfo=None)
    cp.title = f"랩미팅 {v['id']}"
    cp.author = cp.last_modified_by = "labtrace"
    cp.created = cp.modified = stamp
    cp.revision = 1
    buf = io.BytesIO()
    prs.save(buf)
    return normalize_zip(buf.getvalue())


def normalize_zip(data: bytes) -> bytes:
    src = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            zi = zipfile.ZipInfo(info.filename, date_time=ZIP_TIME)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = 0o644 << 16
            dst.writestr(zi, src.read(info.filename))
    return out.getvalue()
