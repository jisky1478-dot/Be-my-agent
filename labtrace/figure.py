"""그림 1: 같은 레이아웃을 SVG(보고서)와 PPTX 도형(덱)으로 그린다.
PPTX 네이티브 차트는 내부에 데이터 워크북을 임베드하므로 쓰지 않는다(원본/측정표 비임베드 원칙)."""
from __future__ import annotations

import math
from xml.sax.saxutils import escape


def layout(result: dict) -> dict:
    G = result["groups"]
    vals = [p["value"] for v in G.values() for p in v["points"]] + [v["mean"] for v in G.values() if v["mean"] is not None]
    top = max(vals) if vals else 1
    step = 5 if top <= 50 else 10 ** math.floor(math.log10(top))
    ymax = math.ceil(top * 1.15 / step) * step
    return {"ymax": ymax, "ticks": list(range(0, int(ymax) + 1, int(step))),
            "groups": [{"name": g, "mean": v["mean"], "batch_means": list(v["batch_means"].values()),
                        "points": [p["value"] for p in v["points"]]} for g, v in G.items()],
            "ylabel": f"{result['response'].get('name', '')} ({result['response'].get('unit', '')})"}


def _geom(L, W, H):
    left, right, top, bottom = 0.16 * W, 0.04 * W, 0.08 * H, 0.16 * H
    pw, ph = W - left - right, H - top - bottom
    n = len(L["groups"])
    slot = pw / max(n, 1)
    y = lambda v: top + ph * (1 - v / L["ymax"])
    return left, top, pw, ph, slot, y


def svg(result: dict, W=480, H=320) -> str:
    L = layout(result)
    left, top, pw, ph, slot, y = _geom(L, W, H)
    o = [f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {W} {H}" width="{W}" height="{H}" '
         f'font-family="sans-serif" font-size="12" role="img" aria-label="그림 1">']
    for t in L["ticks"]:
        o.append(f'<line x1="{left:.1f}" x2="{left+pw:.1f}" y1="{y(t):.1f}" y2="{y(t):.1f}" stroke="#e5e5e5"/>')
        o.append(f'<text x="{left-6:.1f}" y="{y(t)+4:.1f}" text-anchor="end" fill="#555">{t}</text>')
    o.append(f'<line x1="{left:.1f}" x2="{left:.1f}" y1="{top:.1f}" y2="{top+ph:.1f}" stroke="#333"/>')
    o.append(f'<line x1="{left:.1f}" x2="{left+pw:.1f}" y1="{top+ph:.1f}" y2="{top+ph:.1f}" stroke="#333"/>')
    o.append(f'<text transform="translate(16,{top+ph/2:.1f}) rotate(-90)" text-anchor="middle">{escape(L["ylabel"])}</text>')
    for i, g in enumerate(L["groups"]):
        cx = left + slot * (i + 0.5)
        bw = slot * 0.45
        if g["mean"] is not None:
            o.append(f'<rect x="{cx-bw/2:.1f}" y="{y(g["mean"]):.1f}" width="{bw:.1f}" height="{top+ph-y(g["mean"]):.1f}" fill="#9ec5e8"/>')
        for k, v in enumerate(g["points"]):
            o.append(f'<circle cx="{cx+bw/2+10:.1f}" cy="{y(v):.1f}" r="2.5" fill="#777"/>')
        for v in g["batch_means"]:
            o.append(f'<circle cx="{cx:.1f}" cy="{y(v):.1f}" r="5" fill="#1f4e79"/>')
        o.append(f'<text x="{cx:.1f}" y="{top+ph+18:.1f}" text-anchor="middle">{escape(g["name"])}</text>')
    o.append("</svg>")
    return "\n".join(o)


def draw_pptx(slide, result: dict, x, y0, W, H):
    """EMU 단위 영역(x,y0,W,H)에 도형으로 그린다."""
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
    from pptx.util import Pt

    L = layout(result)
    left, top, pw, ph, slot, yf = _geom(L, W, H)
    Y = lambda v: int(y0 + yf(v))
    X = lambda v: int(x + v)

    def line(x1, y1, x2, y2, rgb):
        c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, x1, y1, x2, y2)
        c.line.color.rgb = RGBColor.from_string(rgb)

    def label(txt, cx, cy, w, h, size=11):
        tb = slide.shapes.add_textbox(int(cx), int(cy), int(w), int(h))
        p = tb.text_frame.paragraphs[0]
        p.text = txt
        p.font.size = Pt(size)
        return tb

    for t in L["ticks"]:
        line(X(left), Y(t), X(left + pw), Y(t), "E5E5E5")
        label(str(t), X(left - 0.12 * W), Y(t) - Pt(9), 0.1 * W, Pt(18), 10)
    line(X(left), Y(L["ymax"]), X(left), Y(0), "333333")
    line(X(left), Y(0), X(left + pw), Y(0), "333333")
    label(L["ylabel"], X(0), y0, 0.2 * W, Pt(18), 10)
    for i, g in enumerate(L["groups"]):
        cx = left + slot * (i + 0.5)
        bw = slot * 0.45
        if g["mean"] is not None:
            r = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, X(cx - bw / 2), Y(g["mean"]), int(bw), Y(0) - Y(g["mean"]))
            r.fill.solid(); r.fill.fore_color.rgb = RGBColor(0x9E, 0xC5, 0xE8); r.line.fill.background()
        for v in g["points"]:
            d = Pt(5)
            s = slide.shapes.add_shape(MSO_SHAPE.OVAL, X(cx + bw / 2) + Pt(8), Y(v) - d // 2, d, d)
            s.fill.solid(); s.fill.fore_color.rgb = RGBColor(0x77, 0x77, 0x77); s.line.fill.background()
        for v in g["batch_means"]:
            d = Pt(10)
            s = slide.shapes.add_shape(MSO_SHAPE.OVAL, X(cx) - d // 2, Y(v) - d // 2, d, d)
            s.fill.solid(); s.fill.fore_color.rgb = RGBColor(0x1F, 0x4E, 0x79); s.line.fill.background()
        label(g["name"], X(cx) - Pt(20), Y(0) + Pt(4), Pt(40), Pt(18), 12)
