"""실험 보고서(HTML, 단일 파일, 그림 SVG 인라인). 결정적 출력: 같은 입력 → 같은 바이트."""
from __future__ import annotations

from html import escape

from . import figure
from .claims import SECTIONS

LABEL_CLASS = {"직접 관찰": "obs", "연구자 해석": "interp", "가설": "hyp", "미확인": "unk", "한계": "lim",
               "결정 요청": "dec", "계획 기록": "rec", "진행 기록": "rec", "처리 기록": "rec", "그림": "fig"}

CSS = """body{font-family:'Malgun Gothic','Apple SD Gothic Neo',sans-serif;max-width:860px;margin:2em auto;line-height:1.6;color:#222;padding:0 1em}
h1{font-size:1.5em}h2{font-size:1.15em;border-bottom:1px solid #ccc;padding-bottom:.2em;margin-top:1.6em}
.banner{padding:.6em 1em;border-radius:4px;margin:1em 0}.approved{background:#e8f3e8}.draft{background:#fff1d6;border:2px dashed #c80}
.el{margin:.5em 0;white-space:pre-line}.tag{display:inline-block;font-size:.75em;padding:0 .45em;border-radius:3px;margin-right:.5em;color:#fff;vertical-align:middle}
.obs{background:#2e6b3a}.interp{background:#7a3b8f}.hyp{background:#b8651b}.unk{background:#888}.lim{background:#a33}.dec{background:#1f4e79}.rec{background:#555}.fig{background:#2a7f8f}
.eid{color:#999;font-size:.75em;margin-left:.5em}table{border-collapse:collapse}td,th{border:1px solid #ccc;padding:.2em .5em;font-size:.9em}
.prov{font-size:.85em;color:#444}"""


def render(ctx: dict) -> str:
    v, els, result = ctx["version"], ctx["elements"], ctx["result"]
    approved = v["status"] == "approved"
    o = ["<!DOCTYPE html>", '<html lang="ko"><head><meta charset="utf-8">',
         f"<title>실험 보고서 {escape(v['id'])}</title><style>{CSS}</style></head><body>",
         f"<h1>실험 보고서 — 버전 {escape(v['id'])}</h1>"]
    if approved:
        o.append(f'<div class="banner approved">승인본 · 승인자 {escape(v["approved_by"])} · {escape(v["approved_at"])}</div>')
    else:
        o.append('<div class="banner draft"><b>초안 — 검토 전.</b> 승인되지 않았으며 배포용이 아닙니다.' +
                 (f' 상위 버전 {escape(v["parent_id"])} 대비 ⚠재검토 요소 {len(ctx.get("review_flags", ()))}개.' if v["parent_id"] else "") + '</div>')
    o.append('<p class="prov">합성 데이터(제품 테스트용). 수치는 코드가 계산했고 문장은 템플릿/연구자 입력입니다. '
             '각 문장의 색 라벨은 직접 관찰·연구자 해석·가설·미확인 등을 구분합니다.</p>')
    for sec, title in SECTIONS.items():
        o.append(f"<h2>{escape(title)}</h2>")
        if sec == 1 and ctx.get("design_questions"):
            o.append('<div class="el"><span class="tag unk">설계 점검</span>' +
                     escape(" / ".join(ctx["design_questions"])) + "</div>")
        if sec == 3 and result and result["complete"]:
            o.append(figure.svg(result))
        for e in els:
            if e["section"] == sec and not e["id"].startswith("fig.bar."):
                warn = '<span class="tag lim">⚠재검토</span>' if e["id"] in ctx.get("review_flags", set()) else ""
                o.append(f'<div class="el" id="{escape(e["id"])}">{warn}<span class="tag {LABEL_CLASS[e["label"]]}">'
                         f'{escape(e["label"])}</span>{escape(e["text"])}<span class="eid">[{escape(e["id"])}]</span></div>')
        if sec == 3 and result and result["complete"]:
            o.append("<table><tr><th>배합</th><th>배치</th><th>측정 수</th><th>배치 평균</th></tr>")
            for g, gv in result["groups"].items():
                for b, bv in gv["batches"].items():
                    o.append(f"<tr><td>{escape(g)}</td><td>{escape(b)}</td><td>{bv['n']}</td><td>{bv['mean']:.1f}</td></tr>")
            o.append("</table>")
    o.append("<h2>출처와 재현 정보</h2><table>")
    for k, val in ctx["provenance"].items():
        o.append(f"<tr><th>{escape(k)}</th><td><code>{escape(str(val))}</code></td></tr>")
    o.append("</table></body></html>")
    return "\n".join(o) + "\n"
