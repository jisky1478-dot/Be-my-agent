"""labtrace 핵심 4기준 벤치마크 (합성 데이터, 이 PC 안에서만 실행).

  ① 원본 그대로 보이는가   — 엑셀 셀 서식(자릿수·%·천 단위·날짜), PPT 원본 모양 변환 여부, PDF 원본 보기
  ② 빠르게 읽는가          — 파일 추가(색인) 시간, 미리 보기 시간
  ③ 정확히 찾는가          — 정답 위치를 아는 문장을 심어 두고 자연어 질문으로 찾기(1위/5위 안 적중률, 없는 내용 오답률)
  ④ 용량                   — 원본 대비 자료함 사본·색인 DB·미리 보기 캐시 크기

사용: python scripts/benchmark.py [--out docs/BENCHMARK.md] [--keep DIR]
필요: openpyxl, python-pptx, reportlab(PDF 생성용, 벤치마크에만 필요). 선택: LibreOffice(PPT 원본 모양).
측정값은 실행한 PC 사양에 따라 다릅니다. 결과 문서에 사양을 함께 적습니다.
"""
from __future__ import annotations

import argparse
import io
import json
import os
import platform
import random
import shutil
import statistics
import sys
import tempfile
import time
from datetime import date, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
os.environ.setdefault("LABTRACE_NOW", "2026-12-07T10:00:00")

FONT = "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"
WORDS = ("시료 배합 측정 경도 점도 온도 시간 결과 비교 조건 처리 저장 분석 반복 평균 편차 농도 수분 단백질 지방 "
         "전분 겔 강도 탄성 응집성 씹힘성 부착성 색도 명도 pH 산도 당도 수율 손실 건조 가열 냉각 숙성").split()


def size_of(p: Path) -> int:
    if p.is_file():
        return p.stat().st_size
    return sum(f.stat().st_size for f in p.rglob("*") if f.is_file()) if p.exists() else 0


def mb(n):
    return f"{n / 2**20:.2f} MB"


def filler(rng, n):
    return " ".join(rng.choice(WORDS) for _ in range(n))


# ---------------------------------------------------------------- 합성 파일 만들기

def make_xlsx_format(path: Path):
    """원본 서식 충실도 확인용: 화면에 보이는 값(표시 형식)을 알고 있는 셀들."""
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "서식"
    ws.append(["항목", "값", "기대 표시"])
    cases = [("소수 1자리", 12.0, "0.0", "12.0"), ("소수 2자리", 3.14159, "0.00", "3.14"),
             ("백분율", 0.153, "0.0%", "15.3%"), ("정수 백분율", 0.5, "0%", "50%"),
             ("천 단위", 1234567, "#,##0", "1,234,567"), ("천 단위 소수", 1234.5, "#,##0.00", "1,234.50"),
             ("날짜", date(2026, 11, 27), "yyyy-mm-dd", "2026-11-27"), ("일반 정수", 15, "General", "15"),
             ("일반 소수", 0.375, "General", "0.375"), ("문자", "A2-배치", "General", "A2-배치")]
    for name, v, fmt, _ in cases:
        ws.append([name, v, None])
        ws.cell(ws.max_row, 2).number_format = fmt
    for i, (_, _, _, exp) in enumerate(cases, start=2):
        ws.cell(i, 3).value = exp
    wb.save(path)
    return [(f"{i}행", c[3]) for i, c in enumerate(cases, start=2)]


def make_xlsx_big(path: Path, rows: int, needles: dict, seed=1):
    import openpyxl
    rng = random.Random(seed)
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("원자료")
    ws.append(["측정ID", "배합", "제조배치", "경도(N)", "점도(cP)", "온도(℃)", "측정일", "측정자", "장비", "비고"])
    d0 = date(2026, 9, 1)
    for i in range(1, rows + 1):
        memo = needles.get(i + 1, "")
        ws.append([f"S{seed}-{i:05d}", rng.choice("ABCD"), f"{rng.choice('ABCD')}{rng.randint(1, 9)}",
                   round(rng.uniform(5, 30), 1), rng.randint(800, 4000), round(rng.uniform(18, 26), 1),
                   (d0 + timedelta(days=i % 90)).isoformat(), f"연구자{rng.randint(1, 5)}", "TA.XT", memo])
    wb.save(path)


def make_png(nbytes_target: int, seed: int) -> bytes:
    """압축이 잘 안 되는 잡음 PNG(그림이 많은 발표 파일 흉내)."""
    import struct
    import zlib
    rng = random.Random(seed)
    w = h = int((nbytes_target / 3) ** 0.5)
    raw = b"".join(b"\x00" + bytes(rng.getrandbits(8) for _ in range(w * 3)) for _ in range(h))

    def chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d) & 0xffffffff)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw, 6)) + chunk(b"IEND", b""))


def make_pptx(path: Path, slides: int, needles: dict, seed=2):
    from pptx import Presentation
    from pptx.util import Inches, Pt
    rng = random.Random(seed)
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    img = io.BytesIO(make_png(250_000, seed))
    for i in range(1, slides + 1):
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = f"{i}. 주간 결과 — {rng.choice(WORDS)} {rng.choice(WORDS)}"
        tb = s.shapes.add_textbox(Inches(0.6), Inches(1.5), Inches(6.2), Inches(4.5)).text_frame
        tb.word_wrap = True
        tb.text = needles.get(i, filler(rng, 18))
        for _ in range(3):
            p = tb.add_paragraph()
            p.text = "• " + filler(rng, 10)
            p.font.size = Pt(16)
        if i % 3 == 0:
            t = s.shapes.add_table(4, 4, Inches(7.1), Inches(1.5), Inches(5.6), Inches(2.4)).table
            for r, row in enumerate([["배합", "평균", "SD", "n"]] + [[g, f"{rng.uniform(8, 20):.1f}", f"{rng.uniform(0.5, 3):.1f}", "3"] for g in "ABC"]):
                for c, v in enumerate(row):
                    t.cell(r, c).text = v
        if i % 4 == 0:
            img.seek(0)
            s.shapes.add_picture(img, Inches(7.4), Inches(4.2), Inches(2.6))
        s.notes_slide.notes_text_frame.text = f"발표 메모 {i}: " + filler(rng, 8)
    prs.save(path)


def make_pdf(path: Path, pages: int, needles: dict, seed=3):
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfgen import canvas
    pdfmetrics.registerFont(TTFont("KR", FONT, subfontIndex=0))
    rng = random.Random(seed)
    c = canvas.Canvas(str(path), pagesize=A4)
    for p in range(1, pages + 1):
        c.setFont("KR", 15)
        c.drawString(60, 790, f"실험 노트 {p}쪽 — 2026년 하반기 (합성 예시)")
        c.setFont("KR", 10.5)
        y = 760
        lines = [filler(rng, 11) + "." for _ in range(34)]
        if p in needles:
            lines.insert(rng.randint(5, 25), needles[p])
        for ln in lines:
            c.drawString(60, y, ln)
            y -= 20
        c.showPage()
    c.save()


# ---------------------------------------------------------------- 측정

def timed(fn, *a, **kw):
    t = time.perf_counter()
    r = fn(*a, **kw)
    return r, (time.perf_counter() - t) * 1000


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=str(ROOT / "docs" / "BENCHMARK.md"))
    ap.add_argument("--keep", help="생성 파일·홈을 지우지 않고 이 폴더에 둠")
    ap.add_argument("--quick", action="store_true", help="작은 크기로 빠르게(테스트용)")
    a = ap.parse_args(argv)

    from labtrace import app, library, preview, render
    from labtrace.db import Home

    work = Path(a.keep) if a.keep else Path(tempfile.mkdtemp(prefix="labtrace_bench_"))
    src, home_dir = work / "src", work / "home"
    shutil.rmtree(work, ignore_errors=True)
    src.mkdir(parents=True)
    Q = a.quick
    XROWS, SLIDES, PAGES = (2000, 12, 12) if Q else (20000, 40, 100)

    # 정답을 아는 '바늘' 문장
    x_needles = {13458 if not Q else 1458: "프로브 교체 후 재측정 (P/0.5R 마모 확인)",
                 7002 if not Q else 702: "오븐 예열 15분 지연, 배치 폐기"}
    p_needles = {27 if not Q else 7: "젤란검 0.3% 첨가 시 탄성 회복률이 12% 증가했다",
                 33 if not Q else 9: "대체육 패티 조직감은 압출 온도 150℃에서 가장 섬유질에 가까웠다"}
    d_needles = {73 if not Q else 8: "냉장 보관 7일차 이수(syneresis)율 4.2%로 대조군보다 낮음",
                 41 if not Q else 4: "코코넛 오일 대체 지방 겔의 융점은 31.5℃로 측정됨"}

    files = {}
    t0 = time.perf_counter()
    fmt_expect = make_xlsx_format(src / "서식_확인.xlsx")
    files["서식_확인.xlsx"] = "엑셀(서식)"
    make_xlsx_big(src / f"원자료_대용량_{XROWS}행.xlsx", XROWS, x_needles)
    files[f"원자료_대용량_{XROWS}행.xlsx"] = f"엑셀 {XROWS:,}행×10열"
    make_pptx(src / f"랩미팅_{SLIDES}장.pptx", SLIDES, p_needles)
    files[f"랩미팅_{SLIDES}장.pptx"] = f"PPT {SLIDES}장(표·그림·노트)"
    make_pdf(src / f"실험노트_{PAGES}쪽.pdf", PAGES, d_needles)
    files[f"실험노트_{PAGES}쪽.pdf"] = f"PDF {PAGES}쪽(글자)"
    gen_s = time.perf_counter() - t0

    home = Home(home_dir)
    conv_ms = None
    if render.engine() == "LibreOffice":   # PPT 원본 모양 변환 자체에 걸리는 시간(업로드 때 백그라운드에서 일어남)
        td = Path(tempfile.mkdtemp())
        _, conv_ms = timed(render._convert_libreoffice, home, src / f"랩미팅_{SLIDES}장.pptx", td)
        shutil.rmtree(td, ignore_errors=True)
    lib_before, db_before = size_of(home_dir / "library"), size_of(home_dir / "labtrace.db")

    # ② 읽기(색인) 속도
    ingest = []
    for name, desc in files.items():
        data = (src / name).read_bytes()
        r, ms = timed(library.store_upload, home, name, data)
        ingest.append({"file": name, "desc": desc, "bytes": len(data), "ms": round(ms, 1),
                       "status": r["status"], "chunks": r.get("chunks")})

    # 규모 확장: 같은 형식의 다른 내용 엑셀 2,000행 × 20개 추가 → 검색 시간이 자료량에 따라 얼마나 느려지는지
    scale_n = 5 if Q else 20
    scale_ms = []
    for k in range(scale_n):
        p = src / f"추가_{k:02d}.xlsx"
        make_xlsx_big(p, 2000, {}, seed=100 + k)
        _, ms = timed(library.store_upload, home, p.name, p.read_bytes())
        scale_ms.append(ms)

    fid = {r["relpath"].split("/")[-1]: r["id"] for r in map(dict, home.q("SELECT id, relpath FROM ext_files"))}

    # ① 원본 충실도 — 엑셀 서식
    preview.render(home, {"t": "file", "id": str(fid["서식_확인.xlsx"]), "loc": ""})  # 렌더 경로 실행 확인(결과는 아래 iter_xlsx로 비교)
    from labtrace.folder_index import iter_xlsx
    shown = {r: dict(cells) for _, r, cells in iter_xlsx(home_dir / "library" / "미분류" / "서식_확인.xlsx")}
    fmt_rows = []
    for loc, exp in fmt_expect:
        rn = loc[:-1]
        got = shown.get(rn, {}).get("B", "")
        fmt_rows.append({"loc": loc, "expected": exp, "shown": got, "ok": got == exp})

    # ② 미리 보기 속도 + ① PPT 원본 모양
    pv = {}
    big = f"원자료_대용량_{XROWS}행.xlsx"
    xrow = next(iter(x_needles))
    _, pv["xlsx_row"] = timed(preview.render, home, {"t": "file", "id": str(fid[big]), "loc": f"시트 '원자료' · {xrow}행"})
    ppt = f"랩미팅_{SLIDES}장.pptx"
    eng = render.engine()
    pslide = next(iter(p_needles))
    t = time.perf_counter()
    rp = preview.render(home, {"t": "file", "id": str(fid[ppt]), "loc": f"슬라이드 {pslide}", "wait": "240"})
    pv["pptx_first"] = (time.perf_counter() - t) * 1000
    _, pv["pptx_cached"] = timed(preview.render, home, {"t": "file", "id": str(fid[ppt]), "loc": f"슬라이드 {pslide}"})
    ppt_mode = "원본 모양(오피스 엔진 이미지)" if ("/api/slide" in rp["html"] or "slide-img" in rp["html"]) else "단순 재현(HTML)"
    pdfn = f"실험노트_{PAGES}쪽.pdf"
    _, pv["pdf_page"] = timed(preview.render, home, {"t": "file", "id": str(fid[pdfn]), "loc": f"{next(iter(d_needles))}쪽"})

    # ③ 찾기 정확도 — 실제 화면과 같은 경로(app.ask: 한국어 해석 → 검색 → 결과 카드)
    xr2 = list(x_needles)[1]
    ps2, pd2 = list(p_needles)[1], list(d_needles)[1]
    pslide1, ppage1 = pslide, next(iter(d_needles))
    QS = [  # (질문, 정답 파일, 정답 위치 일부, 유형)
        ("프로브 교체 언제였지?", big, f"{xrow}행", "단어 2개+어미"),
        ("프로브교체 기록", big, f"{xrow}행", "띄어쓰기 다름"),
        ("P/0.5R 마모", big, f"{xrow}행", "영문·기호"),
        ("오븐 예열 지연된 배치 어디 있었지?", big, f"{xr2}행", "문장형"),
        (f"S1-{xrow - 1:05d} 찾아줘", big, f"{xrow}행", "측정 ID"),
        ("젤란검 넣었을 때 탄성 회복률", ppt, f"슬라이드 {pslide1}", "조사·어미 변형"),
        ("젤란검 0.3%", ppt, f"슬라이드 {pslide1}", "숫자+%"),
        ("압출 온도 150℃ 대체육", ppt, f"슬라이드 {ps2}", "단위 기호"),
        ("대체육 패티 조직감 발표 슬라이드", ppt, f"슬라이드 {ps2}", "종류 지정(PPT)"),
        ("이수율 4.2%", pdfn, f"{ppage1}쪽", "PDF 숫자"),
        ("syneresis 냉장 7일차", pdfn, f"{ppage1}쪽", "영문 혼용"),
        ("냉장보관 이수", pdfn, f"{ppage1}쪽", "PDF 띄어쓰기 다름"),
        ("코코넛 오일 대체 지방 융점", pdfn, f"{pd2}쪽", "단어 4개"),
        ("대체지방 겔 융점 PDF에서 찾아줘", pdfn, f"{pd2}쪽", "종류 지정(PDF)+붙여쓰기"),
    ]
    NEG = ["카라기난 2% 겔 강도", "초고압 처리 600 MPa", "프로브 교체 오븐 젤란검 융점"]  # 자료에 없음(마지막은 단어 섞기)
    res_q, lat = [], []
    for q, f, loc, kind in QS:
        r, ms = timed(app.ask, home, q)
        lat.append(ms)
        items = r.get("items") or []
        rank = next((i + 1 for i, it in enumerate(items) if it["title"] == f and loc in it.get("loc", "")), None)
        res_q.append({"q": q, "kind": kind, "rank": rank, "n": len(items), "ms": round(ms, 1),
                      "tool": r["interp"]["tool"], "partial": bool(r.get("partial"))})
    res_neg = []
    for q in NEG:
        r, ms = timed(app.ask, home, q)
        lat.append(ms)
        items = r.get("items") or []
        res_neg.append({"q": q, "n": len(items), "partial": bool(r.get("partial")),
                        "top": (items[0]["title"] + " · " + items[0].get("loc", "")) if items else ""})

    # ④ 용량
    src_bytes = sum((src / n).stat().st_size for n in files) + sum((src / f"추가_{k:02d}.xlsx").stat().st_size for k in range(scale_n))
    lib_bytes = size_of(home_dir / "library") - lib_before
    db_bytes = size_of(home_dir / "labtrace.db") - db_before
    cache_bytes = size_of(home_dir / "cache")
    n_chunks = home.one("SELECT COUNT(*) n FROM ext_chunks")["n"]

    hit1 = sum(1 for r in res_q if r["rank"] == 1)
    hit5 = sum(1 for r in res_q if r["rank"] and r["rank"] <= 5)
    fp = sum(1 for r in res_neg if r["n"] and not r["partial"])
    fp_partial = sum(1 for r in res_neg if r["n"] and r["partial"])
    fmt_ok = sum(r["ok"] for r in fmt_rows)

    import labtrace
    spec = f"{platform.system()} {platform.machine()} · CPU {os.cpu_count()}코어 · Python {platform.python_version()} · labtrace {labtrace.__version__}"
    L = ["# 핵심 4기준 벤치마크 (합성 데이터)", "",
         f"- 실행: `python scripts/benchmark.py`{' --quick' if Q else ''} · {spec}",
         f"- PPT 변환 엔진: {eng or '없음(단순 재현)'} · 합성 파일 생성 {gen_s:.1f}초(측정 제외)",
         "- **측정값은 이 PC 기준입니다.** 같은 스크립트를 연구실 PC에서 돌리면 그 PC의 값이 나옵니다.", "",
         "## 요약", "",
         "| 기준 | 결과 |", "|---|---|",
         f"| ① 원본 그대로 보이는가 | 엑셀 셀 표시값 {fmt_ok}/{len(fmt_rows)} 일치 · PPT: {ppt_mode} · PDF: 브라우저 내장 PDF 보기(원본 파일 그대로) |",
         "| ② 빠르게 읽는가 | " + " · ".join(f"{x['desc']} {x['ms'] / 1000:.2f}초" for x in ingest if x['desc'] != '엑셀(서식)') + " |",
         f"| ③ 정확히 찾는가 | 질문 {len(res_q)}개 중 1위 적중 {hit1}개 · 5위 안 {hit5}개 · 없는 내용 질문 {len(res_neg)}개 중 엉뚱한 결과를 '전부 일치'로 낸 것 {fp}개(부분 일치로 표시 {fp_partial}개) · 질문당 중앙값 {statistics.median(lat):.0f} ms |",
         f"| ④ 용량 | 원본 {mb(src_bytes)} → 자료함 사본 {mb(lib_bytes)} + 색인 DB {mb(db_bytes)} + 미리 보기 캐시 {mb(cache_bytes)} (사본 제외 추가분 {(db_bytes + cache_bytes) / max(src_bytes, 1) * 100:.0f}%) |",
         "", "## ① 원본 충실도 — 엑셀 셀 표시값", "", "| 셀 | 엑셀 화면 표시 | labtrace 표시 | 일치 |", "|---|---|---|---|"]
    L += [f"| {r['loc']} | `{r['expected']}` | `{r['shown']}` | {'✅' if r['ok'] else '❌'} |" for r in fmt_rows]
    L += ["", "## ② 읽기·미리 보기 속도", "", "| 파일 | 크기 | 추가(복사+색인) | 색인 조각 |", "|---|---|---|---|"]
    L += [f"| {x['desc']} | {mb(x['bytes'])} | {x['ms']:.0f} ms | {x['chunks']} |" for x in ingest]
    L += [f"| 엑셀 2,000행 × {scale_n}개 추가 | — | 평균 {statistics.mean(scale_ms):.0f} ms/개 | — |", "",
          "| 미리 보기 | 시간 |", "|---|---|",
          f"| 엑셀 {XROWS:,}행 중 해당 행으로 이동 | {pv['xlsx_row']:.0f} ms |",
          f"| PPT {SLIDES}장 원본 모양 변환(추가 직후 백그라운드 1회) | {(conv_ms or 0) / 1000:.1f} 초 |",
          f"| PPT 해당 슬라이드 — 변환이 끝난 뒤 처음 열기 | {pv['pptx_first']:.0f} ms |",
          f"| PPT 해당 슬라이드 — 두 번째부터(캐시) | {pv['pptx_cached']:.0f} ms |",
          f"| PDF 해당 쪽 | {pv['pdf_page']:.0f} ms (화면 그리기는 브라우저가 함) |",
          "", "※ PPT는 추가하는 순간 백그라운드에서 원본 모양 변환을 시작하므로, 실제로는 추가 후 조금 지나 열면 캐시 속도로 보입니다.",
          "", "## ③ 찾기 정확도", "", "| 질문 | 유형 | 정답 순위 | 결과 수 | 시간 |", "|---|---|---|---|---|"]
    L += [f"| {r['q']} | {r['kind']} | {('**' + str(r['rank']) + '위**') if r['rank'] else '❌ 못 찾음'}{' (부분 일치)' if r['partial'] else ''} | {r['n']} | {r['ms']:.0f} ms |" for r in res_q]
    L += ["", "| 자료에 없는 질문 | 결과 | 맨 위 결과 |", "|---|---|---|"]
    L += [f"| {r['q']} | {r['n']}건{' (부분 일치로 표시)' if r['partial'] else ''} | {r['top'] or '—'} |" for r in res_neg]
    L += ["", f"## ④ 용량 (전체 {len(files) + scale_n}개 파일, 색인 조각 {n_chunks:,}개)", "",
          "| 항목 | 크기 |", "|---|---|",
          f"| 원본 파일 합계 | {mb(src_bytes)} |", f"| 자료함 사본(원본 복사) | {mb(lib_bytes)} |",
          f"| 색인 DB(labtrace.db) 증가분 | {mb(db_bytes)} |", f"| PPT 원본 모양 캐시(PDF+슬라이드 이미지) | {mb(cache_bytes)} |",
          "| 한 파일 최대 | 300 MB · 엑셀 시트당 50,000행까지 색인 · 미리 보기 격자 400행 · 슬라이드 120장 |",
          f"| 환산 | 색인 조각(엑셀 1행·PPT 슬라이드 1장·PDF 약 600자) 1만 개당 DB 약 {db_bytes / max(n_chunks, 1) * 10000 / 2**20:.1f} MB |",
          "", "※ 색인 DB가 원본보다 큰 이유: .xlsx·.pptx는 압축(zip) 파일이라 글자가 10배 안팎 줄어 있습니다. 색인은 빨리 찾기 위해 압축을 푼 글자로 저장합니다. "
          "그림·도형은 색인하지 않으므로 그림이 많은 PPT·PDF는 원본보다 훨씬 작게 색인됩니다.",
          "", "## 한계", "- 합성 파일입니다. 실제 연구실 파일(병합 셀, 수식, 그림 많은 PPT, 2단 논문 PDF, 스캔 PDF)에서는 값이 다를 수 있습니다.",
          "- 정확도 질문 세트는 제가 만든 것이라 실제 사용자의 질문 방식을 대표하지 않습니다. 실제 질문 20~30개로 다시 재는 것이 다음 단계입니다.",
          ""]
    Path(a.out).write_text("\n".join(L), encoding="utf-8")
    (Path(a.out).with_suffix(".json")).write_text(json.dumps(
        {"spec": spec, "ingest": ingest, "preview_ms": pv, "ppt_convert_ms": conv_ms, "format": fmt_rows, "queries": res_q, "negatives": res_neg,
         "bytes": {"src": src_bytes, "library": lib_bytes, "db": db_bytes, "cache": cache_bytes}, "ppt_mode": ppt_mode},
        ensure_ascii=False, indent=1), encoding="utf-8")
    print("\n".join(L[:14]))
    print(f"\n→ {a.out}")
    if not a.keep:
        shutil.rmtree(work, ignore_errors=True)


if __name__ == "__main__":
    main()
