"""합성 '연구실 폴더' 샘플 생성기 (테스트 fixture용, 한 번만 실행해 결과를 커밋).
필요: openpyxl, python-pptx. 선택: LibreOffice(soffice) — xlsx를 다시 저장해 수식 캐시값을 채움(실제 Excel 파일과 비슷하게).
사용: python scripts/make_folder_sample.py fixtures/folder_sample
"""
import shutil
import subprocess
import sys
import tempfile
from datetime import date
from pathlib import Path

import openpyxl
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt

out = Path(sys.argv[1] if len(sys.argv) > 1 else "fixtures/folder_sample")
if out.exists():
    shutil.rmtree(out)
(out / "2026-11_쿠키").mkdir(parents=True)
(out / "2026-11_겔").mkdir()
(out / "랩미팅").mkdir()


def roundtrip(path: Path):
    if not shutil.which("soffice"):
        return
    with tempfile.TemporaryDirectory() as td:
        subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", td, str(path)],
                       check=True, capture_output=True)
        shutil.copyfile(Path(td) / path.name, path)


# 쿠키 원자료 (합성)
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "원자료"
ws.append(["측정ID", "배합", "제조배치", "경도(N)", "측정일", "비고"])
rows = [("m1", "A", "A1", 10), ("m2", "A", "A2", 12), ("m3", "A", "A3", 14),
        ("m4", "B", "B1", 15), ("m5", "B", "B2", 17), ("m6", "B", "B3", 19)]
for i, (mid, f, b, v) in enumerate(rows):
    ws.append([mid, f, b, v, date(2026, 11, 27), "프로브 교체 후" if mid == "m4" else None])
    ws.cell(row=ws.max_row, column=5).number_format = "yyyy-mm-dd"
s2 = wb.create_sheet("요약")
s2.append(["배합", "평균 경도(N)", "측정 수"])
s2.append(["A", "=AVERAGE(원자료!D2:D4)", "=COUNT(원자료!D2:D4)"])
s2.append(["B", "=AVERAGE(원자료!D5:D7)", "=COUNT(원자료!D5:D7)"])
p = out / "2026-11_쿠키" / "쿠키경도_원자료_20261127.xlsx"
wb.save(p)
roundtrip(p)

# 겔 원자료 (합성)
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "TA_raw"
ws.append(["sample", "conc", "batch", "gel strength (g)", "memo"])
for mid, c, b, v, memo in [("g1", "C05", "C05-1", 182, ""), ("g2", "C05", "C05-1", 176, ""),
                           ("g3", "C05", "C05-2", 190, ""), ("g4", "C05", "C05-2", 186, ""),
                           ("g5", "C10", "C10-1", 341, ""), ("g6", "C10", "C10-1", 352, ""),
                           ("g7", "C10", "C10-2", 330, "프로브 교체로 30분 지연"), ("g8", "C10", "C10-2", 336, "")]:
    ws.append([mid, c, b, v, memo or None])
p = out / "2026-11_겔" / "겔강도_TA_261120.xlsx"
wb.save(p)
roundtrip(p)

# 랩미팅 PPT (합성)
prs = Presentation()
s = prs.slides.add_slide(prs.slide_layouts[0])
s.shapes.title.text = "랩미팅 2026-12-01"
s.placeholders[1].text = "연구자1 · 쿠키 경도 / 한천 겔 강도 (합성 데이터)"
s = prs.slides.add_slide(prs.slide_layouts[5])
s.shapes.title.text = "쿠키 경도 결과"
tbl = s.shapes.add_table(3, 4, Inches(1), Inches(2), Inches(8), Inches(1.5)).table
for r, row in enumerate([["배합", "평균 경도(N)", "독립 배치", "측정 수"], ["A", "12.0", "3", "3"], ["B", "17.0", "3", "3"]]):
    for c, val in enumerate(row):
        tbl.cell(r, c).text = val
s.notes_slide.notes_text_frame.text = "m2 값 재확인 필요 — A2 배치 라벨이 흐릿했음"
s = prs.slides.add_slide(prs.slide_layouts[5])
s.shapes.title.text = "해석과 한계"
tb = s.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(2)).text_frame
tb.text = "B가 A보다 단단한 경향"
tb.add_paragraph().text = "A 배치 간 SD 2.0 N (배치 3개)"
s = prs.slides.add_slide(prs.slide_layouts[5])
s.shapes.title.text = "겔 강도 농도별"
cd = CategoryChartData()
cd.categories = ["C05", "C10"]
cd.add_series("겔 강도(g)", (183.5, 339.75))
s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1.5), Inches(8), Inches(4.5), cd)
prs.save(out / "랩미팅" / "261201_랩미팅_연구자1.pptx")

# 지원하지 않거나 건너뛸 파일
(out / "랩미팅" / "2019_옛발표.ppt").write_bytes(b"\xd0\xcf\x11\xe0legacy-binary")
(out / "2026-11_쿠키" / "~$쿠키경도_원자료_20261127.xlsx").write_bytes(b"lock")
(out / "2026-11_겔" / "깨진파일.xlsx").write_bytes(b"not a zip file")
print("created", out)
