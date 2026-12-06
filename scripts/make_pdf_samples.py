"""합성 PDF 샘플 생성기 (테스트 fixture용, 한 번 실행해 결과를 커밋).
필요: LibreOffice(soffice), pypdf. 사용: python scripts/make_pdf_samples.py
- demo/실험노트_한천겔_20261118.pdf : 3쪽 한글 실험 노트(글자 있음)
- demo/261201_랩미팅_연구자1.pdf      : 랩미팅 PPT를 PDF로 내보낸 것
- edge/스캔본_이미지만.pdf            : 글자 없는 그림 PDF(스캔본 흉내)
- edge/잠긴_보고서.pdf                : 열기 암호가 걸린 PDF (암호는 테스트용 더미 값)
"""
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from pypdf import PdfReader, PdfWriter

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "fixtures" / "pdf"
DUMMY_LOCK = "labtrace-test-lock"  # 테스트용 더미 값(실제 비밀 아님)
NOTE = """<html><head><meta charset="utf-8"><style>body{font-family:'Noto Sans CJK KR','NanumGothic','WenQuanYi Zen Hei',sans-serif}
h1{font-size:20pt} p{font-size:11pt} .pb{page-break-before:always}</style></head><body>
<h1>실험 노트 — 한천 겔 강도 (합성 예시)</h1>
<p>2026-11-18 한천 1.0%, 1.5%, 2.0% 겔을 제조하였다. 겔화 후 4 °C에서 24시간 보관.</p>
<p>TA.XT 텍스처 분석기로 압축 시험(프로브 P/0.5R, 속도 1 mm/s)을 수행하였다.</p>
<h1 class="pb">2쪽: 문제와 조치</h1>
<p>11월 20일 측정 중 프로브 교체 후 기준선이 흔들려 G2 배치 3번 시료를 재측정하였다.</p>
<p>Gel strength values were higher at 2.0% agar, in agreement with previous findings.</p>
<h1 class="pb">3쪽: 다음 계획</h1>
<p>젤란검(gellan gum) 혼합 겔의 경도와 이수율(syneresis)을 비교할 예정이다.</p>
</body></html>"""


def soffice(src: Path, fmt: str, outdir: Path):
    subprocess.run(["soffice", "--headless", "--convert-to", fmt, "--outdir", str(outdir), str(src)],
                   check=True, capture_output=True, timeout=180)


def main():
    if OUT.exists():
        shutil.rmtree(OUT)
    (OUT / "demo").mkdir(parents=True)
    (OUT / "edge").mkdir()
    with tempfile.TemporaryDirectory() as td:
        td = Path(td)
        (td / "note.html").write_text(NOTE, "utf-8")
        soffice(td / "note.html", "pdf:writer_web_pdf_Export", td)
        shutil.copy(td / "note.pdf", OUT / "demo" / "실험노트_한천겔_20261118.pdf")
        shutil.copy(ROOT / "fixtures/folder_sample/랩미팅/261201_랩미팅_연구자1.pptx", td / "deck.pptx")
        soffice(td / "deck.pptx", "pdf", td)
        shutil.copy(td / "deck.pdf", OUT / "demo" / "261201_랩미팅_연구자1.pdf")
        sys.path.insert(0, str(ROOT))
        from labtrace.launcher import make_icon
        ico = make_icon(td / "i.ico", 64).read_bytes()
        (td / "scan.png").write_bytes(ico[22:])          # 글자 없는 그림 한 장 → 스캔본 흉내
        soffice(td / "scan.png", "pdf", td)
        shutil.copy(td / "scan.pdf", OUT / "edge" / "스캔본_이미지만.pdf")
        w = PdfWriter(clone_from=str(td / "note.pdf"))
        w.encrypt(user_password=DUMMY_LOCK, owner_password=DUMMY_LOCK + "-owner")
        with open(OUT / "edge" / "잠긴_보고서.pdf", "wb") as f:
            w.write(f)
    for p in sorted(OUT.rglob("*.pdf")):
        r = PdfReader(str(p))
        print(p.relative_to(ROOT), "잠김" if r.is_encrypted else f"{len(r.pages)}쪽")


if __name__ == "__main__":
    main()
