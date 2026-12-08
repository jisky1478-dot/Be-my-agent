"""숫자 대조 데모용 '정리본' 엑셀 생성기 (합성, 한 번만 실행해 결과를 커밋).
일부러 옮겨 적기 오류 하나를 넣는다: m4 경도 원자료 15 → 정리본 16.
사용: python scripts/make_audit_sample.py fixtures/audit_demo
"""
import sys
from datetime import datetime
from pathlib import Path

import openpyxl

out = Path(sys.argv[1] if len(sys.argv) > 1 else "fixtures/audit_demo")
out.mkdir(parents=True, exist_ok=True)
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "정리"
ws.append(["측정ID", "배합", "제조배치", "경도(N)", "비고"])
for r in [("m1", "A", "A1", 10), ("m2", "A", "A2", 12), ("m3", "A", "A3", 14),
          ("m4", "B", "B1", 16, "원자료에서 옮겨 적음(합성 오류 예시)"), ("m5", "B", "B2", 17), ("m6", "B", "B3", 19)]:
    ws.append(list(r))
wb.properties.creator = "synthetic"
wb.properties.created = wb.properties.modified = datetime(2026, 11, 30, 9, 0)
p = out / "쿠키경도_정리본_20261130.xlsx"
wb.save(p)
print(p)
