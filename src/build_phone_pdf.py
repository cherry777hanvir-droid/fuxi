# -*- coding: utf-8 -*-
"""把一页纸作战卡 + 期末周课表 PDF 合并成带书签的手机版 PDF。"""
from pathlib import Path

from pypdf import PdfReader, PdfWriter

ROOT = Path(__file__).resolve().parents[1]
out = ROOT / "期末作战室-手机版.pdf"

w = PdfWriter()
w.append(str(ROOT / "一页纸作战卡.pdf"))
w.append(str(ROOT / "期末周课表.pdf"))
labels = [
    ("一页纸作战卡", 0),
    ("第1周 12.17–12.20", 1),
    ("第2周 12.21–12.27", 2),
    ("第3周 12.28–1.3", 3),
    ("第4周 1.4–1.10", 4),
    ("第5周 1.11–1.13", 5),
    ("考试与体育", 6),
    ("每日保底", 7),
    ("说明", 10),
]
for title, page in labels:
    w.add_outline_item(title, page)
w.write(str(out))
w.close()
r = PdfReader(str(out))
print(f"written: {out} ({len(r.pages)} pages, {out.stat().st_size} bytes)")
