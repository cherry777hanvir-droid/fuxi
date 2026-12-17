# -*- coding: utf-8 -*-
"""把 manual_body.md 与 schedule.md 合成 期末复习作战手册.md。"""
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
body = (ROOT / "src" / "manual_body.md").read_text(encoding="utf-8")
schedule = (ROOT / "schedule.md").read_text(encoding="utf-8")

# 去掉 schedule.md 的 H1，避免附录里出现二级标题重复
schedule = schedule.replace("# 每日三件事总表\n\n", "")
manual = body.replace("{{SCHEDULE}}", schedule)
(ROOT / "期末复习作战手册.md").write_text(manual, encoding="utf-8")
print(f"written: {ROOT / '期末复习作战手册.md'} ({len(manual)} chars)")
