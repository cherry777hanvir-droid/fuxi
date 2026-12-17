# -*- coding: utf-8 -*-
"""生成《期末周课表.xlsx》：像课程表一样的 5 周时间表 + 考试/体育 + 每日保底 + 说明。
数据源：plan.json（唯一数据源）。
"""
from __future__ import annotations

import json
import re
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins

ROOT = Path(__file__).resolve().parents[1]
PLAN = json.loads((ROOT / "plan.json").read_text(encoding="utf-8"))

# ------------------------------------------------------------------ 色彩
INK = "FF241F19"
INK2 = "FF3A332A"
MUTED = "FF6E6355"
PAPER = "FFF7F2E8"
CARD = "FFFFFCF6"
LINE = "FFD8CDBD"
LINE_STRONG = "FFCDBEA5"
VERMILION = "FFB53926"
VERMILION_DEEP = "FF9E2F1F"
EXAM_FILL = "FF2A241D"
CLASS_FILL = "FFEFE8DA"
PE_FILL = "FFEEF1DD"
PE_DARK = "FF66752F"
FREE_FILL = "FFF3ECDF"
NEUTRAL = "FFFAF5EB"
GRAY_FILL = "FFEDE7DB"

SUBJECT_FILL = {
    "t": "FFF7E3DE",
    "m": "FFDDEFF0",
    "p": "FFECE4F6",
    "mao": "FFF7E0E7",
    "xi": "FFF8EAD9",
    "c": "FFE0F0E5",
    "e": "FFE2EBF7",
}
SUBJECT_DARK = {
    "t": "FFB83B2D",
    "m": "FF1F6F78",
    "p": "FF6B4FA1",
    "mao": "FFB23A5A",
    "xi": "FFC4741B",
    "c": "FF2F7D4F",
    "e": "FF2B5FA8",
}
SUBJECTS = {s["code"]: s for s in PLAN["subjects"]}
SUBJECTS["setup"] = {"code": "setup", "short": "启动", "color": "#8C7B6B"}
PE_MAP = {p["id"]: p for p in PLAN["peSessions"]}
EXAM_MAP = {e["id"]: e for e in PLAN["exams"]}
DAY_MAP = {d["date"]: d for d in PLAN["days"]}

WEEKDAYS = "一二三四五六日"
ROLE_LABEL = {"main": "主攻", "second": "次攻", "light": "轻任务"}

WEEKS = [
    {
        "no": 1,
        "start": "2026-12-14",
        "end": "2026-12-20",
        "range": "12/17–12/20",
        "title": "启动 + 搭骨架",
        "subtitle": "计划从 12/17 开始 · 12/18 先问清英语要求，可能要切 Plan B",
        "tab": "W1 12.17-12.20",
        "tab_color": "B23A5A",
    },
    {
        "no": 2,
        "start": "2026-12-21",
        "end": "2026-12-27",
        "range": "12/21–12/27",
        "title": "毛概收口，首考",
        "subtitle": "12/27 19:00 毛概 · 若英语 12/22 12:00 前交/汇报 → 立即切 Plan B（见「说明」）",
        "tab": "W2 12.21-12.27",
        "tab_color": "B83B2D",
    },
    {
        "no": 3,
        "start": "2026-12-28",
        "end": "2027-01-03",
        "range": "12/28–1/3",
        "title": "工程材料优先",
        "subtitle": "12/28–1/6 两套真题；习概启动；化学跟课；英语三件套",
        "tab": "W3 12.28-1.3",
        "tab_color": "1F6F78",
    },
    {
        "no": 4,
        "start": "2027-01-04",
        "end": "2027-01-10",
        "range": "1/4–1/10",
        "title": "工程材料考试 + 收尾",
        "subtitle": "1/6 19:00 工程材料；1/9 14:00 习概；理论力学/概率论/化学进入模拟",
        "tab": "W4 1.4-1.10",
        "tab_color": "B83B2D",
    },
    {
        "no": 5,
        "start": "2027-01-11",
        "end": "2027-01-17",
        "range": "1/11–1/13",
        "title": "收尾四门",
        "subtitle": "1/11 化学 → 1/12 理论力学/概率论 → 1/13 英语；考完就解放",
        "tab": "W5 1.11-1.13",
        "tab_color": "C4741B",
    },
]

SLOTS = [
    ("早段", "07:30–09:40", 66),
    ("上午", "09:00–12:00", 70),
    ("下午", "13:30–17:00", 72),
    ("傍晚", "16:30–18:00", 64),
    ("晚上", "19:00–21:00", 70),
    ("夜间", "21:00–22:30", 60),
]

THIN = Side(style="thin", color=LINE)
MEDIUM = Side(style="medium", color=INK)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
OUTER = Border(left=MEDIUM, right=MEDIUM, top=MEDIUM, bottom=MEDIUM)


def date_cn(d: date) -> str:
    return f"{d.month}/{d.day}"


def parse_start(t: str) -> str | None:
    m = re.search(r"(\d{1,2}):(\d{2})", t or "")
    if not m:
        return None
    return f"{int(m.group(1)):02d}:{m.group(2)}"


def slot_for_event(ev: dict) -> str:
    kind = ev.get("kind")
    if kind == "pe":
        return "傍晚"
    if kind == "pe-class":
        return "晚上"
    start = parse_start(ev.get("time", "")) or "19:00"
    if kind == "exam":
        if start < "12:00":
            return "上午"
        if start < "18:00":
            return "下午"
        return "晚上"
    if kind == "class":
        if start < "09:00":
            return "早段"
        if start < "12:00":
            return "上午"
        if start < "18:00":
            return "下午"
        return "晚上"
    return "晚上"


def slot_for_task(t: dict) -> str:
    tm = t.get("time", "")
    if "今晚" in tm:
        return "晚上"
    if "睡前" in tm:
        return "夜间"
    start = parse_start(tm)
    if not start:
        return "晚上"
    if start < "09:00":
        return "早段"
    if start < "12:00":
        return "上午"
    if start < "17:00":
        return "下午"
    if start < "18:00":
        return "傍晚"
    if start < "20:45":
        return "晚上"
    return "夜间"


TITLE_OVERRIDE = {
    "d25-t2": "理论力学/概率论：公式卡 + 易错步骤",
    "d25-t3": "概率论 + 理论力学：公式卡最后一眼",
}

# 第 5 周两个一格双块，用紧凑文案，避免在 92pt 行高里被裁。
CELL_TEXT_OVERRIDE = {
    ("2027-01-11", "上午"): "09:00–10:30 · 主攻\n化学：考前速记 + 错题\n10:30–11:30 · 次攻\n理论/概率：公式卡",
    ("2027-01-12", "下午"): "13:30–14:30 · 次攻\n概率论：公式卡最后一眼\n15:00–17:00 · 概率论考试\n二教 218",
}


def clean_title(title: str) -> str:
    return re.sub(r"^[^：]{1,14}：", "", title).strip()


def task_block(t: dict) -> dict:
    subject = SUBJECTS.get(t["subject"], SUBJECTS["setup"])
    role = ROLE_LABEL.get(t["role"], t["role"])
    if t["id"] in TITLE_OVERRIDE:
        second = TITLE_OVERRIDE[t["id"]]
    else:
        second = f"{subject['short']}：{clean_title(t['title'])}"
    text = f"{t['time']} · {role}\n{second}"
    return {
        "kind": "task",
        "subject": t["subject"],
        "text": text,
        "fill": SUBJECT_FILL.get(t["subject"], NEUTRAL),
        "sort": parse_start(t["time"]) or "00:00",
    }


def event_block(ev: dict) -> dict:
    kind = ev["kind"]
    if kind == "exam":
        parts = [x.strip() for x in ev["title"].split("·")]
        name = parts[0]
        room = parts[1] if len(parts) > 1 else ""
        text = f"{name}\n{ev['time']}" + (f" · {room}" if room else "")
        return {"kind": "exam", "subject": ev.get("subject", ""), "text": text, "fill": EXAM_FILL, "sort": parse_start(ev["time"]) or "00:00"}
    if kind == "pe":
        return {"kind": "pe", "subject": "pe", "text": f"{ev['title']}\n{ev['time']}", "fill": PE_FILL, "sort": parse_start(ev["time"]) or "16:30"}
    if kind == "class":
        return {"kind": "class", "subject": ev.get("subject", ""), "text": f"{ev['title']}\n{ev['time']}", "fill": CLASS_FILL, "sort": parse_start(ev["time"]) or "08:00"}
    if kind == "pe-class":
        return {"kind": "pe-class", "subject": "pe", "text": f"{ev['title']}\n{ev['time']}", "fill": CLASS_FILL, "sort": parse_start(ev["time"]) or "19:00"}
    return {"kind": "free", "subject": "", "text": ev["title"], "fill": FREE_FILL, "sort": parse_start(ev["time"]) or "21:00"}


FREE_NOTES = {
    ("2026-12-18", "夜间"): "20:00 后自由",
    ("2026-12-20", "夜间"): "20:00 后自由；周复盘 10min",
    ("2026-12-25", "夜间"): "20:30 后自由夜",
    ("2026-12-27", "夜间"): "考完休息，不学",
    ("2026-12-31", "晚上"): "18:00 后自由（跨年）",
    ("2027-01-06", "夜间"): "考后休息 1 小时",
    ("2027-01-13", "夜间"): "考完啦！去庆祝",
}

# 为每周生成 (day, slot) -> [blocks]
WEEK_CELLS: dict[str, dict[tuple[str, str], list[dict]]] = {}
for week in WEEKS:
    cells: dict[tuple[str, str], list[dict]] = {}
    cur = date.fromisoformat(week["start"])
    for i in range(7):
        d = cur + timedelta(days=i)
        ds = d.isoformat()
        if ds not in DAY_MAP:
            continue
        day = DAY_MAP[ds]
        for ev in day["events"]:
            slot = slot_for_event(ev)
            cells.setdefault((ds, slot), []).append(event_block(ev))
        for t in day["tasks"]:
            slot = slot_for_task(t)
            cells.setdefault((ds, slot), []).append(task_block(t))
    for (ds, slot), note in FREE_NOTES.items():
        if ds >= week["start"] and ds <= week["end"] and (ds, slot) not in cells:
            cells[(ds, slot)] = [{"kind": "free", "subject": "", "text": note, "fill": FREE_FILL, "sort": "21:00"}]
    for key in cells:
        cells[key].sort(key=lambda b: b["sort"])
    WEEK_CELLS[week["start"]] = cells


def day_header_info(ds: str) -> tuple[str, str, str]:
    """返回 (header_text, fill, font_color)。"""
    day = DAY_MAP.get(ds)
    d = date.fromisoformat(ds)
    wd = "周" + WEEKDAYS[d.weekday()]
    if not day:
        return f"{wd}\n{date_cn(d)}", GRAY_FILL, MUTED
    exams = [EXAM_MAP[x] for x in day.get("examIds", []) if x in EXAM_MAP]
    pe = PE_MAP.get(day.get("peId")) if day.get("peId") else None
    if exams:
        names = "+".join(e["short"] for e in exams) + "考试"
        return f"{wd}\n{date_cn(d)}\n{names}", VERMILION, "FFFFFFFF"
    if pe:
        label = pe["label"].replace("体育打卡 ", "体育 ")
        return f"{wd}\n{date_cn(d)}\n{label}", PE_FILL, "FF4D5A1F"
    return f"{wd}\n{date_cn(d)}", CARD, INK


def style_cell(cell, fill: str, color: str = INK, bold: bool = False, size: float = 9.4, align: str = "left", italic: bool = False):
    cell.fill = PatternFill("solid", fgColor=fill)
    cell.font = Font(name="Microsoft YaHei", size=size, color=color, bold=bold, italic=italic)
    cell.alignment = Alignment(horizontal=align, vertical="top" if align == "left" else "center", wrap_text=True, indent=1 if align == "left" else 0)
    cell.border = BORDER


def build_week_sheet(wb: Workbook, week: dict):
    ws = wb.create_sheet(week["tab"])
    ws.sheet_properties.tabColor = week["tab_color"]
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "B4"
    ws.column_dimensions["A"].width = 12.5
    for col in range(2, 9):
        ws.column_dimensions[get_column_letter(col)].width = 21.0
    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 26
    ws.row_dimensions[3].height = 42
    for r, (_, _, h) in enumerate(SLOTS, start=4):
        ws.row_dimensions[r].height = h
    # 第 5 周 1/11 上午、1/12 下午各有两个块（C6+T/P、P公式卡+P考试），需要更高行。
    if week["no"] == 5:
        ws.row_dimensions[5].height = 92
        ws.row_dimensions[6].height = 92
    ws.row_dimensions[10].height = 22

    # 标题
    ws.merge_cells("A1:H1")
    c = ws["A1"]
    c.value = f"期末作战室 · 第 {week['no']} 周 / {week['range']} · {week['title']}"
    c.fill = PatternFill("solid", fgColor=INK)
    c.font = Font(name="Microsoft YaHei", size=15, bold=True, color="FFFFF7EA")
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws.merge_cells("A2:H2")
    c = ws["A2"]
    c.value = week["subtitle"]
    c.fill = PatternFill("solid", fgColor=PAPER)
    c.font = Font(name="Microsoft YaHei", size=9.5, color=MUTED)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)

    # 表头
    c = ws["A3"]
    c.value = "时间"
    style_cell(c, INK2, "FFFFF7EA", bold=True, size=9.2, align="center")
    c.border = OUTER
    start_d = date.fromisoformat(week["start"])
    for i in range(7):
        d = start_d + timedelta(days=i)
        ds = d.isoformat()
        cell = ws.cell(row=3, column=2 + i)
        text, fill, color = day_header_info(ds)
        style_cell(cell, fill, color, bold=True, size=9.6, align="center")
        cell.value = text
        if ds == "2026-12-27" or ds == "2027-01-12":
            cell.border = Border(left=THIN, right=THIN, top=THIN, bottom=Side(style="medium", color=VERMILION))

    # 行标签
    for r, (name, t, _) in enumerate(SLOTS, start=4):
        c = ws.cell(row=r, column=1, value=f"{name}\n{t}")
        style_cell(c, GRAY_FILL, INK2, bold=True, size=8.8, align="center")
        c.border = OUTER

    # 空白/边界日：合并整列为灰色
    for i in range(7):
        d = start_d + timedelta(days=i)
        ds = d.isoformat()
        if ds in DAY_MAP:
            continue
        col = 2 + i
        ws.merge_cells(start_row=4, start_column=col, end_row=9, end_column=col)
        cell = ws.cell(row=4, column=col)
        if ds < PLAN["meta"]["start"]:
            msg = "计划开始前\n12/17 开始"
        else:
            msg = "考完啦\n1/13 结束"
        cell.value = msg
        cell.fill = PatternFill("solid", fgColor=GRAY_FILL)
        cell.font = Font(name="Microsoft YaHei", size=9, color=MUTED)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for rr in range(4, 10):
            ws.cell(row=rr, column=col).border = BORDER
        ws.cell(row=4, column=col).border = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

    # 主体
    for i in range(7):
        d = start_d + timedelta(days=i)
        ds = d.isoformat()
        if ds not in DAY_MAP:
            continue
        for r, (slot_name, _, _) in enumerate(SLOTS, start=4):
            cell = ws.cell(row=r, column=2 + i)
            blocks = WEEK_CELLS.get(week["start"], {}).get((ds, slot_name), [])
            if not blocks:
                style_cell(cell, CARD, MUTED, size=9)
                continue
            text = "\n\n".join(b["text"] for b in blocks)
            kinds = [b["kind"] for b in blocks]
            subs = {b["subject"] for b in blocks if b.get("subject")}
            if "exam" in kinds:
                fill, color, bold = EXAM_FILL, "FFFFF7EA", True
            elif "pe" in kinds:
                fill, color, bold = PE_FILL, "FF4D5A1F", False
            elif all(k == "free" for k in kinds):
                fill, color, bold = FREE_FILL, MUTED, False
            elif all(k in ("class", "pe-class") for k in kinds):
                fill, color, bold = CLASS_FILL, INK2, False
            elif len(subs) == 1 and all(k == "task" for k in kinds):
                fill, color, bold = SUBJECT_FILL.get(next(iter(subs)), NEUTRAL), INK, False
            else:
                fill, color, bold = NEUTRAL, INK, False
            text = CELL_TEXT_OVERRIDE.get((ds, slot_name), text)
            style_cell(cell, fill, color, bold=bold, size=9.3)
            cell.value = text
            # 左侧科目色条：用左边框表示任务色
            if "exam" in kinds:
                cell.border = Border(left=Side(style="thick", color=VERMILION), right=THIN, top=THIN, bottom=THIN)
            elif len(subs) == 1 and all(k == "task" for k in kinds):
                sub = next(iter(subs))
                cell.border = Border(left=Side(style="thick", color=SUBJECT_DARK.get(sub, LINE_STRONG)), right=THIN, top=THIN, bottom=THIN)

    # 备注
    ws.merge_cells("A10:H10")
    c = ws["A10"]
    c.value = "深色 = 考试 · 橄榄 = 体育 · 灰色 = 课程/自由 · 浅色 = 复习任务；每格第一行是时间 + 主攻/次攻/轻任务。完整题量、保底与说明见其他页。"
    c.fill = PatternFill("solid", fgColor=PAPER)
    c.font = Font(name="Microsoft YaHei", size=8.3, color=MUTED)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    # 打印
    ws.print_area = "A1:H10"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins = PageMargins(left=0.22, right=0.22, top=0.22, bottom=0.22, header=0.1, footer=0.1)
    ws.print_options.horizontalCentered = True
    ws.oddFooter.center.text = "期末作战室 · 每天最多三件事 · 状态差就保底 · 漏了不补账"
    ws.oddFooter.center.size = 7
    ws.oddFooter.center.color = "8B7F6E"
    return ws


def build_exam_pe_sheet(wb: Workbook):
    ws = wb.create_sheet("考试与体育")
    ws.sheet_properties.tabColor = "B83B2D"
    ws.sheet_view.showGridLines = False
    widths = {"A": 11, "B": 7, "C": 14, "D": 16, "E": 7, "F": 16, "G": 16, "H": 10, "I": 38}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v
    ws.merge_cells("A1:I1")
    c = ws["A1"]
    c.value = "考试与体育 · 7 场考试 + 6 次打卡"
    c.fill = PatternFill("solid", fgColor=INK)
    c.font = Font(name="Microsoft YaHei", size=15, bold=True, color="FFFFF7EA")
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 32
    ws.merge_cells("A2:I2")
    c = ws["A2"]
    c.value = "考场与时间以学校最终通知为准；1/12 两场都在二教（118 → 218），中午只吃饭/休息，不对答案。"
    c.fill = PatternFill("solid", fgColor=PAPER)
    c.font = Font(name="Microsoft YaHei", size=9.3, color=MUTED)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 23

    ws.merge_cells("A4:I4")
    c = ws["A4"]
    c.value = "7 场考试"
    c.fill = PatternFill("solid", fgColor=VERMILION)
    c.font = Font(name="Microsoft YaHei", size=10.5, bold=True, color="FFFFF7EA")
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[4].height = 24
    headers = ["日期", "星期", "时间", "科目", "学分", "考场", "类型", "目标", "提醒"]
    for j, h in enumerate(headers, start=1):
        c = ws.cell(row=5, column=j, value=h)
        style_cell(c, INK2, "FFFFF7EA", bold=True, size=9.3, align="center")
    ws.row_dimensions[5].height = 24
    for i, e in enumerate(PLAN["exams"], start=6):
        d = date.fromisoformat(e["date"])
        vals = [
            date_cn(d),
            "周" + WEEKDAYS[d.weekday()],
            f"{e['start']}–{e['end']}",
            e["short"],
            e["credits"],
            e["room"],
            e["type"],
            e["target"],
            e["note"],
        ]
        for j, v in enumerate(vals, start=1):
            c = ws.cell(row=i, column=j, value=v)
            style_cell(c, CARD, INK, size=9.2, align="center" if j in (1, 2, 3, 5, 8) else "left")
            c.alignment = Alignment(horizontal="center" if j in (1, 2, 3, 5, 8) else "left", vertical="center", wrap_text=True, indent=0 if j in (1, 2, 3, 5, 8) else 1)
        ws.cell(row=i, column=4).fill = PatternFill("solid", fgColor=SUBJECT_FILL.get(e["subject"], NEUTRAL))
        ws.cell(row=i, column=4).font = Font(name="Microsoft YaHei", size=9.3, bold=True, color=SUBJECT_DARK.get(e["subject"], INK))
        ws.cell(row=i, column=8).font = Font(name="Microsoft YaHei", size=9.5, bold=True, color=VERMILION_DEEP)
        ws.row_dimensions[i].height = 42

    row = 14
    ws.merge_cells(f"A{row}:I{row}")
    c = ws[f"A{row}"]
    c.value = "体育 6 学时 · 每次 1.5 小时 · 1/5 前完成"
    c.fill = PatternFill("solid", fgColor=PE_DARK)
    c.font = Font(name="Microsoft YaHei", size=10.5, bold=True, color="FFFFF7EA")
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    row += 1
    pe_headers = ["序号", "日期", "星期", "时间", "打卡", "说明"]
    ws.merge_cells(start_row=row, start_column=6, end_row=row, end_column=9)
    for j, h in enumerate(pe_headers, start=1):
        c = ws.cell(row=row, column=j, value=h)
        style_cell(c, INK2, "FFFFF7EA", bold=True, size=9.3, align="center")
    ws.cell(row=row, column=6).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    row += 1
    main_pe = [p for p in PLAN["peSessions"] if not p["backup"]]
    backup_pe = [p for p in PLAN["peSessions"] if p["backup"]]
    for i, p in enumerate(main_pe, start=1):
        d = date.fromisoformat(p["date"])
        vals = [f"{i}/6", date_cn(d), "周" + WEEKDAYS[d.weekday()], p["time"], "☐", "建议 1/3 前打完 6/6；1/4–1/5 只作补卡"]
        for j, v in enumerate(vals, start=1):
            c = ws.cell(row=row, column=j, value=v)
            style_cell(c, PE_FILL, INK, size=9.4, align="center" if j != 6 else "left")
            if j == 6:
                ws.merge_cells(start_row=row, start_column=6, end_row=row, end_column=9)
                c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row].height = 26
        row += 1
    for p in backup_pe:
        d = date.fromisoformat(p["date"])
        vals = ["补", date_cn(d), "周" + WEEKDAYS[d.weekday()], p["time"], "☐", f"{p['label']}（只作补卡，不计入 6 次）"]
        for j, v in enumerate(vals, start=1):
            c = ws.cell(row=row, column=j, value=v)
            style_cell(c, GRAY_FILL, MUTED, size=9.2, align="center" if j != 6 else "left")
            if j == 6:
                ws.merge_cells(start_row=row, start_column=6, end_row=row, end_column=9)
                c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row].height = 24
        row += 1
    row += 1
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
    c = ws.cell(row=row, column=1, value="注意：网球课（周一 19:00）是课内，不算课余打卡；如果老师允许抵扣，直接划掉一次。工程实训（二）2 学分不在考试查询里：12/18 问清报告要求，有就 12/31 18:00–19:30 或 1/2 20:30–21:30 收尾。")
    c.fill = PatternFill("solid", fgColor=PAPER)
    c.font = Font(name="Microsoft YaHei", size=8.8, color=INK2)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws.row_dimensions[row].height = 42

    ws.print_area = f"A1:I{row}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins = PageMargins(left=0.25, right=0.25, top=0.25, bottom=0.25, header=0.1, footer=0.1)
    ws.print_options.horizontalCentered = True
    return ws


def build_minimum_sheet(wb: Workbook):
    ws = wb.create_sheet("每日保底")
    ws.sheet_properties.tabColor = "C4741B"
    ws.sheet_view.showGridLines = False
    widths = {"A": 11, "B": 7, "C": 34, "D": 46, "E": 7, "F": 54}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v
    ws.merge_cells("A1:F1")
    c = ws["A1"]
    c.value = "每日保底 · 状态差的时候只看这一页"
    c.fill = PatternFill("solid", fgColor=INK)
    c.font = Font(name="Microsoft YaHei", size=15, bold=True, color="FFFFF7EA")
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 32
    ws.merge_cells("A2:F2")
    c = ws["A2"]
    c.value = "保底只有 1 个 10–20 分钟动作；做了就算不断线。漏了不补账；连续两天没做，第三天只做保底重启。"
    c.fill = PatternFill("solid", fgColor=PAPER)
    c.font = Font(name="Microsoft YaHei", size=9.3, color=MUTED)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 23
    headers = ["日期", "星期", "保底（10–20 分钟）", "还有力气再做（不是保底）", "完成", "备注 / 提醒"]
    for j, h in enumerate(headers, start=1):
        c = ws.cell(row=4, column=j, value=h)
        style_cell(c, INK2, "FFFFF7EA", bold=True, size=9.3, align="center")
    ws.row_dimensions[4].height = 26
    for i, d in enumerate(PLAN["days"], start=5):
        dt = date.fromisoformat(d["date"])
        vals = [date_cn(dt), "周" + WEEKDAYS[dt.weekday()], d["minimum"], d["ifMore"], "☐", d.get("note", "")]
        for j, v in enumerate(vals, start=1):
            c = ws.cell(row=i, column=j, value=v)
            fill = CARD if i % 2 == 0 else PAPER
            style_cell(c, fill, INK, size=9.1, align="center" if j in (1, 2, 5) else "left")
            if j == 3:
                c.font = Font(name="Microsoft YaHei", size=9.3, bold=True, color=VERMILION_DEEP)
            if j == 6:
                c.font = Font(name="Microsoft YaHei", size=8.8, color=MUTED)
            c.alignment = Alignment(horizontal="center" if j in (1, 2, 5) else "left", vertical="center", wrap_text=True, indent=0 if j in (1, 2, 5) else 1)
        ws.row_dimensions[i].height = 46
    last = 4 + len(PLAN["days"])
    ws.print_area = f"A1:F{last}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins = PageMargins(left=0.25, right=0.25, top=0.25, bottom=0.25, header=0.1, footer=0.1)
    ws.print_options.horizontalCentered = True
    return ws


def build_notes_sheet(wb: Workbook):
    ws = wb.create_sheet("说明")
    ws.sheet_properties.tabColor = "6E6355"
    ws.sheet_view.showGridLines = False
    widths = {"A": 16, "B": 28, "C": 54, "D": 36}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v

    def title(row: int, text: str, fill: str = INK, color: str = "FFFFF7EA", size: float = 14):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
        c = ws.cell(row=row, column=1, value=text)
        c.fill = PatternFill("solid", fgColor=fill)
        c.font = Font(name="Microsoft YaHei", size=size, bold=True, color=color)
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row].height = 28

    def section(row: int, text: str, color: str = INK2):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
        c = ws.cell(row=row, column=1, value=text)
        c.fill = PatternFill("solid", fgColor=PAPER)
        c.font = Font(name="Microsoft YaHei", size=10.5, bold=True, color=color)
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row].height = 23

    def para(row: int, text: str, cols: int = 4, height: float = 22, color: str = INK, size: float = 9.4, fill: str = CARD):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=cols)
        c = ws.cell(row=row, column=1, value=text)
        c.fill = PatternFill("solid", fgColor=fill)
        c.font = Font(name="Microsoft YaHei", size=size, color=color)
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws.row_dimensions[row].height = height

    title(1, "期末作战室 · 怎么用这本表")
    para(2, "2026.12.17 — 2027.01.13 · 每天最多三件事 · 状态差就保底 · 大表只在周日看 · 具体以老师最后通知为准", height=22, color=MUTED, size=9.2, fill=PAPER)

    r = 4
    section(r, "① 每天怎么用")
    r += 1
    para(r, "1. 打开对应周：W1–W5 五张表，每张是一周（周一到周日）；每天只看今天这一列。", height=21)
    r += 1
    para(r, "2. 先做第一行“主攻”；“次攻 / 轻任务”可顺延。每格第一行是时间 + 角色，第二行是科目 + 内容。", height=21)
    r += 1
    para(r, "3. 状态差：翻到「每日保底」页，只做当天 1 个 10–20 分钟动作；做了就算不断线。", height=21)
    r += 1
    para(r, "4. 考试/体育看「考试与体育」；英语 Plan B 见下方。周日只花 10 分钟复盘，只改一处。", height=21)
    r += 1
    para(r, "5. 计划只排到 70%：每天最多三件、有自由夜、有保底；突发事优先占自由夜/第三件，不补账。", height=21)

    r += 2
    section(r, "② 颜色与标记")
    r += 1
    legend = [
        ("理论力学", "t", "4 学分 · 1/12 09:00 · 目标 90–93"),
        ("工程材料", "m", "4 学分 · 1/6 19:00 · 目标 92–95"),
        ("毛概", "mao", "3 学分 · 12/27 19:00 · 目标 90–92"),
        ("习概", "xi", "3 学分 · 1/9 14:00 · 平时满 · 总评 90–93"),
        ("概率论", "p", "3 学分 · 1/12 15:00 · 目标 90–93"),
        ("化学", "c", "2 学分 · 1/11 15:00 · 目标 90–93"),
        ("英语", "e", "2 学分 · 1/13 15:00 · 目标 90–92"),
    ]
    for name, code, desc in legend:
        c = ws.cell(row=r, column=1, value=name)
        style_cell(c, SUBJECT_FILL[code], SUBJECT_DARK[code], bold=True, size=9.2, align="center")
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        c2 = ws.cell(row=r, column=2, value=desc)
        style_cell(c2, CARD, INK, size=9.1, align="left")
        ws.row_dimensions[r].height = 21
        r += 1
    marks = [
        ("考试", EXAM_FILL, "FFFFF7EA", "深色 = 考试；当天有考试时表头变红"),
        ("体育", PE_FILL, "FF4D5A1F", "橄榄色 = 体育打卡（6 次）"),
        ("课程", CLASS_FILL, "FF3A332A", "灰色 = 课程/网球课"),
        ("自由", FREE_FILL, "FF6E6355", "浅灰 = 自由/休息/考后"),
    ]
    for name, fill, color, desc in marks:
        c = ws.cell(row=r, column=1, value=name)
        style_cell(c, fill, color, bold=True, size=9.2, align="center")
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        c2 = ws.cell(row=r, column=2, value=desc)
        style_cell(c2, CARD, INK2, size=9.1, align="left")
        ws.row_dimensions[r].height = 21
        r += 1

    r += 1
    section(r, "③ 每天固定节奏（不排分钟级）")
    r += 1
    rhythm = [
        ("07:20 / 08:00", "有早八 07:20 起；无早八 08:00 起。不设 6 点起床。"),
        ("08:30–11:30", "块 1：有课上课 + 课后 20 分钟闭卷回忆；无课 90–120 分钟。"),
        ("11:30–14:20", "午饭 + 午休 20–30 分钟；不刷短视频到 14:00。"),
        ("14:30–16:30", "块 2：90–120 分钟；PE 日缩到 16:15。"),
        ("16:30–18:00", "PE 打卡 / 自由 / 晚饭；不排新任务。"),
        ("19:00–21:00", "块 3：硬块或轻块；有晚课则 20:50 后再做 40 分钟轻任务。"),
        ("22:30–23:30", "写明日 3 件事 + 1 分钟闭卷回忆；23:30 前睡。"),
    ]
    for t, d in rhythm:
        c = ws.cell(row=r, column=1, value=t)
        style_cell(c, GRAY_FILL, INK2, bold=True, size=8.9, align="center")
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        c2 = ws.cell(row=r, column=2, value=d)
        style_cell(c2, CARD, INK, size=9.1, align="left")
        ws.row_dimensions[r].height = 22
        r += 1

    r += 1
    section(r, "④ 六条规则（只记这 6 条）", color=VERMILION_DEEP)
    r += 1
    rules = [
        ("一天最多三件事", "先做第一主攻；第二主攻/轻任务可顺延。做完就赢。不追加、不因为今天状态好把明天也干掉。"),
        ("到点只要求坐下 10 分钟", "锚点 09:00 / 14:30 / 19:00；先翻开第一页/第一题；10 分钟后想停就停。"),
        ("只按输出验收", "每块写 3 行：会了什么 / 还不会 / 明天先做。不记“学了几个小时”。"),
        ("允许烂一天，烂两天也能重启", "状态差就做保底：10–20 分钟，只做最小那件，做了就算不断线；漏了不补账；第三天只做保底重启。"),
        ("每周只调一次", "周日 20:00 或睡前 10 分钟复盘；只改一处。不要每天重排。"),
        ("手机离开身体，地点固定", "手机放包里/另一个房间；固定图书馆/自习室；桌面只留当前一科。"),
    ]
    for i, (t, d) in enumerate(rules, start=1):
        c = ws.cell(row=r, column=1, value=f"{i:02d}")
        style_cell(c, INK, "FFFFF7EA", bold=True, size=9.5, align="center")
        c = ws.cell(row=r, column=2, value=t)
        style_cell(c, PAPER, INK, bold=True, size=9.2, align="left")
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        c2 = ws.cell(row=r, column=3, value=d)
        style_cell(c2, CARD, INK2, size=8.9, align="left")
        ws.row_dimensions[r].height = 34
        r += 1

    r += 1
    section(r, "⑤ 英语 Plan B（最高风险项）", color=VERMILION_DEEP)
    r += 1
    para(r, "先确认：AR 40%（10% + 30%，3 篇文章、2%×15，疑似 Treenity/智慧树 15 次任务）、synthesis 30%、abstract 30%；另有全员现场汇报（下次课随堂、限时，分钟数被裁，先按 3–5 分钟准备）和“周二 12 + 姓名”。", height=42, size=9.2)
    r += 1
    para(r, "若确认 12/22（周二）12:00 前交/汇报：12/18 晚确认+选文+PPT 骨架 → 12/19 两篇 paraphrase/summary + synthesis/abstract 初稿 → 12/20 第 3 篇 + 定稿 + PPT/逐字稿 → 12/21 录音/提交 → 12/22 上午交/汇报。期间理论力学/工程材料/概率论只做保底。", height=42, size=9.2)
    r += 1
    para(r, "最低交付：3 篇 paraphrase/summary、synthesis 1 页、abstract 150–200 词、5 页 PPT + 3–5 分钟逐字稿（按老师确认时长）、Treenity 能做多少做多少。若只是“下次课汇报”，12/21 前至少把 PPT + 逐字稿搭好。", height=42, size=9.2)

    r += 2
    section(r, "⑥ 考试与隐形分")
    r += 1
    para(r, "考试：7 场，全部在二教；1/6 工程材料、1/9 习概、1/11 化学、1/12 理论力学+概率论、1/13 英语。考前一晚装包；考完不对答案。", height=32, size=9.2)
    r += 1
    para(r, "体育：6 次已排 12/19、12/20、12/22、12/29、1/1、1/3；1/3 前打完 6/6，1/4–1/5 只作补卡。工程实训（二）2 学分：12/18 问清报告；有就 12/31 18:00–19:30 或 1/2 20:30–21:30 收尾。", height=32, size=9.2)

    r += 2
    section(r, "⑦ 手机查看")
    r += 1
    para(r, "最简单：微信“文件传输助手”发 期末作战室-手机版.pdf（一页纸 + 周课表，13 页带书签）和 期末周课表.xlsx；手机直接看 PDF，xlsx 用 WPS/Excel 打开。交互看板推荐电脑；想在手机用看板：同一 Wi-Fi 下双击根目录的「手机访问.bat」，手机浏览器访问窗口里显示的网址（或见使用说明）。", height=42, size=9.2)

    r += 2
    section(r, "⑧ 边界与提醒")
    r += 1
    para(r, "所有范围、题型、考场、英语提交/汇报细节，以老师/学委最终通知为准；本表是“默认选项”，不是承诺。英语汇报分钟数待确认；概率统计（方差分析/回归）、理论力学（拉格朗日）按老师范围取舍；化学范围以老师 PPT 为准。", height=42, size=9.2)
    r += 1
    para(r, "数据源：plan.json · 生成：build_excel.py · 看板：index.html · 手册：期末复习作战手册.md · 一页纸：一页纸作战卡.pdf · 日历：期末日历.ics", height=26, size=8.6, color=MUTED, fill=PAPER)

    ws.print_area = f"A1:D{r}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins = PageMargins(left=0.3, right=0.3, top=0.3, bottom=0.3, header=0.1, footer=0.1)
    ws.print_options.horizontalCentered = True
    return ws


def main() -> None:
    wb = Workbook()
    wb.remove(wb.active)
    for week in WEEKS:
        build_week_sheet(wb, week)
    build_exam_pe_sheet(wb)
    build_minimum_sheet(wb)
    build_notes_sheet(wb)
    wb.active = 0
    # 文档属性
    wb.properties.title = "期末周课表 · 2026 秋"
    wb.properties.subject = "华中农业大学机械 2507 期末作战室"
    wb.properties.creator = "期末作战室"
    out = ROOT / "期末周课表.xlsx"
    wb.save(out)
    print(f"written: {out}")


if __name__ == "__main__":
    main()
