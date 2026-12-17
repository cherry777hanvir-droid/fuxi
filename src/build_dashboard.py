#!/usr/bin/env python3
"""把 plan.json 内嵌进 index.html（期末作战室看板构建脚本）。

设计：
- index.html 本身就是完整的页面源码（样式、交互、文案都在里面），可直接双击打开；
- 本脚本只做一件事：把最新的 plan.json 写进 index.html 中的
  /*__PLAN_DATA_START__*/ ... /*__PLAN_DATA_END__*/ 数据块；
- 不读取网络、不改 plan.json、不写别的文件；
- 可重复运行（幂等）；plan.json 未变化时不重写 index.html；
- 支持 --check：只检查内嵌数据是否与 plan.json 一致（不一致返回退出码 1）。

用法：
    python src/build_dashboard.py            # 重新内嵌数据
    python src/build_dashboard.py --check    # 只检查是否最新
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
from datetime import date
from pathlib import Path

START_MARK = "/*__PLAN_DATA_START__*/"
END_MARK = "/*__PLAN_DATA_END__*/"
BLOCK_RE = re.compile(re.escape(START_MARK) + r".*?" + re.escape(END_MARK), re.S)
DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
VALID_ROLES = {"main", "second", "light"}


def eprint(*args: object) -> None:
    print(*args, file=sys.stderr)


def parse_ymd(value: str) -> date | None:
    if not isinstance(value, str) or not DATE_RE.match(value):
        return None
    try:
        return date.fromisoformat(value)
    except ValueError:
        return None


def validate(plan: object) -> tuple[list[str], list[str], dict[str, object]]:
    """返回 (errors, warnings, stats)。errors 非空时不写入。"""
    errors: list[str] = []
    warnings: list[str] = []

    if not isinstance(plan, dict):
        return ["plan.json 顶层不是对象"], warnings, {}

    for key in ("meta", "subjects", "exams", "peSessions", "phases", "rules", "days", "examKit", "examTips"):
        if key not in plan:
            errors.append(f"缺少顶层字段：{key}")
    if errors:
        return errors, warnings, {}

    meta = plan["meta"] if isinstance(plan["meta"], dict) else {}
    start_s = meta.get("start", "")
    end_s = meta.get("end", "")
    start_d = parse_ymd(start_s)
    end_d = parse_ymd(end_s)
    if start_d is None or end_d is None:
        errors.append("meta.start / meta.end 不是合法的 YYYY-MM-DD")
    elif start_d > end_d:
        errors.append("meta.start 晚于 meta.end")

    days = plan["days"] if isinstance(plan["days"], list) else []
    if not days:
        errors.append("days 为空")
    subjects = plan["subjects"] if isinstance(plan["subjects"], list) else []
    exams = plan["exams"] if isinstance(plan["exams"], list) else []
    pe_sessions = plan["peSessions"] if isinstance(plan["peSessions"], list) else []

    subject_codes = {s.get("code") for s in subjects if isinstance(s, dict)}
    exam_ids = {e.get("id") for e in exams if isinstance(e, dict)}
    pe_ids = {p.get("id") for p in pe_sessions if isinstance(p, dict)}
    # 日期与天数
    day_dates: list[str] = []
    for i, d in enumerate(days):
        if not isinstance(d, dict):
            errors.append(f"days[{i}] 不是对象")
            continue
        ds = d.get("date", "")
        if parse_ymd(ds) is None:
            errors.append(f"days[{i}].date 非法：{ds!r}")
        else:
            day_dates.append(ds)
        if not d.get("minimum"):
            warnings.append(f"{ds} 没有 minimum（保底文案会走兜底）")
        if not d.get("ifMore"):
            warnings.append(f"{ds} 没有 ifMore（Today 不显示“还有力气再做”）")
        micro = d.get("micro") if isinstance(d.get("micro"), list) else []
        if len(micro) != 1:
            warnings.append(f"{ds} 的 micro 有 {len(micro)} 条（设计要求只保留 1 条）")
        if not d.get("label"):
            warnings.append(f"{ds} 没有 label")
        tasks = d.get("tasks") if isinstance(d.get("tasks"), list) else []
        if len(tasks) > 3:
            warnings.append(f"{ds} 有 {len(tasks)} 个任务，看板「今天」只展示前 3 个（全表仍显示全部）")
        for t in tasks:
            if not isinstance(t, dict):
                errors.append(f"{ds} 存在非对象任务")
                continue
            tid = t.get("id")
            if not tid:
                errors.append(f"{ds} 有任务缺少 id")
            if not t.get("title"):
                errors.append(f"{ds}:{tid} 缺少 title")
            if t.get("subject") not in subject_codes and t.get("subject") != "setup":
                errors.append(f"{ds}:{tid} 未知科目 {t.get('subject')!r}")
            if t.get("role") not in VALID_ROLES:
                warnings.append(f"{ds}:{tid} 未知角色 {t.get('role')!r}（会以普通标签显示）")
            if not t.get("time"):
                warnings.append(f"{ds}:{tid} 没有 time（显示“时间自定”）")
        for eid in d.get("examIds") or []:
            if eid not in exam_ids:
                errors.append(f"{ds}.examIds 引用了不存在的考试 {eid!r}")
        pe_id = d.get("peId")
        if pe_id and pe_id not in pe_ids:
            errors.append(f"{ds}.peId 引用了不存在的体育场次 {pe_id!r}")
        for ev in d.get("events") or []:
            if not isinstance(ev, dict) or not ev.get("title"):
                warnings.append(f"{ds} 有事件缺少 title")

    if len(day_dates) != len(set(day_dates)):
        errors.append("days 中存在重复日期")
    if day_dates and day_dates != sorted(day_dates):
        warnings.append("days 没有按日期升序（看板会自行排序）")
    if start_d and end_d:
        expected = (end_d - start_d).days + 1
        if len(days) != expected:
            warnings.append(f"日期范围应有 {expected} 天，plan.days 实际 {len(days)} 天")
        if day_dates:
            if day_dates[0] != start_s:
                warnings.append(f"第一天 {day_dates[0]} 与 meta.start {start_s} 不一致")
            if day_dates[-1] != end_s:
                warnings.append(f"最后一天 {day_dates[-1]} 与 meta.end {end_s} 不一致")

    # 考试
    for i, e in enumerate(exams):
        if not isinstance(e, dict):
            errors.append(f"exams[{i}] 不是对象")
            continue
        if not e.get("id"):
            errors.append(f"exams[{i}] 缺少 id")
        if not e.get("name"):
            errors.append(f"exams[{i}] 缺少 name")
        if parse_ymd(e.get("date", "")) is None:
            errors.append(f"exams[{i}] 日期非法：{e.get('date')!r}")
        if e.get("subject") not in subject_codes:
            errors.append(f"exams[{i}] 未知科目 {e.get('subject')!r}")
        for field in ("start", "end", "room", "type", "target", "note"):
            if not e.get(field):
                warnings.append(f"考试 {e.get('id', i)} 缺少 {field}（看板会显示占位）")
    for i, p in enumerate(pe_sessions):
        if not isinstance(p, dict):
            errors.append(f"peSessions[{i}] 不是对象")
            continue
        if parse_ymd(p.get("date", "")) is None:
            errors.append(f"peSessions[{i}] 日期非法")
        if not p.get("id"):
            errors.append(f"peSessions[{i}] 缺少 id")

    # 其它长度
    if len(plan.get("phases", [])) != 4:
        warnings.append(f"phases 数量为 {len(plan.get('phases', []))}（看板按数据渲染，不写死 4 个）")
    if len(plan.get("rules", [])) != 6:
        warnings.append(f"rules 数量为 {len(plan.get('rules', []))}（要求 6 条）")
    if not plan.get("englishAlert"):
        warnings.append("缺少 englishAlert（方法页英语提醒会缺省）")
    if not plan.get("practiceNote"):
        warnings.append("缺少 practiceNote（方法页隐形学分提醒会缺省）")
    if len(plan.get("examKit", [])) == 0:
        warnings.append("examKit 为空")

    plan_b = plan.get("englishPlanB")
    if not isinstance(plan_b, dict):
        errors.append("缺少 englishPlanB（英语 Plan B 卡片）")
    else:
        if not plan_b.get("title"):
            errors.append("englishPlanB 缺少 title")
        steps = plan_b.get("steps")
        if not isinstance(steps, list) or not steps:
            errors.append("englishPlanB.steps 为空")
        else:
            for i, step in enumerate(steps):
                if not isinstance(step, dict) or not step.get("when") or not step.get("do"):
                    errors.append(f"englishPlanB.steps[{i}] 缺少 when 或 do")
        if not isinstance(plan_b.get("minDeliverables"), list) or not plan_b.get("minDeliverables"):
            warnings.append("englishPlanB.minDeliverables 为空")
        for key in ("trigger", "after"):
            if not plan_b.get(key):
                warnings.append(f"englishPlanB 缺少 {key}")

    pe_main = [p for p in pe_sessions if isinstance(p, dict) and not p.get("backup")]
    pe_backup = [p for p in pe_sessions if isinstance(p, dict) and p.get("backup")]
    pe_main_sorted = sorted(pe_main, key=lambda p: (p.get("date", ""), p.get("time", "")))
    if [p.get("id") for p in pe_main] != [p.get("id") for p in pe_main_sorted]:
        warnings.append("peSessions 主打卡未按日期排序（看板会按日期排序展示）")
    stats: dict[str, object] = {
        "days": len(days),
        "exams": len(exams),
        "subjects": len(subjects),
        "rules": len(plan.get("rules", [])),
        "phases": len(plan.get("phases", [])),
        "pe_main": len(pe_main),
        "pe_backup": len(pe_backup),
        "pe_dates": [p.get("date") for p in pe_main_sorted],
        "planb_steps": len(plan_b.get("steps", [])) if isinstance(plan_b, dict) else 0,
        "ifmore_days": sum(1 for d in days if isinstance(d, dict) and d.get("ifMore")),
        "start": start_s,
        "end": end_s,
        "major_subjects": [s.get("short") or s.get("name") for s in subjects if isinstance(s, dict) and s.get("credits") == 4],
        "non_time_tasks": [
            f"{d.get('date')}:{t.get('id')}={t.get('time')}"
            for d in days
            if isinstance(d, dict)
            for t in (d.get("tasks") or [])
            if isinstance(t, dict) and t.get("time") and not re.match(r"^\d{2}:\d{2}–\d{2}:\d{2}$", str(t.get("time")))
        ],
    }
    return errors, warnings, stats


def js_literal(plan: dict) -> str:
    """把 plan 序列化成可安全放入 <script> 的 JS 对象字面量。

    - ensure_ascii=False 保留中文，便于阅读与 diff；
    - 把 < 转成 \\u003c，避免出现 </script> / <!-- 等 HTML 解析歧义；
    - 转义 U+2028 / U+2029，兼容旧 JS 解析器。
    """
    text = json.dumps(plan, ensure_ascii=False, separators=(",", ":"))
    text = text.replace("<", "\\u003c")
    text = text.replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")
    return text


def build_block(plan: dict) -> str:
    return f"{START_MARK}\nwindow.__PLAN__ = {js_literal(plan)};\n{END_MARK}"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="把 plan.json 内嵌进期末作战室 index.html")
    parser.add_argument("--root", default=None, help="项目目录（默认：本脚本上一级目录）")
    parser.add_argument("--check", action="store_true", help="只检查 index.html 内嵌数据是否与 plan.json 一致")
    parser.add_argument("--quiet", action="store_true", help="减少输出")
    args = parser.parse_args(argv)

    root = Path(args.root).resolve() if args.root else Path(__file__).resolve().parent.parent
    plan_path = root / "plan.json"
    html_path = root / "index.html"

    if not plan_path.is_file():
        eprint(f"[错误] 找不到 {plan_path}")
        return 2
    if not html_path.is_file():
        eprint(f"[错误] 找不到 {html_path}")
        return 2

    try:
        plan = json.loads(plan_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        eprint(f"[错误] plan.json 不是合法 JSON：{exc}")
        return 2

    errors, warnings, stats = validate(plan)
    for w in warnings:
        eprint(f"[提醒] {w}")
    if errors:
        for e in errors:
            eprint(f"[错误] {e}")
        eprint(f"[失败] plan.json 有 {len(errors)} 处结构性错误，未写入 index.html。")
        return 1

    html = html_path.read_text(encoding="utf-8")
    matches = BLOCK_RE.findall(html)
    if len(matches) != 1:
        eprint(f"[错误] index.html 里应恰好有 1 个数据块标记（实际 {len(matches)} 个）：{START_MARK} ... {END_MARK}")
        return 2

    new_block = build_block(plan)
    current_block = matches[0]
    fresh = current_block == new_block

    if args.check:
        if fresh:
            print(f"[最新] index.html 内嵌数据与 plan.json 一致（{stats['days']} 天 / {stats['exams']} 场考试 / {stats['pe_main']} 次体育）。")
            return 0
        print("[过期] index.html 内嵌数据与 plan.json 不一致；请运行：python src/build_dashboard.py")
        return 1

    if not args.quiet:
        print("期末作战室 · 数据内嵌")
        print(f"  日期范围：{stats['start']} — {stats['end']}（{stats['days']} 天）")
        print(f"  考试：{stats['exams']} 场；科目：{stats['subjects']} 门（4 学分：{'、'.join(stats['major_subjects']) or '无'}）")
        print(f"  体育：{stats['pe_main']} 次打卡 + {stats['pe_backup']} 个补卡窗口；规则 {stats['rules']} 条；阶段 {stats['phases']} 个")
        print(f"  体育日期（按日期排序）：{'、'.join(stats['pe_dates'])}")
        print(f"  英语 Plan B：{stats['planb_steps']} 步；「还有力气再做」：{stats['ifmore_days']}/{stats['days']} 天")
        if stats["non_time_tasks"]:
            print(f"  非 HH:MM 时间字段（按原样展示，不参与时间轴计算）：{'；'.join(stats['non_time_tasks'])}")

    if fresh:
        if not args.quiet:
            print("  内嵌数据已是最新，index.html 未改动。")
        return 0

    new_html = BLOCK_RE.sub(lambda _m: new_block, html, count=1)
    tmp_path = html_path.with_name(html_path.name + ".tmp")
    try:
        tmp_path.write_text(new_html, encoding="utf-8", newline="\n")
        os.replace(tmp_path, html_path)
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass

    if not args.quiet:
        print(f"  已写入 {html_path.name}（{html_path.stat().st_size / 1024:.1f} KB）。可直接双击打开。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
