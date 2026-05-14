#!/usr/bin/env python3
"""Generate a lesson-plan DOCX from structured JSON and a bundled template."""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

try:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Pt
    from docx.table import _Cell
except ImportError as exc:  # pragma: no cover - depends on runtime environment
    raise SystemExit(
        "Missing dependency: python-docx. Install it with `python3 -m pip install python-docx`."
    ) from exc


SCRIPT_DIR = Path(__file__).resolve().parent
DEFAULT_TEMPLATE = SCRIPT_DIR.parent / "assets" / "表格模板.docx"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Generate 顾睿教案 Word document.")
    parser.add_argument("--input", "-i", required=True, help="Input JSON file, or '-' for stdin.")
    parser.add_argument("--output", "-o", required=True, help="Output .docx path.")
    parser.add_argument("--template", "-t", default=str(DEFAULT_TEMPLATE), help="Template .docx path.")
    return parser.parse_args()


def load_json(path: str) -> dict[str, Any]:
    if path == "-":
        raw = sys.stdin.read()
    else:
        raw = Path(path).read_text(encoding="utf-8")
    data = json.loads(raw)
    if not isinstance(data, dict):
        raise ValueError("Input JSON must be an object.")
    return data


def pick(data: dict[str, Any], *keys: str, default: Any = "") -> Any:
    for key in keys:
        if key in data and data[key] not in (None, ""):
            return data[key]
    return default


def as_list(value: Any) -> list[str]:
    if value is None:
        return []
    if isinstance(value, list):
        items: list[str] = []
        for item in value:
            items.extend(as_list(item))
        return [item for item in items if item]
    if isinstance(value, dict):
        return [f"{key}：{format_inline(val)}" for key, val in value.items() if val not in (None, "", [])]
    text = str(value).strip()
    if not text:
        return []
    parts = re.split(r"[\n；;]+", text)
    return [part.strip() for part in parts if part.strip()]


def format_inline(value: Any) -> str:
    if isinstance(value, list):
        return "；".join(str(item).strip() for item in value if str(item).strip())
    if isinstance(value, dict):
        return "；".join(f"{key}：{format_inline(val)}" for key, val in value.items())
    return str(value).strip()


def numbered(items: list[str]) -> list[str]:
    return [f"{idx}. {item}" for idx, item in enumerate(items, start=1)]


def with_label(label: str, value: Any, fallback: str = "") -> str:
    text = format_inline(value) if value not in (None, "", []) else fallback
    return f"{label}：{text}" if text else f"{label}："


def physical_cell(table: Any, row_idx: int, tc_idx: int) -> _Cell:
    tc = table._tbl.tr_lst[row_idx].tc_lst[tc_idx]
    return _Cell(tc, table)


def set_cell_lines(cell: _Cell, lines: list[str]) -> None:
    cell._tc.clear_content()
    if not lines:
        lines = [""]
    for line in lines:
        paragraph = cell.add_paragraph()
        run = paragraph.add_run(line)
        run.font.name = "宋体"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        run.font.size = Pt(10.5)


def format_goal_lines(data: dict[str, Any]) -> list[str]:
    goals = pick(data, "教学目标", "目标分解", "objectives_detail", default={})
    source_goal = pick(data, "目标", "总目标", "target", "objectives", default="")
    categories = ["科学观念", "科学思维", "探究实践", "态度责任"]
    defaults = {
        "科学观念": source_goal,
        "科学思维": "能围绕课题提出问题，并基于观察证据进行比较、分析和解释。",
        "探究实践": "能参与观察、实验、记录和交流，形成有依据的学习结论。",
        "态度责任": "保持探究兴趣，愿意联系生活实际解释科学现象。",
    }

    lines = []
    if isinstance(goals, dict):
        for idx, category in enumerate(categories, start=1):
            value = pick(goals, category, default=defaults[category])
            lines.append(f"{idx}.{category}：{format_inline(value)}")
    else:
        for idx, category in enumerate(categories, start=1):
            value = defaults[category] if idx > 1 else format_inline(goals) or defaults[category]
            lines.append(f"{idx}.{category}：{value}")
    return lines


def format_focus_lines(data: dict[str, Any]) -> list[str]:
    points = pick(data, "重难点", "重点难点", "重点与难点", default={})
    if isinstance(points, dict):
        key_point = pick(points, "重点", "教学重点", default="")
        hard_point = pick(points, "难点", "教学难点", default="")
        return [with_label("重点", key_point), with_label("难点", hard_point)]
    items = as_list(points)
    return items if items else ["重点：", "难点："]


def format_preparation(data: dict[str, Any], role: str) -> str:
    prep = pick(data, "教学准备", "准备", default={})
    if isinstance(prep, dict):
        value = pick(prep, role, f"{role}准备", default="")
    else:
        value = prep
    return with_label(role, value)


def section_data(plan: Any, name: str) -> dict[str, Any]:
    if isinstance(plan, dict):
        value = pick(plan, name, default={})
        return value if isinstance(value, dict) else {"教师活动": value}
    return {}


def section_lines(title: str, time_text: str, activities: Any) -> list[str]:
    lines = [f"{title}（预设{time_text}）"]
    activity_lines = as_list(activities)
    lines.extend(numbered(activity_lines) if activity_lines else [""])
    return lines


def fill_document(doc: Document, data: dict[str, Any]) -> None:
    table = doc.tables[0]
    textbook = pick(data, "教材", "textbook", default="")
    grade = pick(data, "年级", "grade", default="")
    lesson = pick(data, "课名", "课题", "lesson", "title", default="")

    set_cell_lines(
        physical_cell(table, 0, 1),
        [with_label("教材", textbook), with_label("年级", grade), with_label("课名", lesson)],
    )
    set_cell_lines(physical_cell(table, 0, 3), [str(pick(data, "课型", "lesson_type", default="新授课"))])
    set_cell_lines(physical_cell(table, 0, 5), [str(pick(data, "课时", "periods", default="1课时"))])

    set_cell_lines(physical_cell(table, 1, 1), format_goal_lines(data))
    set_cell_lines(physical_cell(table, 2, 1), format_focus_lines(data))
    set_cell_lines(physical_cell(table, 3, 1), [format_preparation(data, "教师")])
    set_cell_lines(physical_cell(table, 4, 1), [format_preparation(data, "学生")])

    plan = pick(data, "课堂教学设计", "教学过程", "流程", default={})
    sections = [
        ("聚焦", "一、聚焦", "5分钟", 6),
        ("探索", "二、探索", "20分钟", 7),
        ("整理小结", "三、整理小结", "5分钟", 8),
        ("拓展", "四、拓展", "5分钟", 9),
    ]
    for key, title, default_time, row_idx in sections:
        section = section_data(plan, key)
        time_text = str(pick(section, "时间", "预设时间", default=default_time))
        teacher = pick(section, "教师活动", "教师", default="")
        student = pick(section, "学生活动", "学生", default="")
        second = pick(section, "二次备课", default="")
        set_cell_lines(physical_cell(table, row_idx, 1), section_lines(title, time_text, teacher))
        set_cell_lines(physical_cell(table, row_idx, 2), as_list(student))
        set_cell_lines(physical_cell(table, row_idx, 3), as_list(second))

    set_cell_lines(physical_cell(table, 10, 1), as_list(pick(data, "板书设计", "板书", default="")))
    set_cell_lines(physical_cell(table, 11, 1), as_list(pick(data, "作业布置", "作业", default="")))
    reflection = pick(data, "教学反思", "反思", default="课后根据课堂生成情况补充。")
    set_cell_lines(physical_cell(table, 12, 1), as_list(reflection))


def main() -> int:
    args = parse_args()
    template = Path(args.template).expanduser().resolve()
    output = Path(args.output).expanduser().resolve()
    if not template.exists():
        raise FileNotFoundError(f"Template not found: {template}")
    if output.suffix.lower() != ".docx":
        output = output.with_suffix(".docx")
    output.parent.mkdir(parents=True, exist_ok=True)

    data = load_json(args.input)
    doc = Document(str(template))
    fill_document(doc, data)
    doc.save(str(output))
    print(output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
