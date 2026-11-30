"""15 人名单读取与姓名/班级/年级匹配。"""

from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import load_workbook

from document_validator.core import parse_date_full, parse_date_year_month


@dataclass
class RosterEntry:
    index: int
    class_name: str
    name: str
    grade_text: str
    active_date: date | None
    defense_order: str = ""
    can_attend: str = ""
    grade_year: int | None = None

    @property
    def display_class(self) -> str:
        return self.class_name.strip() or self.grade_text.strip()


def normalize_name(text: str | None) -> str:
    if not text:
        return ""
    return re.sub(r"\s+", "", str(text).replace("　", " "))


def _cell(row: tuple, index: int, default: str = "") -> str:
    if index < 0 or index >= len(row):
        return default
    value = row[index]
    return "" if value is None else str(value).strip()


def _find_columns(header: tuple) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for i, value in enumerate(header):
        text = normalize_name(value)
        if "序号" in text:
            mapping.setdefault("index", i)
        elif "班级" in text:
            mapping.setdefault("class", i)
        elif text == "姓名" or "姓名" in text:
            mapping.setdefault("name", i)
        elif "年级" in text:
            mapping.setdefault("grade", i)
        elif "成为" in text and "积极分子" in text:
            mapping.setdefault("active", i)
        elif "答辩顺序" in text:
            mapping.setdefault("defense", i)
        elif "能否到现场" in text or "到现场" in text:
            mapping.setdefault("attend", i)
    return mapping


def parse_active_date(value: object) -> date | None:
    """解析 Excel 日期序列号 / datetime / 字符串。"""
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)):
        # Excel 1900 日期系统（含 1900-02-29 兼容偏移）
        return date(1899, 12, 30) + timedelta(days=int(value))
    text = str(value).strip()
    if not text:
        return None
    # 纯数字字符串也按序列号处理
    if re.fullmatch(r"\d{5}(?:\.0+)?", text):
        return date(1899, 12, 30) + timedelta(days=int(float(text)))
    parsed = parse_date_full(text) or parse_date_year_month(text)
    if parsed:
        return parsed.date()
    return None


def parse_grade_year(grade_text: str, class_name: str) -> int | None:
    """从年级/班级解析 4 位入学年份。"""
    text = grade_text or ""
    cls = class_name or ""
    # 2025级 / 2025 / 24俄语语言文学
    m = re.search(r"(20\d{2})\s*级", text) or re.search(r"(20\d{2})", text)
    if m:
        return int(m.group(1))
    m = re.search(r"(?<!\d)(\d{2})\s*级", text)
    if m:
        yy = int(m.group(1))
        return 2000 + yy if 20 <= yy <= 40 else None
    # 法语253 -> 2025；德语232 -> 2023；葡语231 -> 2023
    m = re.search(r"(\d{3})", cls)
    if m:
        yy = int(m.group(1)[:2])
        return 2000 + yy if 20 <= yy <= 40 else None
    # 24俄语学硕 / 25俄语学硕
    m = re.search(r"^(\d{2})", cls)
    if m:
        yy = int(m.group(1))
        return 2000 + yy if 20 <= yy <= 40 else None
    return None


def load_roster(path: str | Path) -> list[RosterEntry]:
    """读取名单第一个工作表；返回按序号排序的条目。"""
    wb = load_workbook(Path(path), read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    if not rows:
        return []
    columns = _find_columns(rows[0])
    entries: list[RosterEntry] = []
    for row in rows[1:]:
        if not row:
            continue
        name = _cell(row, columns.get("name", -1))
        if not name:
            continue
        class_name = _cell(row, columns.get("class", -1))
        grade_text = _cell(row, columns.get("grade", -1))
        index_text = _cell(row, columns.get("index", -1))
        try:
            index = int(float(index_text)) if index_text else len(entries) + 1
        except ValueError:
            index = len(entries) + 1
        entries.append(
            RosterEntry(
                index=index,
                class_name=class_name,
                name=name,
                grade_text=grade_text,
                active_date=parse_active_date(row[columns["active"]]) if "active" in columns else None,
                defense_order=_cell(row, columns.get("defense", -1)),
                can_attend=_cell(row, columns.get("attend", -1)),
                grade_year=parse_grade_year(grade_text, class_name),
            )
        )
    entries.sort(key=lambda e: e.index)
    return entries


def find_entry(entries: list[RosterEntry], name: str | None) -> RosterEntry | None:
    target = normalize_name(name)
    if not target:
        return None
    for entry in entries:
        if normalize_name(entry.name) == target:
            return entry
    return None


def class_token(entry: RosterEntry) -> str:
    """用于团支部/文件名匹配的班级关键词。"""
    return entry.class_name.strip().replace(" ", "").replace("　", "")
