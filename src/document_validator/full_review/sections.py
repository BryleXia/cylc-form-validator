"""按章节标题/锚点定位 8学时、谈心谈话、发展对象、空白栏。

本版内部使用 TableGrid + FieldLocator：
- 章节标题按“整行宽 cell”找，不再全表首个子串；
- 8 学时限列标题行（允许标题和列标题之间夹空行）；
- 谈心谈话按整行宽块，占位块不计入次数；
- 发展对象/支部决议/分团委确认按作用域 + 标签形状找。
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date
from typing import Any, Iterable

from docx import Document

from document_validator.core import find_cell_by_label, parse_date_full, safe_get_cell
from document_validator.full_review.anchor_map import default_template_map
from document_validator.full_review.locator import (
    FieldLocator,
    SectionRange,
    extract_table_rows,
    find_column_header,
    find_sections,
    full_width_blocks,
)
from document_validator.full_review.tablegrid import (
    Cell,
    TableGrid,
    TableSelection,
    select_form_table,
)

SECTION_HEADERS = {
    "positive": "入团积极分子确认及培养",
    "eight_hours": "8学时团前教育情况",
    "talks": "谈心谈话情况",
    "development": "发展对象确立意见",
}

EIGHT_HOUR_COLUMNS = ("时间", "地点", "内容", "学时", "证明人")

PLACEHOLDER_PATTERNS = [
    r"负责人签章[：:]\s*年\s*月\s*日",
    r"分团委书记签名[：:]\s*[（(]手写签字[）)]\s*年\s*月\s*日",
    r"支部书记签名[：:]\s*[（(]手写签字[）)]\s*年\s*月\s*日",
    r"支部书记签名[：:]\s*年\s*月\s*日",
    r"谈话人签字[：:]\s*[（(]必须要手写签字[）)]\s*年\s*月\s*日",
    r"谈话人签字[：:]\s*[（(]手写签字[）)]\s*年\s*月\s*日",
    r"谈话人[：:]\s*年\s*月\s*日",
    r"分团委书记签名[：:]\s*年\s*月\s*日",
    r"负责人签章[：:]\s*",
    r"分团委书记签名[：:]\s*",
    r"支部书记签名[：:]\s*",
    r"谈话人签字[：:]\s*",
    r"谈话人[：:]\s*",
]


def normalize(text: Any) -> str:
    if text is None:
        return ""
    return re.sub(r"\s+", "", str(text).replace("　", " "))


def unique_row_texts(table: Any, row_idx: int) -> list[str]:
    if row_idx < 0 or row_idx >= len(table.rows):
        return []
    values: list[str] = []
    for cell in table.rows[row_idx].cells:
        text = cell.text.strip()
        if text and text not in values:
            values.append(text)
    return values


def row_text(table: Any, row_idx: int) -> str:
    return "\n".join(unique_row_texts(table, row_idx))


def find_row(table: Any, label: str, exact: bool = False) -> int | None:
    target = normalize(label)
    for row_idx in range(len(table.rows)):
        for text in unique_row_texts(table, row_idx):
            norm = normalize(text)
            if (norm == target) if exact else (target in norm):
                return row_idx
    return None


def value_in_row(table: Any, row_idx: int, label: str) -> str:
    return find_cell_by_label(table, [label], search_rows=[row_idx]) or ""


@dataclass
class EightHourEntry:
    row: int
    date_text: str
    place: str
    content: str
    hours_text: str
    witness: str

    @property
    def raw(self) -> str:
        return " | ".join([self.date_text, self.place, self.content, self.hours_text, self.witness])


@dataclass
class TalkEntry:
    row: int
    text: str
    talker_name: str
    date_text: str
    date: date | None
    content: str
    signature_label: str = ""
    is_placeholder: bool = False


@dataclass
class SignatureInfo:
    name: str
    date_text: str
    date: date | None


@dataclass
class SectionLayout:
    table: Any
    grid: TableGrid | None = None
    selection: TableSelection | None = None
    header_rows: dict[str, int] = field(default_factory=dict)
    section_ranges: dict[str, SectionRange] = field(default_factory=dict)
    missing_sections: list[str] = field(default_factory=list)
    eight_hours: list[EightHourEntry] = field(default_factory=list)
    talks: list[TalkEntry] = field(default_factory=list)
    development_rows: dict[str, int] = field(default_factory=dict)
    confirmation_row: int | None = None
    branch_resolution_row: int | None = None
    development_text: str = ""
    confirmation_text: str = ""
    branch_resolution_text: str = ""
    fentuan_review_text: str = ""
    xiaotuan_review_text: str = ""

    @property
    def layout_ok(self) -> bool:
        return not self.missing_sections and bool(self.header_rows)


def parse_hours(text: str) -> float | None:
    if not text:
        return None
    m = re.search(r"(\d+(?:\.\d+)?)", text.replace("．", ".").replace("。", "."))
    if not m:
        return None
    try:
        return float(m.group(1))
    except ValueError:
        return None


def _last_date(text: str) -> tuple[date | None, str]:
    """返回文本中最后一个日期及其原文。"""
    if not text:
        return None, ""
    matches = list(re.finditer(r"\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日", text))
    if not matches:
        matches = list(re.finditer(r"\d{4}[-/.]\d{1,2}[-/.]\d{1,2}", text))
    if not matches:
        return None, ""
    raw = matches[-1].group(0)
    parsed = parse_date_full(raw)
    return (parsed.date() if parsed else None), raw


_SIGNATURE_LABELS = ("谈话人：", "谈话人:", "签字：", "签字:")


def _last_signature(text: str) -> tuple[int, int, str] | None:
    matches: list[tuple[int, int, str]] = []
    for label in _SIGNATURE_LABELS:
        for m in re.finditer(re.escape(label), text):
            matches.append((m.start(), m.end(), label))
    if not matches:
        return None
    return max(matches, key=lambda item: item[0])


def _placeholder_signature(rest: str) -> bool:
    cleaned = re.sub(r"^(?:日期|签字)\s*[：:]\s*", "", (rest or "").strip())
    return bool(re.fullmatch(r"\s*年\s*月\s*日\s*", cleaned))


def parse_talk_entry(text: str, row: int) -> TalkEntry:
    """解析一个谈心谈话块。

    - 签名区只认“谈话人：”或“签字：”；日期只从签名区取，避免把正文日期当签名日期。
    - “谈话人：/年 月 日”这类占位块标记 is_placeholder，不计入谈话次数。
    """
    clean = (text or "").strip()
    signature = _last_signature(clean)
    talker_name = ""
    date_text = ""
    parsed_date = None
    content = clean
    signature_label = ""

    if signature is not None:
        start, end, signature_label = signature
        content = clean[:start].strip()
        rest = clean[end:].strip()
        if _placeholder_signature(rest):
            return TalkEntry(
                row=row,
                text=clean,
                talker_name="",
                date_text="",
                date=None,
                content=content,
                signature_label=signature_label,
                is_placeholder=not content,
            )
        parsed_date, date_text = _last_date(rest)
        if date_text:
            rest = rest.replace(date_text, "", 1)
        name_part = re.split(r"[\n\r]", rest, maxsplit=1)[0]
        name_part = re.sub(r"^(?:日期|签字)\s*[：:]\s*", "", name_part)
        talker_name = name_part.strip(" \t：:　")
        if not date_text:
            # 有签名标签但签名区没有日期：不再从正文兜底，交给检查报“日期缺失”
            parsed_date = None
    else:
        parsed_date, date_text = _last_date(clean)

    is_placeholder = not content and not date_text and not talker_name
    return TalkEntry(
        row=row,
        text=clean,
        talker_name=talker_name,
        date_text=date_text,
        date=parsed_date,
        content=content,
        signature_label=signature_label,
        is_placeholder=is_placeholder,
    )


def parse_signature_info(text: str, label: str) -> SignatureInfo:
    """解析“标签：姓名 年月日”；姓名留空、日期打印是正常状态。"""
    if not text:
        return SignatureInfo("", "", None)
    matches = list(re.finditer(re.escape(label), text))
    rest = text[matches[-1].end():] if matches else ""
    rest = rest.replace("（手写签字）", "").replace("(手写签字)", "")
    rest = rest.replace("（必须要手写签字）", "").replace("(必须要手写签字)", "")
    rest = rest.lstrip("：: \t\r\n　")
    if re.fullmatch(r"\s*年\s*月\s*日\s*", rest):
        return SignatureInfo("", "", None)
    parsed_date, date_text = _last_date(rest)
    if date_text:
        rest = rest.replace(date_text, "", 1)
    rest = re.sub(r"^(?:日期|签字)\s*[：:]\s*", "", rest)
    name = re.sub(r"[\s：:　]+", "", rest)
    return SignatureInfo(name=name, date_text=date_text, date=parsed_date)


def is_blank_template_text(text: str) -> bool:
    """去掉模板占位符后是否为空；用于院团委/校团委必须留空的栏。"""
    if not text:
        return True
    remaining = text
    for pattern in PLACEHOLDER_PATTERNS:
        remaining = re.sub(pattern, "", remaining)
    return normalize(remaining) == ""


# ---------------------------------------------------------------------------
# 定位（TableGrid 版）
# ---------------------------------------------------------------------------

def _eight_hour_entries(locator: FieldLocator, layout: SectionLayout) -> list[EightHourEntry]:
    spec = locator.template.sections.get("eight_hours")
    if spec is None:
        return []
    header = locator.column_header("eight_hours")
    if header is None:
        layout.missing_sections.append("8学时团前教育情况的列标题")
        return []
    rows = extract_table_rows(
        locator.grid,
        header,
        locator.section("eight_hours").end,
        spec.columns,
    )
    result: list[EightHourEntry] = []
    for raw in rows:
        values = raw.values
        result.append(
            EightHourEntry(
                row=raw.row,
                date_text=values.get("时间", ""),
                place=values.get("地点", ""),
                content=values.get("内容", ""),
                hours_text=values.get("学时", ""),
                witness=values.get("证明人", ""),
            )
        )
    return result


def _talk_entries(locator: FieldLocator) -> list[TalkEntry]:
    talks: list[TalkEntry] = []
    for cell in full_width_blocks(locator.grid, locator.section("talks")):
        entry = parse_talk_entry(cell.text, cell.row)
        if entry.is_placeholder:
            continue
        talks.append(entry)
    return talks


def _development(locator: FieldLocator, layout: SectionLayout) -> None:
    for label, key in (
        ("团支部推荐理由", "development_reason"),
        ("分团委审核意见", "development_fentuan"),
        ("校团委意见", "development_xiaotuan"),
    ):
        result = locator.field(key)
        if result.anchor is not None:
            layout.development_rows[label] = result.anchor.row
        if result.status in ("anchor_missing", "ambiguous"):
            layout.missing_sections.append(label)
        if key == "development_reason":
            layout.development_text = result.text
        elif key == "development_fentuan":
            layout.fentuan_review_text = result.text
        else:
            layout.xiaotuan_review_text = result.text


def _branch_and_confirmation(locator: FieldLocator, layout: SectionLayout) -> None:
    branch = locator.field("branch_resolution")
    if branch.anchor is not None:
        layout.branch_resolution_row = branch.anchor.row
    if branch.status in ("anchor_missing", "ambiguous"):
        layout.missing_sections.append("支部决议")
    layout.branch_resolution_text = branch.text

    confirmation = locator.field("confirmation")
    if confirmation.anchor is not None:
        layout.confirmation_row = confirmation.anchor.row
    if confirmation.status in ("anchor_missing", "ambiguous"):
        layout.missing_sections.append("分团委审核确认为入团积极分子")
    layout.confirmation_text = confirmation.text


def locate_sections(doc: Document, template=None) -> SectionLayout:
    template = template or default_template_map()
    all_headers = [alias for spec in template.sections.values() for alias in spec.aliases]
    selection = select_form_table(doc, all_headers)
    if selection is None:
        return SectionLayout(table=None, missing_sections=list(SECTION_HEADERS.values()))

    grid = selection.grid
    locator = FieldLocator(grid, template)
    layout = SectionLayout(
        table=grid.table,
        grid=grid,
        selection=selection,
        section_ranges=locator.index.sections,
    )
    if selection.ambiguous:
        layout.missing_sections.append("多个候选表单表格（需人工确认）")

    for key, spec in template.sections.items():
        section = locator.section(key)
        if section.header is None:
            layout.missing_sections.append(spec.aliases[0] if spec.aliases else key)
        else:
            layout.header_rows[key] = section.header.row

    layout.eight_hours = _eight_hour_entries(locator, layout)
    layout.talks = _talk_entries(locator)
    _development(locator, layout)
    _branch_and_confirmation(locator, layout)

    layout.missing_sections = list(dict.fromkeys(layout.missing_sections))
    return layout
