"""核心工具函数：文档加载、单元格读取、日期解析、文本规范化。"""

from __future__ import annotations

import calendar
import re
from datetime import datetime
from pathlib import Path
from typing import Iterable, Optional

from docx import Document
from docx.table import Table


# ---------------------------------------------------------------------------
# 文档加载
# ---------------------------------------------------------------------------

def safe_load_docx(path: str | Path) -> Optional[Document]:
    """安全加载 .docx 文档，失败时返回 None 并打印友好错误。"""
    path = Path(path)
    if not path.exists():
        print(f"❌ 文件不存在: {path}")
        return None
    if not path.suffix.lower() == ".docx":
        print(f"⚠️  不支持的文件格式（仅支持 .docx）: {path}")
        return None
    try:
        return Document(str(path))
    except Exception as exc:  # noqa: BLE001
        print(f"❌ 无法读取文档 {path}: {exc}")
        return None


# ---------------------------------------------------------------------------
# 单元格读取
# ---------------------------------------------------------------------------

def safe_get_cell(table: Table, row: int, col: int) -> str:
    """安全读取表格单元格文本，越界或异常时返回空字符串。"""
    try:
        if row < 0 or row >= len(table.rows):
            return ""
        if col < 0 or col >= len(table.rows[row].cells):
            return ""
        return table.rows[row].cells[col].text.strip()
    except Exception:  # noqa: BLE001
        return ""


_SEPARATOR_CHARS = "：: 　\t\r\n"


def _normalize_label_text(text: str) -> str:
    """去掉标签文本中的空白，便于精确匹配（如 '何时提出\\n入团申请'）。"""
    return re.sub(r"\s+", "", text)


def _strip_label_prefix(text: str, keywords: Iterable[str]) -> str | None:
    """尝试从文本开头去掉标签和分隔符。

    返回：
    - 非空字符串：找到“标签：值”形式，返回去掉标签后的值
    - 空字符串：整个单元格就是标签（如“民族”）
    - None：不是以标签开头，原文本更像一个普通值
    """
    stripped = text.strip()
    ordered_keywords = sorted(
        {kw.strip() for kw in keywords if kw and kw.strip()},
        key=len,
        reverse=True,
    )

    # 先按原始文本匹配，保留值本身的空白
    for keyword in ordered_keywords:
        if stripped.startswith(keyword):
            rest = stripped[len(keyword):]
            if not rest:
                return ""
            if rest[0] in _SEPARATOR_CHARS:
                return rest.lstrip(_SEPARATOR_CHARS).strip()

    # 再忽略空白匹配，兼容标签里混入空格/换行的情况
    normalized_text = _normalize_label_text(stripped)
    for keyword in ordered_keywords:
        normalized_keyword = _normalize_label_text(keyword)
        if not normalized_keyword:
            continue
        if normalized_text.startswith(normalized_keyword):
            rest = normalized_text[len(normalized_keyword):]
            if not rest:
                return ""
            if rest[0] in _SEPARATOR_CHARS:
                return rest.lstrip(_SEPARATOR_CHARS).strip()

    return None


def find_cell_by_label(
    table: Table,
    label_keywords: Iterable[str],
    search_rows: Iterable[int] | None = None,
    exact_match: bool = False,
) -> Optional[str]:
    """在表格中查找包含特定标签的单元格，返回同格或右侧的字段值。"""
    keywords = [kw.strip() for kw in label_keywords if kw.strip()]
    if not keywords:
        return None

    normalized_keywords = {_normalize_label_text(kw) for kw in keywords}

    def clean_value(value: str) -> str:
        """提取值单元格的有效文本；看起来像另一个标签时返回空字符串。"""
        cleaned = _strip_label_prefix(value, keywords)
        if cleaned is None:
            normalized_value = _normalize_label_text(value)
            if any(_normalize_label_text(kw) in normalized_value for kw in keywords):
                return ""
            return value
        return cleaned

    if search_rows is None:
        search_rows = range(min(20, len(table.rows)))

    for row_idx in search_rows:
        if row_idx >= len(table.rows):
            continue
        row = table.rows[row_idx]
        for col_idx in range(len(row.cells)):
            cell_text = row.cells[col_idx].text.strip()
            normalized_cell_text = _normalize_label_text(cell_text)
            if exact_match:
                matched = normalized_cell_text in normalized_keywords
            else:
                matched = any(
                    _normalize_label_text(kw) in normalized_cell_text
                    for kw in keywords
                )

            if not matched:
                continue

            # 0. 标签和值写在同一个单元格里，如“谈话时间：2025年11月10日”
            inline_value = _strip_label_prefix(cell_text, keywords)
            if inline_value:
                return inline_value

            # 1. 右侧单元格：紧邻为空则视为字段为空；相同文本是合并单元格，继续看下一列
            for offset in (1, 2):
                next_col = col_idx + offset
                if next_col >= len(row.cells):
                    continue
                value = row.cells[next_col].text.strip()
                if not value:
                    break
                if value == cell_text:
                    continue
                cleaned = clean_value(value)
                if cleaned:
                    return cleaned

    return None


# ---------------------------------------------------------------------------
# 文本规范化
# ---------------------------------------------------------------------------

def normalize_text(text: str | None) -> str:
    """去除前后空白、全角空格、常见前缀，返回标准化文本。"""
    if text is None:
        return ""
    # 移除全角空格和普通空格、换行统一为空格
    text = text.replace("　", " ").replace("\n", " ").replace("\r", " ")
    text = text.strip()

    # 去除常见前缀，如 "谈话时间："
    for prefix in ("谈话时间：", "谈话时间:", "谈话人：", "谈话人:", "申请人谈话"):
        if text.startswith(prefix):
            text = text[len(prefix):].strip()
            break
    return text


def strip_prefix(text: str, prefixes: Iterable[str]) -> str:
    """按给定前缀列表依次尝试去除。"""
    for prefix in prefixes:
        if text.startswith(prefix):
            return text[len(prefix):].strip()
    return text


# ---------------------------------------------------------------------------
# 日期解析
# ---------------------------------------------------------------------------

_DATE_PATTERNS_FULL = [
    (r"(\d{4})年(\d{1,2})月(\d{1,2})日", "chinese"),
    (r"(\d{4})\.(\d{1,2})\.(\d{1,2})", "dot"),
    (r"(\d{4})-(\d{1,2})-(\d{1,2})", "dash"),
]

_DATE_PATTERN_YEAR_MONTH = re.compile(r"(\d{4})年(\d{1,2})月")


def parse_date_full(text: str | None) -> Optional[datetime]:
    """解析完整日期（年月日），支持 'YYYY年MM月DD日'、'YYYY.MM.DD'、'YYYY-MM-DD'。"""
    if not text:
        return None

    clean = normalize_text(text).replace(" ", "").replace("　", "")
    for pattern, _kind in _DATE_PATTERNS_FULL:
        match = re.search(pattern, clean)
        if match:
            year, month, day = match.groups()
            try:
                return datetime(int(year), int(month), int(day))
            except ValueError:
                return None
    return None


def parse_date_year_month(text: str | None) -> Optional[datetime]:
    """解析年月格式（不含日），返回该月1日。"""
    if not text:
        return None
    clean = normalize_text(text).replace(" ", "").replace("　", "")
    match = _DATE_PATTERN_YEAR_MONTH.search(clean)
    if match:
        year, month = match.groups()
        try:
            return datetime(int(year), int(month), 1)
        except ValueError:
            return None
    return None


def format_chinese_date(date: datetime) -> str:
    """将 datetime 格式化为 'YYYY年MM月DD日'。"""
    return f"{date.year}年{date.month}月{date.day}日"


def add_months(date: datetime, months: int) -> datetime:
    """按日历月增加月份，自动处理月末（如 1月31日 + 1个月 = 2月28/29日）。"""
    month_index = date.month - 1 + months
    year = date.year + month_index // 12
    month = month_index % 12 + 1
    day = min(date.day, calendar.monthrange(year, month)[1])
    return date.replace(year=year, month=month, day=day)


# ---------------------------------------------------------------------------
# 路径辅助
# ---------------------------------------------------------------------------

def project_root() -> Path:
    """返回项目根目录（包含 pyproject.toml 的目录）。"""
    here = Path(__file__).resolve().parent
    # src/document_validator -> project root
    return here.parent.parent


def default_rules_path() -> Path:
    """返回默认规则文件路径。"""
    return Path(__file__).resolve().parent / "data" / "validation_rules.json"
