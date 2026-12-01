"""运行时的锚点定位：按标签 + 作用域 + 相对关系取值。

核心原则：
- 锚点缺失/重复时明确返回状态，不静默读空；
- 值区为空才由业务检查报“字段为空”；
- 合并单元格按 TableGrid 的可见/逻辑网格处理。
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Iterable

from document_validator.core import _strip_label_prefix
from document_validator.full_review.anchor_map import FieldSpec, TemplateMap
from document_validator.full_review.tablegrid import Cell, TableGrid


def _norm(text: str | None) -> str:
    if text is None:
        return ""
    return "".join(str(text).split()).replace("　", "")


@dataclass(frozen=True)
class SectionRange:
    key: str
    header: Cell | None
    start: int
    end: int
    ambiguous: bool = False


@dataclass
class AnchorHit:
    cell: Cell | None
    candidates: list[Cell] = field(default_factory=list)
    ambiguous: bool = False
    used_alias: str = ""
    used_secondary: bool = False


@dataclass
class FieldResult:
    key: str
    text: str = ""
    items: tuple[str, ...] = ()
    cell: Cell | None = None
    anchor: Cell | None = None
    status: str = "empty"  # ok | empty | anchor_missing | ambiguous
    confidence: float = 0.0
    detail: str = ""


@dataclass(frozen=True)
class ColumnHeader:
    row: int
    columns: dict[str, int]


@dataclass
class RawRow:
    row: int
    values: dict[str, str]


class AnchorIndex:
    """在指定作用域/形状里找锚点。"""

    def __init__(self, grid: TableGrid, template: TemplateMap):
        self.grid = grid
        self.template = template
        self.sections = find_sections(grid, template)

    # ------------------------------------------------------------------
    # 作用域
    # ------------------------------------------------------------------
    def scope_bounds(self, scope: str) -> tuple[int, int]:
        if scope == "top":
            positive = self.sections.get("positive")
            end = positive.header.row if positive and positive.header else self.grid.rows
            return 0, end
        section = self.sections.get(scope)
        if section is None or section.header is None:
            return 0, 0
        return section.start, section.end

    # ------------------------------------------------------------------
    # 形状
    # ------------------------------------------------------------------
    def _shape_ok(self, cell: Cell, shape: str) -> bool:
        if shape in ("any", ""):
            return True
        if shape == "label":
            return cell.colspan <= 2
        if shape == "wide_label":
            return (
                2 <= cell.colspan <= max(6, self.grid.cols - 3)
                and len(_norm(cell.text)) <= 40
            )
        if shape == "value_block":
            return cell.colspan >= 3 or cell.rowspan >= 2
        if shape == "section_title":
            return cell.colspan >= max(3, int(self.grid.cols * 0.6))
        if shape == "full_width":
            return cell.colspan >= max(3, int(self.grid.cols * 0.8))
        return True

    def _looks_like_label(self, text: str) -> bool:
        norm = _norm(text)
        if not norm:
            return False
        for spec in self.template.fields.values():
            for alias in spec.aliases:
                alias_norm = _norm(alias)
                if alias_norm and (
                    norm == alias_norm
                    or (len(norm) <= 20 and alias_norm in norm)
                ):
                    return True
        return False

    # ------------------------------------------------------------------
    # 找锚点
    # ------------------------------------------------------------------
    def find(self, aliases: Iterable[str], scope: str, shape: str = "label") -> AnchorHit:
        start, end = self.scope_bounds(scope)
        if start >= end:
            return AnchorHit(cell=None)
        wanted = [a for a in aliases if a]
        candidates: list[Cell] = []
        used_alias = ""
        for row in range(start, end):
            for cell in self.grid.visible_row(row):
                if not self._shape_ok(cell, shape):
                    continue
                norm = _norm(cell.text)
                for alias in wanted:
                    alias_norm = _norm(alias)
                    if alias_norm and alias_norm in norm:
                        # 优先精确匹配，避免“谈话人”命中“谈话人签字”
                        if norm == alias_norm:
                            candidates.insert(0, cell)
                        else:
                            candidates.append(cell)
                        used_alias = alias
                        break
        # 去重（同一 cell 可能被多个 alias 命中）
        unique: list[Cell] = []
        seen: set[int] = set()
        for cell in candidates:
            if cell.tc_id in seen:
                continue
            seen.add(cell.tc_id)
            unique.append(cell)
        if not unique:
            return AnchorHit(cell=None)
        unique.sort(key=lambda c: (c.row, c.col))
        return AnchorHit(
            cell=unique[0],
            candidates=unique,
            ambiguous=len(unique) > 1,
            used_alias=used_alias,
        )

    def find_with_fallback(self, spec: FieldSpec) -> AnchorHit:
        hit = self.find(spec.aliases, spec.scope, spec.shape)
        if hit.cell is not None:
            return hit
        if spec.secondary_anchors:
            hit = self.find(spec.secondary_anchors, spec.scope, "any")
            if hit.cell is not None:
                hit.used_secondary = True
                return hit
        return hit


def find_sections(grid: TableGrid, template: TemplateMap) -> dict[str, SectionRange]:
    """按整行宽标题找章节；返回 start/end 行区间。"""
    found: dict[str, Cell] = {}
    ambiguous: set[str] = set()
    for key, spec in template.sections.items():
        candidates: list[Cell] = []
        for cell in grid.visible_cells():
            if spec.shape in ("section_title", "full_width") and cell.colspan < max(
                3, int(grid.cols * 0.6)
            ):
                continue
            norm = _norm(cell.text)
            if not norm or len(norm) > 40:
                continue
            for alias in spec.aliases:
                alias_norm = _norm(alias)
                if alias_norm and alias_norm in norm:
                    candidates.append(cell)
                    break
        if candidates:
            candidates.sort(key=lambda c: (c.row, c.col))
            found[key] = candidates[0]
            if len({c.tc_id for c in candidates}) > 1:
                ambiguous.add(key)

    ordered = sorted(found.items(), key=lambda item: item[1].row)
    ranges: dict[str, SectionRange] = {}
    for idx, (key, header) in enumerate(ordered):
        next_row = ordered[idx + 1][1].row if idx + 1 < len(ordered) else grid.rows
        ranges[key] = SectionRange(
            key=key,
            header=header,
            start=header.row + 1,
            end=next_row,
            ambiguous=key in ambiguous,
        )
    # 缺失章节补空区间
    for key in template.sections:
        ranges.setdefault(key, SectionRange(key=key, header=None, start=0, end=0))
    return ranges


def find_column_header(
    grid: TableGrid,
    section: SectionRange,
    columns: Iterable[str],
    max_scan: int = 5,
) -> ColumnHeader | None:
    """在章节标题之后扫描列标题行（允许中间夹空行）。"""
    wanted = [c for c in columns if c]
    if not wanted or section.header is None:
        return None
    stop = min(section.end, section.start + max(1, max_scan))
    for row in range(section.start, stop):
        mapping: dict[str, int] = {}
        for cell in grid.visible_row(row):
            norm = _norm(cell.text)
            if not norm or len(norm) > 12:
                continue
            for name in wanted:
                if name in mapping:
                    continue
                name_norm = _norm(name)
                if name_norm and (norm == name_norm or name_norm in norm):
                    mapping[name] = cell.col
        if len(mapping) >= max(3, len(wanted) - 1):
            return ColumnHeader(row=row, columns=mapping)
    return None


def extract_table_rows(
    grid: TableGrid,
    header: ColumnHeader,
    end_row: int,
    columns: Iterable[str],
) -> list[RawRow]:
    wanted = [c for c in columns if c]
    rows: list[RawRow] = []
    for row in range(header.row + 1, min(end_row, grid.rows)):
        values: dict[str, str] = {}
        for name in wanted:
            col = header.columns.get(name)
            cell = grid.cell(row, col) if col is not None else None
            values[name] = cell.text if cell is not None else ""
        if not any(values.values()):
            continue
        if _norm(values.get("时间", "")) == "时间":
            continue
        rows.append(RawRow(row=row, values=values))
    return rows


def full_width_blocks(grid: TableGrid, section: SectionRange) -> list[Cell]:
    """章节内整行宽的非空 cell；谈心谈话每块通常是这种 cell。"""
    if section.header is None:
        return []
    blocks: list[Cell] = []
    seen: set[int] = set()
    for row in range(section.start, min(section.end, grid.rows)):
        for cell in grid.visible_row(row):
            if cell.colspan < max(3, int(grid.cols * 0.6)):
                continue
            if not cell.text.strip():
                continue
            if cell.tc_id in seen:
                continue
            seen.add(cell.tc_id)
            blocks.append(cell)
    return blocks


def find_label_cell(
    grid: TableGrid,
    section: SectionRange,
    aliases: Iterable[str],
    shape: str = "label",
) -> AnchorHit:
    if section.header is None:
        return AnchorHit(cell=None)
    wanted = [a for a in aliases if a]
    candidates: list[Cell] = []
    for row in range(section.start, min(section.end, grid.rows)):
        for cell in grid.visible_row(row):
            if shape == "label" and cell.colspan > 2:
                continue
            norm = _norm(cell.text)
            if not norm or len(norm) > 40:
                continue
            for alias in wanted:
                alias_norm = _norm(alias)
                if alias_norm and alias_norm in norm:
                    candidates.append(cell)
                    break
    if not candidates:
        return AnchorHit(cell=None)
    candidates.sort(key=lambda c: (c.row, c.col))
    unique: list[Cell] = []
    seen: set[int] = set()
    for cell in candidates:
        if cell.tc_id in seen:
            continue
        seen.add(cell.tc_id)
        unique.append(cell)
    return AnchorHit(
        cell=unique[0],
        candidates=unique,
        ambiguous=len(unique) > 1,
        used_alias=wanted[0] if wanted else "",
    )


class FieldLocator:
    def __init__(self, grid: TableGrid, template: TemplateMap):
        self.grid = grid
        self.template = template
        self.index = AnchorIndex(grid, template)

    # ------------------------------------------------------------------
    # 取值
    # ------------------------------------------------------------------
    def _value_right(self, anchor: Cell, max_distance: int, skip_empty: bool = False) -> tuple[str, Cell | None, str]:
        start = anchor.col + anchor.colspan
        for offset in range(max(1, max_distance)):
            col = start + offset
            cell = self.grid.cell(anchor.row, col)
            if cell is None or cell is anchor:
                continue
            text = cell.text.strip()
            if not text:
                if skip_empty:
                    continue
                return "", None, "right_empty"
            if self.index._looks_like_label(text):
                return "", None, "right_label"
            return text, cell, "right"
        return "", None, "right_out_of_range"

    def _value_block_right(self, anchor: Cell, scope: str) -> tuple[str, Cell | None, str]:
        start, end = self.index.scope_bounds(scope)
        col = anchor.col + anchor.colspan
        while col < self.grid.cols:
            cell = self.grid.cell(anchor.row, col)
            if cell is not None and cell is not anchor:
                text = cell.text.strip()
                if text and not self.index._looks_like_label(text):
                    return text, cell, "block_right"
                if text and self.index._looks_like_label(text):
                    return "", None, "block_label"
                if text:
                    return text, cell, "block_right"
            col += 1
        return "", None, "block_empty"

    def _value_rows_right(self, anchor: Cell, count: int, scope: str) -> tuple[tuple[str, ...], str]:
        start, end = self.index.scope_bounds(scope)
        items: list[str] = []
        for row in range(anchor.row, min(anchor.row + max(1, count), end)):
            cell = self.grid.cell(row, anchor.col + anchor.colspan)
            items.append(cell.text.strip() if cell is not None else "")
        return tuple(items), "rows_right"

    def _value_last_row_right(self, anchor: Cell) -> tuple[str, Cell | None, str]:
        row = anchor.row + anchor.rowspan - 1
        cell = self.grid.cell(row, anchor.col + anchor.colspan)
        if cell is None:
            return "", None, "last_row_right_missing"
        return cell.text.strip(), cell, "last_row_right"

    def field(self, key: str) -> FieldResult:
        spec = self.template.fields.get(key)
        if spec is None:
            return FieldResult(key=key, status="anchor_missing", detail="未定义字段")

        hit = self.index.find_with_fallback(spec)
        if hit.cell is None:
            return FieldResult(
                key=key,
                status="anchor_missing",
                detail=f"找不到标签：{'/'.join(spec.aliases)}",
            )
        if hit.ambiguous:
            return FieldResult(
                key=key,
                anchor=hit.cell,
                status="ambiguous",
                confidence=0.0,
                detail=f"找到多个标签：{'/'.join(spec.aliases)}",
            )

        anchor = hit.cell
        confidence = 1.0 if not hit.used_secondary else 0.6
        detail = "secondary_anchor" if hit.used_secondary else ""

        # 整个 cell 就是值（如“谈话人签字”在谈话记录大块里）
        if spec.relation == "containing_cell":
            return FieldResult(
                key=key,
                text=anchor.text.strip(),
                cell=anchor,
                anchor=anchor,
                status="ok" if anchor.text.strip() else "empty",
                confidence=confidence,
                detail=(detail + "+containing_cell").strip("+"),
            )

        # 同格“标签：值”
        inline = _strip_label_prefix(anchor.text, spec.aliases)
        if inline:
            return FieldResult(
                key=key,
                text=inline,
                cell=anchor,
                anchor=anchor,
                status="ok",
                confidence=confidence,
                detail=(detail + "+inline").strip("+"),
            )

        # 明确写成“谈话人：”且后面为空：这是空字段，不能拿右边相邻的“谈话时间”
        if inline == "" and re.search(r"[：:]\s*$", anchor.text.strip()):
            return FieldResult(
                key=key,
                text="",
                cell=anchor,
                anchor=anchor,
                status="empty",
                confidence=confidence,
                detail=(detail + "+inline_empty").strip("+"),
            )

        relation = spec.relation
        if hit.used_secondary and spec.fallback_relation:
            relation = spec.fallback_relation

        text = ""
        value_cell: Cell | None = None
        how = relation
        if relation in ("inline", "inline_or_right", "right"):
            text, value_cell, how = self._value_right(
                anchor, spec.max_distance, skip_empty=(relation == "right_nonempty")
            )
        elif relation == "right_nonempty":
            text, value_cell, how = self._value_right(
                anchor, max(2, spec.max_distance), skip_empty=True
            )
        elif relation == "block_right":
            text, value_cell, how = self._value_block_right(anchor, spec.scope)
        elif relation == "containing_cell":
            text, value_cell, how = anchor.text.strip(), anchor, "containing_cell"
        elif relation == "rows_right":
            items, how = self._value_rows_right(anchor, spec.count, spec.scope)
            text = "\n".join(items)
            return FieldResult(
                key=key,
                text=text,
                items=items,
                cell=anchor,
                anchor=anchor,
                status="ok" if any(items) else "empty",
                confidence=confidence,
                detail=(detail + "+" + how).strip("+"),
            )
        elif relation == "last_row_right":
            text, value_cell, how = self._value_last_row_right(anchor)
        else:
            text, value_cell, how = self._value_right(anchor, spec.max_distance)

        status = "ok" if text.strip() else "empty"
        return FieldResult(
            key=key,
            text=text,
            cell=value_cell,
            anchor=anchor,
            status=status,
            confidence=confidence if status == "ok" else 0.0,
            detail=(detail + "+" + how).strip("+"),
        )

    def fields(self) -> dict[str, FieldResult]:
        return {key: self.field(key) for key in self.template.fields}

    # ------------------------------------------------------------------
    # 章节/2D 表
    # ------------------------------------------------------------------
    def section(self, key: str) -> SectionRange:
        return self.index.sections.get(key, SectionRange(key=key, header=None, start=0, end=0))

    def column_header(self, section_key: str) -> ColumnHeader | None:
        spec = self.template.sections.get(section_key)
        if spec is None:
            return None
        return find_column_header(
            self.grid,
            self.section(section_key),
            spec.columns,
            spec.header_scan_max,
        )

    def table_rows(self, section_key: str) -> list[RawRow]:
        spec = self.template.sections.get(section_key)
        header = self.column_header(section_key)
        if spec is None or header is None:
            return []
        return extract_table_rows(self.grid, header, self.section(section_key).end, spec.columns)

    def blocks(self, section_key: str) -> list[Cell]:
        return full_width_blocks(self.grid, self.section(section_key))

    def label(self, section_key: str, aliases: Iterable[str], shape: str = "label") -> AnchorHit:
        return find_label_cell(self.grid, self.section(section_key), aliases, shape)
