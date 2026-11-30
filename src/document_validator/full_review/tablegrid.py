"""Word 表格的可见单元格 / 逻辑网格模型。

python-docx 的 ``row.cells`` 是“布局网格”（layout grid）：
一个横向合并单元格会占用多个 grid 列，一个纵向合并单元格会在续行重复出现。
本模块直接读 ``w:tbl/w:tr/w:tc``，把“真实可见的 w:tc”和“每个 grid 地址对应的
左上角单元格”分开，避免重复读标签、把续行当字段、或把合并值读成空。

设计参考：
- python-docx: Table - Merge Cells (layout grid / gridSpan / vMerge)
- UiPath Form Extractor: 值区域相对锚点定位
- 公文格式审查系统: 表格 colspan/rowspan 解析 + 结构 dump
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Iterable, Iterator

from docx.oxml.ns import qn
from docx.table import Table, _Cell


def _normalize(text: str | None) -> str:
    """去掉空白，用于标签/表头匹配。"""
    if text is None:
        return ""
    return "".join(str(text).split()).replace("　", "")


def _int_attr(element, name: str = "val", default: int = 0) -> int:
    if element is None:
        return default
    raw = element.get(qn(f"w:{name}"))
    if raw is None:
        return default
    try:
        return int(raw)
    except (TypeError, ValueError):
        return default


@dataclass
class Cell:
    """一个可见单元格（合并区域只保留左上角这个对象）。"""

    row: int
    col: int
    rowspan: int
    colspan: int
    text: str
    tc_id: int
    is_continuation: bool = False

    @property
    def bottom(self) -> int:
        """最后一行（含）。"""
        return self.row + self.rowspan - 1

    @property
    def right(self) -> int:
        """最后一列（含）。"""
        return self.col + self.colspan - 1

    @property
    def address(self) -> str:
        return f"R{self.row + 1}C{self.col + 1}"


@dataclass
class TableSelection:
    """多表选择结果。"""

    grid: "TableGrid"
    score: int
    candidates: list["TableGrid"]
    ambiguous: bool = False


class TableGrid:
    """可见单元格 + 逻辑网格。"""

    def __init__(
        self,
        table: Table,
        rows: int,
        cols: int,
        visible: list[list[Cell]],
        logical: list[list[Cell | None]],
    ) -> None:
        self.table = table
        self.rows = rows
        self.cols = cols
        self.visible = visible
        self.logical = logical

    # ------------------------------------------------------------------
    # 构建
    # ------------------------------------------------------------------
    @classmethod
    def from_table(cls, table: Table) -> "TableGrid":
        trs = list(table._tbl.tr_lst)
        rows = len(trs)

        # 先按逻辑列建立每行的映射；列数最后统一补齐
        visible: list[list[Cell]] = [[] for _ in range(rows)]
        logical_rows: list[dict[int, Cell]] = [dict() for _ in range(rows)]
        max_col = 0

        for row_idx, tr in enumerate(trs):
            # gridBefore / gridAfter（极少见，但规范允许）
            tr_pr = tr.find(qn("w:trPr"))
            grid_before = _int_attr(
                tr_pr.find(qn("w:gridBefore")) if tr_pr is not None else None
            )
            grid_after = _int_attr(
                tr_pr.find(qn("w:gridAfter")) if tr_pr is not None else None
            )

            col = grid_before
            for tc in tr.tc_lst:
                tc_pr = tc.tcPr
                span = 1
                vmerge_el = None
                if tc_pr is not None:
                    if tc_pr.gridSpan is not None:
                        span = max(1, int(tc_pr.gridSpan.val or 1))
                    vmerge_el = tc_pr.vMerge
                vmerge = None
                if vmerge_el is not None:
                    vmerge = vmerge_el.val or "continue"

                if vmerge == "continue" and row_idx > 0:
                    origin = logical_rows[row_idx - 1].get(col)
                    if origin is not None:
                        # 纵向合并：续行只写入逻辑网格，不进入 visible
                        for offset in range(span):
                            logical_rows[row_idx][col + offset] = origin
                        origin.rowspan = max(
                            origin.rowspan, row_idx - origin.row + 1
                        )
                        col += span
                        max_col = max(max_col, col)
                        continue

                text = _Cell(tc, table).text.strip()
                cell = Cell(
                    row=row_idx,
                    col=col,
                    rowspan=1,
                    colspan=span,
                    text=text,
                    tc_id=id(tc),
                )
                visible[row_idx].append(cell)
                for offset in range(span):
                    logical_rows[row_idx][col + offset] = cell
                col += span
                max_col = max(max_col, col)

            col += grid_after
            max_col = max(max_col, col)

        cols = max(max_col, 1)
        # 如果 tblGrid 明确给出列数，以它为准（通常更可靠）
        try:
            grid_cols = len(table._tbl.tblGrid.gridCol_lst)
            if grid_cols:
                cols = max(cols, grid_cols)
        except Exception:  # noqa: BLE001
            pass

        logical: list[list[Cell | None]] = [
            [None] * cols for _ in range(rows)
        ]
        for row_idx, mapping in enumerate(logical_rows):
            for col_idx, cell in mapping.items():
                if 0 <= col_idx < cols:
                    logical[row_idx][col_idx] = cell

        return cls(table=table, rows=rows, cols=cols, visible=visible, logical=logical)

    # ------------------------------------------------------------------
    # 访问
    # ------------------------------------------------------------------
    def cell(self, row: int, col: int) -> Cell | None:
        if row < 0 or row >= self.rows or col < 0 or col >= self.cols:
            return None
        return self.logical[row][col]

    def visible_row(self, row: int) -> list[Cell]:
        if row < 0 or row >= self.rows:
            return []
        return list(self.visible[row])

    def visible_cells(self) -> Iterator[Cell]:
        for row in self.visible:
            yield from row

    def row_text(self, row: int) -> str:
        cells = self.visible_row(row)
        return "\n".join(c.text for c in cells if c.text)

    def iter_rows(self, start: int = 0, end: int | None = None) -> Iterator[list[Cell]]:
        stop = self.rows if end is None else min(end, self.rows)
        for row in range(max(0, start), stop):
            yield self.visible_row(row)

    def find_cells(self, text: str, *, exact: bool = False) -> list[Cell]:
        target = _normalize(text)
        if not target:
            return []
        found: list[Cell] = []
        for cell in self.visible_cells():
            norm = _normalize(cell.text)
            if (norm == target) if exact else (target in norm):
                found.append(cell)
        return found

    def find_full_width_cell(self, text: str) -> Cell | None:
        """找“章节标题”形状的单元格：宽、短、包含标题。"""
        target = _normalize(text)
        if not target:
            return None
        for cell in self.visible_cells():
            is_single_in_row = len(self.visible[cell.row]) == 1
            if not is_single_in_row and cell.colspan < max(3, int(self.cols * 0.6)):
                continue
            norm = _normalize(cell.text)
            if target in norm and len(norm) <= 40:
                return cell
        return None

    @classmethod
    def concat(cls, grids: list["TableGrid"]) -> "TableGrid":
        """将同属一份考察表的多个连续表格按行拼接为一张逻辑 TableGrid。"""
        if len(grids) == 1:
            return grids[0]
        merged_cols = max(g.cols for g in grids)
        merged_visible: list[list[Cell]] = []
        merged_logical: list[list[Cell | None]] = []

        for g in grids:
            row_offset = len(merged_visible)
            cell_map: dict[int, Cell] = {}
            for r_idx in range(g.rows):
                row_cells = g.visible_row(r_idx)
                new_row_cells: list[Cell] = []
                for idx, c in enumerate(row_cells):
                    col = c.col
                    colspan = c.colspan
                    if g.cols < merged_cols:
                        if len(row_cells) == 1:
                            col = 0
                            colspan = merged_cols
                        elif idx == len(row_cells) - 1:
                            colspan = max(colspan, merged_cols - col)
                    new_cell = Cell(
                        row=row_offset + r_idx,
                        col=col,
                        rowspan=c.rowspan,
                        colspan=colspan,
                        text=c.text,
                        tc_id=c.tc_id,
                        is_continuation=c.is_continuation,
                    )
                    cell_map[id(c)] = new_cell
                    new_row_cells.append(new_cell)
                merged_visible.append(new_row_cells)

                logical_row: list[Cell | None] = [None] * merged_cols
                for c_idx in range(g.cols):
                    orig = g.logical[r_idx][c_idx]
                    if orig is not None:
                        mapped = cell_map.get(id(orig))
                        if mapped is None:
                            # 纵向合并续行：复用已映射过的 origin cell
                            for prev_cell in merged_logical[row_offset + orig.row]:
                                if prev_cell is not None and prev_cell.tc_id == orig.tc_id:
                                    mapped = prev_cell
                                    break
                        if mapped is not None:
                            for span_col in range(mapped.col, min(merged_cols, mapped.col + mapped.colspan)):
                                logical_row[span_col] = mapped
                merged_logical.append(logical_row)

        return cls(
            table=grids[0].table,
            rows=len(merged_visible),
            cols=merged_cols,
            visible=merged_visible,
            logical=merged_logical,
        )

    # ------------------------------------------------------------------
    # 指纹
    # ------------------------------------------------------------------
    def fingerprint(self) -> dict:
        return {
            "rows": self.rows,
            "cols": self.cols,
            "visible_counts": [len(row) for row in self.visible],
            "grid_spans": [[cell.colspan for cell in row] for row in self.visible],
        }

    def dump(self) -> list[dict]:
        """调试用：逐行列出可见单元格和合并信息。"""
        result = []
        for row_idx, row in enumerate(self.visible):
            result.append(
                {
                    "row": row_idx,
                    "cells": [
                        {
                            "col": cell.col,
                            "colspan": cell.colspan,
                            "rowspan": cell.rowspan,
                            "text": cell.text,
                            "address": cell.address,
                        }
                        for cell in row
                    ],
                }
            )
        return result


def select_form_table(
    doc,
    required_headers: Iterable[str] = (),
) -> TableSelection | None:
    """在文档的多张表里选“表单表”。

    评分 = 同时能找到的章节标题数；同分时选行数最多的表。
    如果没有任何标题命中，仍然返回第一张表（让调用方报“章节缺失”），
    避免旧版/缺章节文档直接变成“找不到表格”。
    """
    tables = list(doc.tables)
    if not tables:
        return None

    headers = [h for h in required_headers if h]
    grids: list[TableGrid] = []
    matched_headers: list[set[str]] = []
    scores: list[int] = []
    for table in tables:
        grid = TableGrid.from_table(table)
        hits = {header for header in headers if grid.find_full_width_cell(header) is not None}
        grids.append(grid)
        matched_headers.append(hits)
        scores.append(len(hits))

    best = max(scores) if scores else 0
    union_hits: set[str] = set()
    split_parts: list[TableGrid] = []
    for grid, hits in zip(grids, matched_headers):
        if hits:
            union_hits.update(hits)
            split_parts.append(grid)
    if len(split_parts) > 1 and len(union_hits) > best:
        merged = TableGrid.concat(split_parts)
        return TableSelection(
            grid=merged,
            score=len(union_hits),
            candidates=[merged],
            ambiguous=False,
        )

    candidates = [grid for grid, score in zip(grids, scores) if score == best]
    # 多张同分表时选行数最多的；如果行数也相同，标为 ambiguous
    candidates.sort(key=lambda g: (g.rows, g.cols), reverse=True)
    chosen = candidates[0]
    ambiguous = len(candidates) > 1 and len({(g.rows, g.cols) for g in candidates}) == 1
    return TableSelection(
        grid=chosen,
        score=best,
        candidates=candidates,
        ambiguous=ambiguous,
    )
