"""TableGrid 回归测试：合并单元格、可见单元格、逻辑网格、多表选择。"""

from __future__ import annotations

from pathlib import Path

from docx import Document

from document_validator.full_review.tablegrid import TableGrid, select_form_table


def _merged_doc(path: Path) -> Path:
    doc = Document()
    table = doc.add_table(rows=3, cols=3)
    table.cell(0, 0).text = "A"
    table.cell(0, 0).merge(table.cell(1, 1))
    table.cell(2, 0).text = "B"
    table.cell(2, 0).merge(table.cell(2, 2))
    doc.save(path)
    return path


def test_merged_cells_visible_and_logical(tmp_path: Path):
    doc = Document(str(_merged_doc(tmp_path / "merged.docx")))
    grid = TableGrid.from_table(doc.tables[0])

    assert grid.rows == 3
    assert grid.cols == 3

    # 2x2 合并：四个 grid 地址都指向同一个左上角 cell
    origin = grid.cell(0, 0)
    assert origin is not None
    assert grid.cell(1, 1) is origin
    assert origin.rowspan == 2
    assert origin.colspan == 2
    assert origin.text == "A"

    # 纵向续行不进入 visible；正常空 cell 仍保留
    assert all(not c.text for c in grid.visible_row(1))
    assert [c.text for c in grid.visible_row(0) if c.text] == ["A"]

    # 横向整行合并：一个可见 cell，colspan=3
    row2 = grid.visible_row(2)
    assert len(row2) == 1
    assert row2[0].text == "B"
    assert row2[0].colspan == 3
    assert grid.cell(2, 2) is row2[0]


def test_blank_template_merge_shape(project_root: Path):
    path = project_root / "examples" / "blank_template.docx"
    grid = TableGrid.from_table(Document(str(path)).tables[0])

    assert (grid.rows, grid.cols) == (31, 11)
    assert grid.fingerprint()["visible_counts"] == [
        1, 1, 6, 6, 4, 2, 3, 1, 1, 2, 2, 1, 2, 1,
        5, 5, 5, 5, 5, 5, 5, 5, 5, 1, 1, 1, 1, 2, 2, 2, 1,
    ]

    # “何时提出入团申请”纵向合并：第 4/5 行同一 cell
    apply_label = grid.cell(4, 6)
    assert apply_label is not None
    assert "何时提出入团申请" in apply_label.text
    assert grid.cell(5, 6) is apply_label
    assert apply_label.rowspan == 2
    assert all("何时提出入团申请" not in c.text for c in grid.visible_row(5))

    # “申请人谈话”纵向合并：第 6/7 行；记录在左下合并块
    talk_label = grid.cell(6, 0)
    assert talk_label is not None
    assert talk_label.rowspan == 2
    assert "申请人" in talk_label.text
    assert "谈话人签字" in (grid.cell(7, 2).text if grid.cell(7, 2) else "")

    # 两名培养联系人：标签纵向合并，续行只保留值 cell
    contact_label = grid.cell(10, 0)
    assert contact_label is not None
    assert contact_label.rowspan == 2
    assert "培养联系人信息" in contact_label.text
    assert grid.cell(10, 2) is not grid.cell(11, 2)
    assert "姓名" in (grid.cell(10, 2).text if grid.cell(10, 2) else "")
    assert "姓名" in (grid.cell(11, 2).text if grid.cell(11, 2) else "")


def test_select_form_table_prefers_section_table(project_root: Path):
    path = project_root / "examples" / "blank_template.docx"
    doc = Document(str(path))
    # 加一张无关封面表；表单表仍应被选中
    cover = doc.add_table(rows=2, cols=2)
    cover.cell(0, 0).text = "封面"

    selection = select_form_table(
        doc,
        ["入团积极分子确认及培养", "8学时团前教育情况", "谈心谈话情况", "发展对象确立意见"],
    )
    assert selection is not None
    assert selection.score == 4
    assert selection.grid.rows == 31
    assert selection.ambiguous is False


def test_empty_document_returns_none():
    assert select_form_table(Document()) is None
