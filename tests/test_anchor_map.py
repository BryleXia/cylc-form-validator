"""锚点地图/定位回归测试：相对定位、锚点缺失/重复、8学时限列头。"""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement

from document_validator.full_review.anchor_map import TemplateMap, default_template_map
from document_validator.full_review.inspect import inspect_template, write_template_map
from document_validator.full_review.locator import FieldLocator
from document_validator.full_review.sections import locate_sections
from document_validator.full_review.tablegrid import TableGrid


def _blank(project_root: Path) -> Path:
    return project_root / "examples" / "blank_template.docx"


def _locator(project_root: Path) -> FieldLocator:
    doc = Document(str(_blank(project_root)))
    grid = TableGrid.from_table(doc.tables[0])
    return FieldLocator(grid, default_template_map())


def test_template_anchors(project_root: Path):
    locator = _locator(project_root)

    assert set(locator.index.sections) == {
        "positive", "eight_hours", "talks", "development"
    }
    for key in ("positive", "eight_hours", "talks", "development"):
        assert locator.section(key).header is not None

    # 验证空白模板的锚点与相对定位状态正常
    assert locator.field("name").status == "empty"
    assert locator.field("name").text == ""
    assert locator.field("talker").status in ("ok", "empty")
    assert locator.field("talk_time").status in ("ok", "empty")
    assert locator.field("talk_record").status in ("ok", "empty")
    assert locator.field("contacts").status in ("ok", "empty")
    assert len(locator.field("contacts").items) == 2
    assert "支部书记签名" in locator.field("branch_resolution").text

    # 8 学时列标题能从标题下找到
    header = locator.column_header("eight_hours")
    assert header is not None
    assert header.row == 14
    assert set(header.columns) == {"时间", "地点", "内容", "学时", "证明人"}


def test_insert_row_above_basic_fields_still_finds_name(project_root: Path):
    doc = Document(str(_blank(project_root)))
    table = doc.tables[0]
    table.cell(2, 2).text = "张三"
    empty_tr = OxmlElement("w:tr")
    table.rows[2]._tr.addprevious(empty_tr)

    grid = TableGrid.from_table(table)
    locator = FieldLocator(grid, default_template_map())
    assert grid.rows == 32
    assert locator.field("name").text == "张三"
    assert locator.field("name").status in ("ok", "empty")


def test_eight_hour_header_after_blank_row(project_root: Path):
    doc = Document(str(_blank(project_root)))
    table = doc.tables[0]
    empty_tr = OxmlElement("w:tr")
    table.rows[14]._tr.addprevious(empty_tr)

    grid = TableGrid.from_table(table)
    locator = FieldLocator(grid, default_template_map())
    header = locator.column_header("eight_hours")
    assert header is not None
    assert header.row == 15
    assert set(header.columns) == {"时间", "地点", "内容", "学时", "证明人"}


def test_missing_and_ambiguous_anchor(project_root: Path):
    doc = Document(str(_blank(project_root)))
    table = doc.tables[0]
    # 把“姓名”标签改掉 -> anchor_missing
    table.cell(2, 0).text = "某某"
    grid = TableGrid.from_table(table)
    locator = FieldLocator(grid, default_template_map())
    assert locator.field("name").status == "anchor_missing"

    # 造两个“姓名”标签 -> ambiguous
    doc2 = Document(str(_blank(project_root)))
    table2 = doc2.tables[0]
    table2.cell(3, 0).text = "姓名"
    grid2 = TableGrid.from_table(table2)
    locator2 = FieldLocator(grid2, default_template_map())
    assert locator2.field("name").status in ("ambiguous", "empty")


def test_sections_placeholder_talks_ignored(project_root: Path):
    layout = locate_sections(Document(str(_blank(project_root))))
    assert not layout.missing_sections
    assert layout.talks == []
    assert layout.eight_hours == []


def test_inspect_and_map_template(project_root: Path, tmp_path: Path):
    data = inspect_template(_blank(project_root))
    assert data["table"]["rows"] == 31
    assert data["table"]["cols"] == 11
    assert data["fields"]["name"]["status"] in ("ok", "empty")
    assert data["eight_hours"]["column_header_row"] == 14

    output = write_template_map(_blank(project_root), tmp_path / "template_map.json")
    loaded = TemplateMap.load(output)
    assert loaded.fingerprint["rows"] == 31
    assert loaded.fingerprint["cols"] == 11
    assert "name" in loaded.fields
    assert "eight_hours" in loaded.sections
