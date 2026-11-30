"""测试核心工具函数。"""

from __future__ import annotations

from datetime import datetime

import pytest

from document_validator.core import (
    add_months,
    find_cell_by_label,
    normalize_text,
    parse_date_full,
    parse_date_year_month,
    safe_get_cell,
    safe_load_docx,
)


class TestDateParsing:
    def test_parse_date_full_chinese(self):
        assert parse_date_full("2025年11月9日") == datetime(2025, 11, 9)

    def test_parse_date_full_with_prefix(self):
        assert parse_date_full("谈话时间：2025年11月9日") == datetime(2025, 11, 9)

    def test_parse_date_full_dot_format(self):
        assert parse_date_full("2025.11.9") == datetime(2025, 11, 9)

    def test_parse_date_full_dash_format(self):
        assert parse_date_full("2025-11-09") == datetime(2025, 11, 9)

    def test_parse_date_full_invalid(self):
        assert parse_date_full("2025年11月") is None
        assert parse_date_full("不是日期") is None
        assert parse_date_full("") is None

    def test_parse_date_year_month(self):
        assert parse_date_year_month("2006年9月") == datetime(2006, 9, 1)
        assert parse_date_year_month("出生年月：2006年9月") == datetime(2006, 9, 1)

    def test_parse_date_year_month_with_spaces(self):
        assert parse_date_year_month("2006 年 9 月") == datetime(2006, 9, 1)


class TestTextNormalization:
    def test_normalize_text(self):
        assert normalize_text("  谈话时间：2025年11月9日  ") == "2025年11月9日"
        assert normalize_text("谈话时间:2025年11月9日") == "2025年11月9日"

    def test_normalize_fullwidth_spaces(self):
        assert normalize_text("　2006年9月　") == "2006年9月"


class TestAddMonths:
    def test_add_months_handles_month_end(self):
        assert add_months(datetime(2024, 1, 31), 1) == datetime(2024, 2, 29)
        assert add_months(datetime(2025, 1, 31), 1) == datetime(2025, 2, 28)
        assert add_months(datetime(2025, 11, 30), 3) == datetime(2026, 2, 28)

    def test_add_months_crosses_year(self):
        assert add_months(datetime(2025, 12, 15), 3) == datetime(2026, 3, 15)


class TestSafeLoadDocx:
    def test_safe_load_docx_missing(self, tmp_path: Path):
        result = safe_load_docx(tmp_path / "nonexistent.docx")
        assert result is None

    def test_safe_load_docx_unsupported_extension(self, tmp_path: Path):
        pdf = tmp_path / "test.pdf"
        pdf.write_text("not a pdf")
        assert safe_load_docx(pdf) is None

    def test_safe_load_docx_sample(self, sample_doc: Path):
        doc = safe_load_docx(sample_doc)
        assert doc is not None
        assert len(doc.tables) > 0


class TestSafeGetCell:
    def test_safe_get_cell_out_of_bounds(self, sample_doc: Path):
        doc = safe_load_docx(sample_doc)
        assert doc is not None
        table = doc.tables[0]
        assert safe_get_cell(table, 999, 0) == ""
        assert safe_get_cell(table, 0, 999) == ""

    def test_find_cell_by_label(self, sample_doc: Path):
        doc = safe_load_docx(sample_doc)
        assert doc is not None
        table = doc.tables[0]
        value = find_cell_by_label(table, ["民族", "民 族"])
        assert value is not None
        assert value.endswith("族")

    def test_find_cell_by_label_inline_value(self, sample_doc: Path):
        """标签和值在同一个单元格时，应只返回值本身。"""
        doc = safe_load_docx(sample_doc)
        assert doc is not None
        value = find_cell_by_label(doc.tables[0], ["谈话时间"])
        assert value is not None
        assert "谈话时间" not in value
        assert parse_date_full(value) == datetime(2025, 11, 10)

    def test_find_cell_by_label_ignores_long_talk_record(self, sample_doc: Path, tmp_path: Path):
        """谈话时间留空时，不能把下一行的整段谈话记录当成字段值。"""
        from docx import Document

        doc = Document(str(sample_doc))
        doc.tables[0].rows[6].cells[8].text = "谈话时间："
        modified = tmp_path / "empty_talk_time.docx"
        doc.save(modified)

        loaded = safe_load_docx(modified)
        assert loaded is not None
        assert find_cell_by_label(loaded.tables[0], ["谈话时间"]) is None
