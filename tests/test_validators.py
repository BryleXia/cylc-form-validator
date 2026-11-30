"""测试文档验证器。"""

from __future__ import annotations

from pathlib import Path

import document_validator.validators as validators_module
from document_validator.validators import DocumentValidator, StrictValidator


def _copy_with_birth(sample_doc: Path, tmp_path: Path, birth: str) -> Path:
    """复制示例文档并替换出生年月，用于构造边界样本。"""
    from docx import Document

    doc = Document(str(sample_doc))
    doc.tables[0].rows[2].cells[8].text = birth
    output = tmp_path / "修改出生年月.docx"
    doc.save(output)
    return output


class TestDocumentValidator:
    def test_validate_sample_structure(self, sample_doc: Path, rules_file: Path):
        validator = DocumentValidator(rules_file)
        result = validator.validate(sample_doc)

        assert "文档路径" in result
        assert "总检查项" in result
        assert "错误数量" in result
        assert "是否通过" in result
        assert "错误列表" in result
        assert isinstance(result["错误列表"], list)

    def test_validate_missing_file(self, rules_file: Path):
        validator = DocumentValidator(rules_file)
        result = validator.validate("nonexistent.docx")
        assert result["是否通过"] is False
        assert "无法读取" in result["错误列表"][0]

    def test_year_month_rule_accepts_year_month(self):
        validator = DocumentValidator()
        assert validator._check_date("2006年9月", {"日期格式": ["YYYY年MM月"]}) == []

    def test_year_month_rule_rejects_day(self):
        validator = DocumentValidator()
        errors = validator._check_date("2006年9月28日", {"日期格式": ["YYYY年MM月"]})
        assert errors

    def test_full_date_rule_accepts_full_date(self):
        validator = DocumentValidator()
        assert validator._check_date("2025年11月9日", {"日期格式": ["YYYY年MM月DD日"]}) == []

    def test_contains_ignores_colon_width(self):
        validator = DocumentValidator()
        assert validator._check_contains("谈话时间:2025年11月10日", "谈话时间：") == []

    def test_second_contact_is_optional(self, sample_doc: Path, rules_file: Path, tmp_path: Path):
        from docx import Document

        doc = Document(str(sample_doc))
        doc.tables[0].rows[11].cells[2].text = ""
        output = tmp_path / "单个培养联系人.docx"
        doc.save(output)

        result = DocumentValidator(rules_file).validate(output)
        assert not [e for e in result["错误列表"] if "培养联系人2" in e]


class TestStrictValidator:
    def test_strict_validate_sample(self, sample_doc: Path, strict_validator: StrictValidator):
        result = strict_validator.validate(sample_doc)

        assert "硬性要求错误" in result
        assert "考察期警告" in result
        assert "警告列表" in result
        # 示例文档示例文档应该有一些已知错误（如考察期警告或出生年月）
        assert isinstance(result["错误列表"], list)

    def test_minzu_format_detection(self, strict_validator: StrictValidator, sample_doc: Path):
        result = strict_validator.validate(sample_doc)
        minzu_errors = [e for e in result["错误列表"] if "民族" in e and "族" in e]
        # 如果民族正确则没有错误，否则应该有提示
        for error in minzu_errors:
            assert "必须以'族'结尾" in error

    def test_hard_requirement_keys_present(self, strict_validator: StrictValidator, sample_doc: Path):
        result = strict_validator.validate(sample_doc)
        assert result["硬性要求错误"] >= 0
        assert result["考察期警告"] >= 0

    def test_birth_year_month_is_accepted(
        self, sample_doc: Path, strict_validator: StrictValidator, tmp_path: Path
    ):
        doc_path = _copy_with_birth(sample_doc, tmp_path, "2006年9月")
        result = strict_validator.validate(doc_path)
        assert result["硬性要求错误"] == 0
        assert not [e for e in result["错误列表"] if "出生年月" in e]

    def test_birth_with_impossible_year_is_rejected(
        self, sample_doc: Path, strict_validator: StrictValidator, tmp_path: Path
    ):
        doc_path = _copy_with_birth(sample_doc, tmp_path, "2025年12月")
        result = strict_validator.validate(doc_path)
        assert any("出生年月" in e and "申请日期" in e for e in result["错误列表"])

    def test_birth_with_invalid_month_is_rejected(
        self, sample_doc: Path, strict_validator: StrictValidator, tmp_path: Path
    ):
        doc_path = _copy_with_birth(sample_doc, tmp_path, "2006年13月")
        result = strict_validator.validate(doc_path)
        assert any("月份不合理" in e for e in result["错误列表"])

    def test_birth_over_28_is_rejected(
        self, sample_doc: Path, strict_validator: StrictValidator, tmp_path: Path
    ):
        doc_path = _copy_with_birth(sample_doc, tmp_path, "1996年10月")
        result = strict_validator.validate(doc_path)
        assert any("28周岁" in e for e in result["错误列表"])

    def test_birth_28_boundary_is_not_flagged(
        self, sample_doc: Path, strict_validator: StrictValidator, tmp_path: Path
    ):
        # 申请日期是 2025年11月9日，出生 1997年11月 可能还未满28周岁；
        # 只精确到年月时不应误报。
        doc_path = _copy_with_birth(sample_doc, tmp_path, "1997年11月")
        result = strict_validator.validate(doc_path)
        assert not any("28周岁" in e for e in result["错误列表"])

    def test_three_month_observation_uses_confirmation_date(
        self, sample_doc: Path, strict_validator: StrictValidator, tmp_path: Path
    ):
        from docx import Document

        doc = Document(str(sample_doc))
        doc.tables[0].rows[12].cells[2].text = "分团委书记签名：张三 2026年9月1日"
        doc.tables[0].rows[27].cells[2].text = "支部书记签名：李四 2026年11月1日"
        output = tmp_path / "考察期未满.docx"
        doc.save(output)

        result = strict_validator.validate(output)
        assert any("考察期" in w and "早于" in w for w in result["警告列表"])

    def test_strict_validate_loads_document_once(
        self, sample_doc: Path, strict_validator: StrictValidator, monkeypatch
    ):
        calls = []
        real_loader = validators_module.safe_load_docx

        def counting_loader(path):
            calls.append(path)
            return real_loader(path)

        monkeypatch.setattr(validators_module, "safe_load_docx", counting_loader)
        strict_validator.validate(sample_doc)
        assert len(calls) == 1
