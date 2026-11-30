"""测试批量验证逻辑。"""

from __future__ import annotations

from pathlib import Path

from document_validator.batch import (
    discover_docx_files,
    scan_documents,
    validate_single_doc,
)
from document_validator.validators import StrictValidator


class TestDiscoverDocxFiles:
    def test_skip_temp_files(self, tmp_path: Path):
        (tmp_path / "正常.docx").write_text("")
        (tmp_path / "~$临时.docx").write_text("")
        files = discover_docx_files(tmp_path)
        assert len(files) == 1
        assert files[0].name == "正常.docx"

    def test_skip_template(self, tmp_path: Path):
        (tmp_path / "填写模板.docx").write_text("")
        (tmp_path / "学生.docx").write_text("")
        files = discover_docx_files(tmp_path)
        assert len(files) == 1
        assert files[0].name == "学生.docx"

    def test_recursive_discovery(self, tmp_path: Path):
        sub = tmp_path / "班级"
        sub.mkdir()
        (sub / "学生.docx").write_text("")
        files = discover_docx_files(tmp_path)
        assert len(files) == 1


class TestValidateSingleDoc:
    def test_validate_real_doc(self, sample_doc: Path):
        validator = StrictValidator()
        result = validate_single_doc(validator.validate, sample_doc)
        assert result["name"] == sample_doc.name
        assert "passed" in result
        assert "hard_errors" in result

    def test_validate_missing_doc(self):
        validator = StrictValidator()
        result = validate_single_doc(validator.validate, Path("missing.docx"))
        assert result["passed"] is False
        assert result["hard_errors"] >= 1
        assert result["hard_error_list"]
        assert "无法读取" in result["hard_error_list"][0]


class TestScanDocuments:
    def test_scan_test_data(self, sample_doc: Path, tmp_path: Path):
        import shutil
        batch_dir = tmp_path / "batch"
        sub = batch_dir / "示例班级"
        sub.mkdir(parents=True)
        shutil.copyfile(sample_doc, sub / "张三.docx")
        validator = StrictValidator()
        all_results, skipped = scan_documents(batch_dir, validator.validate)
        assert isinstance(all_results, list)
        assert isinstance(skipped, list)
        assert all_results
        first = all_results[0]
        assert "folder_name" in first
        assert "total" in first
        assert "passed" in first
        assert "failed" in first
        assert "results" in first
