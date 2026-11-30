"""测试统一命令行入口。"""

from __future__ import annotations

import shutil
from pathlib import Path

from document_validator.cli import main


def test_validate_output_is_saved_next_to_document(sample_doc: Path, tmp_path: Path):
    """--output 生成的报告应与文档同目录，而不是当前工作目录。"""
    doc_copy = tmp_path / "样本.docx"
    shutil.copyfile(sample_doc, doc_copy)

    exit_code = main(["validate", str(doc_copy), "--strict", "--output"])

    report = tmp_path / "样本_严格验证报告.json"
    assert report.exists()
    # 示例文档本身有出生年月错误，命令返回 1 是预期行为
    assert exit_code == 1
