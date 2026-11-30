"""查看文档关键单元格内容（开发者调试工具）。"""

from __future__ import annotations

import sys
from pathlib import Path

# Windows 控制台 GBK 编码兼容
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
except Exception:  # noqa: BLE001
    pass

import _path_helper  # noqa: F401

from document_validator.core import safe_get_cell, safe_load_docx


def check_document(doc_path: str | Path) -> None:
    """查看文档的实际内容。"""
    doc_path = Path(doc_path)
    doc = safe_load_docx(doc_path)
    if doc is None:
        return

    print(f"\n{'='*80}")
    print(f"文档：{doc_path}")
    print(f"{'='*80}\n")

    if not doc.tables:
        print("❌ 文档中没有表格！")
        return

    table = doc.tables[0]
    key_fields = [
        ("出生年月", 2, 8),
        ("何时提出入团申请", 4, 8),
        ("谈话人", 6, 2),
        ("谈话时间", 6, 8),
        ("支部决议", 9, 2),
    ]

    print("关键字段内容：")
    print("-" * 80)
    for label, row, col in key_fields:
        value = safe_get_cell(table, row, col)
        display = value[:100] + "..." if len(value) > 100 else value
        print(f"{label} (行{row},列{col}): '{display}'")
    print("-" * 80)


if __name__ == "__main__":
    default_doc = Path("examples/sample.docx")
    doc_path = Path(sys.argv[1]) if len(sys.argv) > 1 else default_doc
    check_document(doc_path)
