"""分析文档表格结构，找出字段实际位置（开发者调试工具）。"""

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


def analyze_document(doc_path: str | Path) -> None:
    """分析文档的表格结构。"""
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
    print(f"表格行数：{len(table.rows)}")
    print(f"表格列数：{len(table.columns)}\n")

    print("表格内容预览（前15行）：")
    print("-" * 80)
    for row_idx in range(min(15, len(table.rows))):
        print(f"\n行 {row_idx}:")
        for col_idx in range(len(table.rows[row_idx].cells)):
            cell_text = safe_get_cell(table, row_idx, col_idx)
            if cell_text:
                display = cell_text[:50] + "..." if len(cell_text) > 50 else cell_text
                print(f"  列{col_idx}: {display}")


if __name__ == "__main__":
    default_doc = Path("examples/sample.docx")
    doc_path = Path(sys.argv[1]) if len(sys.argv) > 1 else default_doc
    analyze_document(doc_path)
