"""检查民族字段填写（开发者调试工具）。"""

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


def check_minzu(doc_path: Path) -> tuple[str, str, str]:
    """检查民族字段。"""
    doc = safe_load_docx(doc_path)
    if doc is None:
        return doc_path.name, "无法读取", "❌ 读取失败"
    if not doc.tables:
        return doc_path.name, "无表格", "❌ 无表格"

    minzu = safe_get_cell(doc.tables[0], 3, 5)
    if not minzu:
        return doc_path.name, minzu, "⚠️ 为空"
    if not minzu.endswith("族"):
        return doc_path.name, minzu, "❌ 错误：必须以'族'结尾"
    return doc_path.name, minzu, "✅ 正确"


if __name__ == "__main__":
    directory = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("tests/test-data")
    doc_files = sorted(p for p in directory.rglob("*.docx") if not p.name.startswith("~$"))

    print("\n民族字段检查结果：")
    print("=" * 80)
    errors = []
    for doc_file in doc_files:
        name, minzu, status = check_minzu(doc_file)
        print(f"{name:20s} | 民族: {minzu:10s} | {status}")
        if "错误" in status:
            errors.append((name, minzu))
    print("=" * 80)

    if errors:
        print(f"\n发现 {len(errors)} 个错误：")
        for name, minzu in errors:
            print(f"  • {name}: '{minzu}' 应改为 '{minzu}族'")
    else:
        print("\n✅ 所有文档的民族字段填写正确！")
