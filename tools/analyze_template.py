"""分析填写模板的结构（开发者调试工具）。"""

from __future__ import annotations

import json
import sys
from pathlib import Path

# Windows 控制台 GBK 编码兼容
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
except Exception:  # noqa: BLE001
    pass

import _path_helper  # noqa: F401

from docx import Document


def analyze_template(filename: str | Path) -> dict:
    """分析填写模板的结构。"""
    filename = Path(filename)
    doc = Document(str(filename))

    print("=" * 60)
    print(f"分析模板文档: {filename}")
    print("=" * 60)

    print("\n【段落内容】")
    for i, paragraph in enumerate(doc.paragraphs):
        text = paragraph.text.strip()
        if text:
            print(f"段落 {i}: {text}")

    print("\n【表格内容】")
    for table_idx, table in enumerate(doc.tables):
        print(f"\n--- 表格 {table_idx} (共 {len(table.rows)} 行, {len(table.columns)} 列) ---")
        for row_idx, row in enumerate(table.rows):
            row_data = [cell.text.strip() for cell in row.cells]
            if any(row_data):
                print(f"行 {row_idx}: {row_data}")

    print("\n【填写说明和提示信息】")
    all_text = []
    keywords = ["填写", "注意", "格式", "要求", "示例", "不能", "必须", "应", "需"]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                text = cell.text.strip()
                if text and any(kw in text for kw in keywords):
                    if text not in all_text:
                        all_text.append(text)
                        print(f"  - {text}")

    structure = {
        "段落数量": len([p for p in doc.paragraphs if p.text.strip()]),
        "表格数量": len(doc.tables),
        "表格详情": [],
    }
    for table_idx, table in enumerate(doc.tables):
        table_info = {
            "表格索引": table_idx,
            "行数": len(table.rows),
            "列数": len(table.columns),
            "内容": [],
        }
        for row_idx, row in enumerate(table.rows):
            row_data = [cell.text.strip() for cell in row.cells]
            if any(row_data):
                table_info["内容"].append({"行": row_idx, "数据": row_data})
        structure["表格详情"].append(table_info)

    return structure


if __name__ == "__main__":
    default_template = Path("examples/示例文档/填写模板.docx")
    filename = Path(sys.argv[1]) if len(sys.argv) > 1 else default_template
    try:
        structure = analyze_template(filename)
        print("\n" + "=" * 60)
        print("【模板结构摘要】")
        print("=" * 60)
        print(json.dumps(structure, ensure_ascii=False, indent=2))

        output = filename.with_suffix(".结构.json")
        with open(output, "w", encoding="utf-8") as f:
            json.dump(structure, f, ensure_ascii=False, indent=2)
        print(f"\n模板结构信息已保存到: {output}")
    except Exception as e:  # noqa: BLE001
        print(f"错误: {e}")
        import traceback

        traceback.print_exc()
