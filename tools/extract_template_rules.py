"""从填写模板中提取填写规则和说明（开发者调试工具）。"""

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

from document_validator.core import default_rules_path
from document_validator.rules import load_rules


def extract_filling_instructions(doc: Document) -> dict:
    """提取填写说明。"""
    instructions = {}
    if not doc.tables:
        return instructions

    table = doc.tables[0]
    field_hints = {
        "姓名": (2, 2, ""),
        "性别": (2, 5, ""),
        "出生年月": (2, 8, "xx年xx月"),
        "曾用名": (3, 2, "没有写无"),
        "民族": (3, 5, "X族"),
        "学院年级": (3, 8, "202x级"),
        "所在团支部": (4, 2, "每个班不一样"),
        "何时提出入团申请": (4, 8, "写入团申请书的落款"),
        "现任职务": (5, 2, "没有写无"),
        "谈话人": (6, 2, "每个团支部不一样，都写的是团支书的名字"),
        "谈话时间": (6, 8, "写落款之后的那一天"),
        "支部决议": (9, 2, "谈话时间之后一天"),
    }

    for field_name, (row, col, default_hint) in field_hints.items():
        try:
            cell_text = table.rows[row].cells[col].text.strip()
            if cell_text:
                instructions[field_name] = {
                    "位置": {"行": row, "列": col},
                    "填写说明": cell_text,
                    "默认提示": default_hint,
                }
        except Exception:  # noqa: BLE001
            pass
    return instructions


def generate_enhanced_rules(
    template_file: str | Path,
    existing_rules_file: str | Path | None = None,
) -> tuple[dict, dict]:
    """基于模板生成增强的验证规则。"""
    if existing_rules_file is None:
        existing_rules_file = default_rules_path()

    template_doc = Document(str(template_file))
    instructions = extract_filling_instructions(template_doc)
    existing_rules = load_rules(existing_rules_file)

    rules_dict = {
        "文档类型": existing_rules.doc_type,
        "规则版本": existing_rules.version,
        "说明": existing_rules.description,
        "检查项": [],
    }
    for field in existing_rules.fields:
        item = {
            "字段名": field.field_name,
            "位置": field.location,
            "验证规则": field.rules,
            "错误提示": field.error_hint,
        }
        if field.field_name in instructions:
            item["模板说明"] = instructions[field.field_name]["填写说明"]
            item["填写提示"] = instructions[field.field_name].get("默认提示", "")
        rules_dict["检查项"].append(item)

    enhanced_rules = {
        **rules_dict,
        "模板来源": str(template_file),
        "增强说明": "基于填写模板自动提取的填写要求和说明",
        "时间关系验证": [
            {"验证项": "谈话时间应该在入团申请日期之后", "逻辑": "谈话时间 > 入团申请日期"},
            {"验证项": "支部决议日期应该在谈话时间之后一天", "逻辑": "支部决议日期 = 谈话时间 + 1天"},
        ],
    }
    return enhanced_rules, instructions


def print_template_summary(instructions: dict) -> None:
    """打印模板要求摘要。"""
    print("\n" + "=" * 60)
    print("填写模板要求摘要")
    print("=" * 60)
    for field_name, info in instructions.items():
        print(f"\n【{field_name}】")
        print(f"  填写说明：{info['填写说明']}")
        if info.get("默认提示"):
            print(f"  提示：{info['默认提示']}")


if __name__ == "__main__":
    default_template = Path("examples/示例文档/填写模板.docx")
    template_file = Path(sys.argv[1]) if len(sys.argv) > 1 else default_template

    print("=" * 60)
    print("从填写模板提取规则")
    print("=" * 60)

    enhanced_rules, instructions = generate_enhanced_rules(template_file)
    print_template_summary(instructions)

    output_file = Path("validation_rules_enhanced.json")
    with open(output_file, "w", encoding="utf-8") as f:
        json.dump(enhanced_rules, f, ensure_ascii=False, indent=2)
    print(f"\n增强的验证规则已保存到：{output_file}")

    instructions_file = Path("填写说明.json")
    with open(instructions_file, "w", encoding="utf-8") as f:
        json.dump(instructions, f, ensure_ascii=False, indent=2)
    print(f"填写说明已保存到：{instructions_file}")
