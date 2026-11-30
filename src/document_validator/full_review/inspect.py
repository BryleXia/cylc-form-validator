"""模板结构检查/锚点地图生成（dv-review inspect-template / map-template）。"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from docx import Document

from document_validator.full_review.anchor_map import TemplateMap, default_template_map
from document_validator.full_review.locator import FieldLocator
from document_validator.full_review.sections import (
    locate_sections,
    parse_talk_entry,
)
from document_validator.full_review.tablegrid import TableGrid, select_form_table


def _load_grid(template_path: str | Path, template: TemplateMap) -> TableGrid:
    doc = Document(str(template_path))
    headers = [alias for spec in template.sections.values() for alias in spec.aliases]
    selection = select_form_table(doc, headers)
    if selection is None:
        raise ValueError("文档里没有表格，无法生成锚点地图")
    return selection.grid


def inspect_template(template_path: str | Path) -> dict[str, Any]:
    """返回模板的结构/锚点/字段诊断，供人工核对。"""
    template = default_template_map()
    grid = _load_grid(template_path, template)
    locator = FieldLocator(grid, template)
    layout = locate_sections(Document(str(template_path)), template=template)

    sections = {}
    for key, section in locator.index.sections.items():
        sections[key] = {
            "header": section.header.text if section.header else "",
            "row": section.header.row if section.header else None,
            "start": section.start,
            "end": section.end,
            "ambiguous": section.ambiguous,
        }

    fields = {}
    for key, result in locator.fields().items():
        fields[key] = {
            "status": result.status,
            "text": result.text,
            "anchor": result.anchor.address if result.anchor else "",
            "cell": result.cell.address if result.cell else "",
            "detail": result.detail,
            "confidence": result.confidence,
        }

    header = locator.column_header("eight_hours")
    eight_rows = locator.table_rows("eight_hours")
    talks = []
    for cell in locator.blocks("talks"):
        entry = parse_talk_entry(cell.text, cell.row)
        talks.append(
            {
                "row": cell.row,
                "placeholder": entry.is_placeholder,
                "date": entry.date_text,
                "talker": entry.talker_name,
                "content": entry.content[:80],
            }
        )

    return {
        "template": str(Path(template_path).resolve()),
        "fingerprint": grid.fingerprint(),
        "sections": sections,
        "fields": fields,
        "eight_hours": {
            "column_header_row": header.row if header else None,
            "columns": header.columns if header else {},
            "rows": [
                {
                    "row": raw.row,
                    "values": raw.values,
                }
                for raw in eight_rows
            ],
        },
        "talk_blocks": talks,
        "missing_sections": layout.missing_sections,
        "table": {
            "rows": grid.rows,
            "cols": grid.cols,
            "visible_counts": [len(row) for row in grid.visible],
        },
    }


def write_template_map(template_path: str | Path, output_path: str | Path) -> Path:
    """从模板生成可编辑的锚点地图 JSON（不含个人数据）。"""
    template = default_template_map()
    grid = _load_grid(template_path, template)
    template.fingerprint = grid.fingerprint()
    template.profile = f"template-{grid.rows}x{grid.cols}"
    return template.save(output_path)


def format_inspection(data: dict[str, Any]) -> str:
    lines = [
        "模板结构检查",
        "=" * 60,
        f"文件：{data['template']}",
        f"表格：{data['table']['rows']} 行 × {data['table']['cols']} 列",
        f"可见单元格数：{data['table']['visible_counts']}",
        "",
        "章节：",
    ]
    for key, section in data["sections"].items():
        lines.append(
            f"  - {key}: row={section['row']} start={section['start']} end={section['end']} "
            f"header={section['header']!r}"
        )
    lines.append("")
    lines.append("字段：")
    for key, field in data["fields"].items():
        lines.append(
            f"  - {key}: {field['status']} anchor={field['anchor']} "
            f"cell={field['cell']} text={field['text'][:40]!r}"
        )
    lines.append("")
    lines.append("8 学时：")
    eight = data["eight_hours"]
    lines.append(f"  列标题行：{eight['column_header_row']} 列：{eight['columns']}")
    for row in eight["rows"]:
        lines.append(f"  - 第 {row['row'] + 1} 行：{row['values']}")
    lines.append("")
    lines.append("谈心谈话块：")
    for block in data["talk_blocks"]:
        lines.append(
            f"  - 第 {block['row'] + 1} 行 placeholder={block['placeholder']} "
            f"date={block['date']!r} talker={block['talker']!r} content={block['content']!r}"
        )
    if data["missing_sections"]:
        lines.append("")
        lines.append("缺失/异常：" + "、".join(data["missing_sections"]))
    return "\n".join(lines)
