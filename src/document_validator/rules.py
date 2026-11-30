"""验证规则加载与数据结构。"""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Optional

from document_validator.core import default_rules_path


@dataclass
class FieldRule:
    """单个字段的验证规则。"""

    field_name: str
    location: dict[str, Any]
    rules: dict[str, Any]
    error_hint: str = ""
    template_hint: str = ""
    filling_hint: str = ""

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "FieldRule":
        return cls(
            field_name=data.get("字段名", ""),
            location=data.get("位置", {}),
            rules=data.get("验证规则", {}),
            error_hint=data.get("错误提示", ""),
            template_hint=data.get("模板说明", ""),
            filling_hint=data.get("填写提示", ""),
        )


@dataclass
class RuleSet:
    """完整规则集。"""

    doc_type: str
    version: str
    description: str
    fields: list[FieldRule] = field(default_factory=list)
    extra: dict[str, Any] = field(default_factory=dict)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "RuleSet":
        fields = [FieldRule.from_dict(item) for item in data.get("检查项", [])]
        extra = {
            key: value
            for key, value in data.items()
            if key not in ("文档类型", "规则版本", "说明", "检查项")
        }
        return cls(
            doc_type=data.get("文档类型", ""),
            version=data.get("规则版本", ""),
            description=data.get("说明", ""),
            fields=fields,
            extra=extra,
        )


def load_rules(path: str | Path | None = None) -> RuleSet:
    """从 JSON 文件加载规则集。"""
    if path is None:
        path = default_rules_path()
    path = Path(path)
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)
    return RuleSet.from_dict(data)


def save_rules(rules: RuleSet, path: str | Path) -> None:
    """将规则集保存为 JSON 文件。"""
    data = {
        "文档类型": rules.doc_type,
        "规则版本": rules.version,
        "说明": rules.description,
        "检查项": [
            {
                "字段名": field.field_name,
                "位置": field.location,
                "验证规则": field.rules,
                "错误提示": field.error_hint,
                "模板说明": field.template_hint,
                "填写提示": field.filling_hint,
            }
            for field in rules.fields
        ],
        **rules.extra,
    }
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
