"""锚点地图：字段 = 标签锚点 + 作用域 + 相对关系 + 解析器。

地图是数据，不是代码。换模板时优先改/重生成地图，不改引擎。
"""

from __future__ import annotations

import json
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any


@dataclass(frozen=True)
class FieldSpec:
    key: str
    aliases: tuple[str, ...]
    scope: str = "top"  # top | positive | eight_hours | talks | development | table
    relation: str = "inline_or_right"
    parser: str = "text"
    secondary_anchors: tuple[str, ...] = ()
    fallback_relation: str = ""
    max_distance: int = 2
    count: int = 1
    required: bool = True
    shape: str = "label"  # label | wide_label | value_block | section_title | full_width

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "FieldSpec":
        return cls(
            key=str(data["key"]),
            aliases=tuple(data.get("aliases") or ()),
            scope=str(data.get("scope", "top")),
            relation=str(data.get("relation", "inline_or_right")),
            parser=str(data.get("parser", "text")),
            secondary_anchors=tuple(data.get("secondary_anchors") or ()),
            fallback_relation=str(data.get("fallback_relation", "")),
            max_distance=int(data.get("max_distance", 2)),
            count=int(data.get("count", 1)),
            required=bool(data.get("required", True)),
            shape=str(data.get("shape", "label")),
        )


@dataclass(frozen=True)
class SectionSpec:
    key: str
    aliases: tuple[str, ...]
    shape: str = "section_title"
    columns: tuple[str, ...] = ()
    header_scan_max: int = 5
    signature_anchors: tuple[str, ...] = ()
    labels: tuple[str, ...] = ()

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "SectionSpec":
        return cls(
            key=str(data["key"]),
            aliases=tuple(data.get("aliases") or ()),
            shape=str(data.get("shape", "section_title")),
            columns=tuple(data.get("columns") or ()),
            header_scan_max=int(data.get("header_scan_max", 5)),
            signature_anchors=tuple(data.get("signature_anchors") or ()),
            labels=tuple(data.get("labels") or ()),
        )


@dataclass
class TemplateMap:
    version: int = 1
    profile: str = "bisu-default"
    fields: dict[str, FieldSpec] = field(default_factory=dict)
    sections: dict[str, SectionSpec] = field(default_factory=dict)
    fingerprint: dict[str, Any] = field(default_factory=dict)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "TemplateMap":
        fields = {}
        for item in data.get("fields") or []:
            spec = FieldSpec.from_dict(item)
            fields[spec.key] = spec
        sections = {}
        for key, item in (data.get("sections") or {}).items():
            payload = dict(item)
            payload.setdefault("key", key)
            spec = SectionSpec.from_dict(payload)
            sections[spec.key] = spec
        return cls(
            version=int(data.get("version", 1)),
            profile=str(data.get("profile", "bisu-default")),
            fields=fields,
            sections=sections,
            fingerprint=dict(data.get("fingerprint") or {}),
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "version": self.version,
            "profile": self.profile,
            "fingerprint": self.fingerprint,
            "fields": [
                {
                    "key": spec.key,
                    "aliases": list(spec.aliases),
                    "scope": spec.scope,
                    "relation": spec.relation,
                    "parser": spec.parser,
                    "secondary_anchors": list(spec.secondary_anchors),
                    "fallback_relation": spec.fallback_relation,
                    "max_distance": spec.max_distance,
                    "count": spec.count,
                    "required": spec.required,
                    "shape": spec.shape,
                }
                for spec in self.fields.values()
            ],
            "sections": {
                key: {
                    "aliases": list(spec.aliases),
                    "shape": spec.shape,
                    "columns": list(spec.columns),
                    "header_scan_max": spec.header_scan_max,
                    "signature_anchors": list(spec.signature_anchors),
                    "labels": list(spec.labels),
                }
                for key, spec in self.sections.items()
            },
        }

    def save(self, path: str | Path) -> Path:
        target = Path(path)
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(
            json.dumps(self.to_dict(), ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        return target

    @classmethod
    def load(cls, path: str | Path) -> "TemplateMap":
        return cls.from_dict(json.loads(Path(path).read_text(encoding="utf-8-sig")))


def default_template_map() -> TemplateMap:
    """BISU 培养考察表通用锚点地图（31×11/28×10/列数变体共用）。"""
    fields = {
        "name": FieldSpec("name", ("姓名", "姓 名"), "top", "inline_or_right", "text"),
        "gender": FieldSpec("gender", ("性别", "性 别"), "top", "inline_or_right", "text"),
        "birth": FieldSpec("birth", ("出生年月",), "top", "inline_or_right", "year_month"),
        "used_name": FieldSpec("used_name", ("曾用名",), "top", "inline_or_right", "text"),
        "ethnicity": FieldSpec("ethnicity", ("民族", "民 族"), "top", "inline_or_right", "text"),
        "grade": FieldSpec("grade", ("学院年级",), "top", "inline_or_right", "text"),
        "branch": FieldSpec("branch", ("所在团支部",), "top", "inline_or_right", "text"),
        "apply": FieldSpec("apply", ("何时提出入团申请",), "top", "inline_or_right", "text"),
        "position": FieldSpec("position", ("现任职务",), "top", "inline_or_right", "text"),
        "talker": FieldSpec(
            "talker", ("谈话人",), "top", "inline_or_right", "text",
            secondary_anchors=("申请人谈话",), shape="wide_label",
        ),
        "talk_time": FieldSpec(
            "talk_time", ("谈话时间",), "top", "inline_or_right", "text",
            secondary_anchors=("申请人谈话",), shape="wide_label",
        ),
        "talk_record": FieldSpec(
            "talk_record", ("谈话人签字",), "top", "containing_cell", "text",
            secondary_anchors=("申请人谈话",), fallback_relation="last_row_right",
            shape="any",
        ),
        "contacts": FieldSpec(
            "contacts", ("培养联系人信息", "培养联系人"), "positive", "rows_right", "contact",
            count=2,
        ),
        "branch_resolution": FieldSpec(
            "branch_resolution", ("支部决议",), "positive", "block_right", "text",
        ),
        "confirmation": FieldSpec(
            "confirmation", ("分团委审核确认为入团积极分子",), "positive", "block_right", "text",
        ),
        "development_reason": FieldSpec(
            "development_reason", ("团支部推荐理由",), "development", "block_right", "text",
        ),
        "development_fentuan": FieldSpec(
            "development_fentuan", ("分团委审核意见",), "development", "block_right", "text",
        ),
        "development_xiaotuan": FieldSpec(
            "development_xiaotuan", ("校团委意见",), "development", "block_right", "text",
        ),
    }
    sections = {
        "positive": SectionSpec(
            "positive", ("入团积极分子确认及培养", "入团积极分子确认及培养情况")
        ),
        "eight_hours": SectionSpec(
            "eight_hours",
            ("8学时团前教育情况", "8 学时团前教育情况", "8学时团前教育"),
            columns=("时间", "地点", "内容", "学时", "证明人"),
        ),
        "talks": SectionSpec(
            "talks",
            ("谈心谈话情况", "谈心谈话记录"),
            signature_anchors=("谈话人：", "签字：", "日期："),
        ),
        "development": SectionSpec(
            "development",
            ("发展对象确立意见", "发展对象确立意见（一）"),
            labels=("团支部推荐理由", "分团委审核意见", "校团委意见"),
        ),
    }
    return TemplateMap(fields=fields, sections=sections)


# 兼容“想直接改默认地图”的调用
DEFAULT_TEMPLATE_MAP = default_template_map()
