"""批次配置：每轮只改 JSON，不改引擎。"""

from __future__ import annotations

import hashlib
import json
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any


DEFAULT_BLANK_SECTIONS = [
    "分团委审核确认为入团积极分子",
    "分团委审核意见",
    "校团委意见",
]


@dataclass
class LocalRules:
    """院团委/学校本地的可调规则。"""

    blank_sections: list[str] = field(default_factory=lambda: list(DEFAULT_BLANK_SECTIONS))
    branch_resolution_30d: str = "reminder"  # error | reminder | off
    talk_roles: str = "any"  # any | counselor_and_secretary
    talk_interval_days: int = 0  # 0=不检查；只要在培养考察期内即可
    eight_hours_total: float = 8.0
    holiday_policy: str = "strict"
    strict_missing_calendar: bool = True
    graduation_year_check: bool = False
    strict_event_date_format: bool = True
    strict_all_date_tokens: bool = True
    layout_policy: str = "strict"  # strict | relaxed | off
    reserve_fentuan_confirm_workday: bool = True

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> "LocalRules":
        data = data or {}
        return cls(
            blank_sections=list(data.get("blank_sections", DEFAULT_BLANK_SECTIONS)),
            branch_resolution_30d=str(data.get("branch_resolution_30d", "reminder")),
            talk_roles=str(data.get("talk_roles", "any")),
            talk_interval_days=int(data.get("talk_interval_days", 0)),
            eight_hours_total=float(data.get("eight_hours_total", 8.0)),
            holiday_policy=str(data.get("holiday_policy", "strict")),
            strict_missing_calendar=bool(data.get("strict_missing_calendar", True)),
            graduation_year_check=bool(data.get("graduation_year_check", False)),
            strict_event_date_format=bool(data.get("strict_event_date_format", True)),
            strict_all_date_tokens=bool(data.get("strict_all_date_tokens", True)),
            layout_policy=str(data.get("layout_policy", "strict")),
            reserve_fentuan_confirm_workday=bool(
                data.get("reserve_fentuan_confirm_workday", True)
            ),
        )


@dataclass
class ReviewConfig:
    """一轮审查的完整配置。"""

    round_name: str
    rules_profile: str
    roster: Path
    input_dir: Path
    calendar_dir: Path | None
    template: Path | None
    reference: Path | None
    output_dir: Path
    template_map: Path | None = None
    renderer: str = "auto"  # auto | word | libreoffice
    local_rules: LocalRules = field(default_factory=LocalRules)
    calendar_overrides: dict[str, dict[str, Any]] = field(default_factory=dict)
    config_path: Path | None = None

    # ------------------------------------------------------------------
    # 读写
    # ------------------------------------------------------------------
    @classmethod
    def load(cls, path: str | Path) -> "ReviewConfig":
        config_path = Path(path).expanduser().resolve()
        raw = json.loads(config_path.read_text(encoding="utf-8-sig"))
        base = config_path.parent

        def resolve(key: str, default: str | None = None) -> Path | None:
            value = raw.get(key, default)
            if value in (None, ""):
                return None
            p = Path(str(value)).expanduser()
            if not p.is_absolute():
                p = base / p
            return p.resolve()

        roster = resolve("roster")
        input_dir = resolve("input_dir")
        output_dir = resolve("output_dir")
        if roster is None or input_dir is None or output_dir is None:
            raise ValueError("配置缺少 roster / input_dir / output_dir")

        return cls(
            round_name=str(raw.get("round_name", config_path.stem)),
            rules_profile=str(raw.get("rules_profile", "2023")),
            roster=roster,
            input_dir=input_dir,
            calendar_dir=resolve("calendar_dir"),
            template=resolve("template"),
            reference=resolve("reference"),
            output_dir=output_dir,
            template_map=resolve("template_map"),
            renderer=str(raw.get("renderer", "auto")),
            local_rules=LocalRules.from_dict(raw.get("local_rules")),
            calendar_overrides=dict(raw.get("calendar_overrides") or {}),
            config_path=config_path,
        )

    def to_dict(self) -> dict[str, Any]:
        def s(p: Path | None) -> str | None:
            return str(p) if p is not None else None

        return {
            "round_name": self.round_name,
            "rules_profile": self.rules_profile,
            "roster": s(self.roster),
            "input_dir": s(self.input_dir),
            "calendar_dir": s(self.calendar_dir),
            "template": s(self.template),
            "reference": s(self.reference),
            "template_map": s(self.template_map),
            "output_dir": s(self.output_dir),
            "renderer": self.renderer,
            "local_rules": asdict(self.local_rules),
            "calendar_overrides": self.calendar_overrides,
        }

    def save(self, path: str | Path | None = None) -> Path:
        target = Path(path) if path is not None else (self.config_path or Path("review_config.json"))
        target = target.expanduser().resolve()
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(
            json.dumps(self.to_dict(), ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        self.config_path = target
        return target

    def config_hash(self) -> str:
        payload = json.dumps(self.to_dict(), ensure_ascii=False, sort_keys=True).encode("utf-8")
        return hashlib.sha256(payload).hexdigest()[:16]

    def validate(self) -> list[str]:
        """返回缺失/异常项；空列表表示可运行。"""
        problems: list[str] = []
        if not self.roster.exists():
            problems.append(f"名单不存在：{self.roster}")
        if not self.input_dir.exists():
            problems.append(f"待审目录不存在：{self.input_dir}")
        if self.calendar_dir is not None and not self.calendar_dir.exists():
            problems.append(f"校历目录不存在：{self.calendar_dir}")
        if self.template is not None and not self.template.exists():
            problems.append(f"空白模板不存在：{self.template}")
        if self.reference is not None and not self.reference.exists():
            problems.append(f"参考范本不存在：{self.reference}")
        if self.template_map is not None and not self.template_map.exists():
            problems.append(f"锚点地图不存在：{self.template_map}")
        if self.rules_profile not in ("2023", "2026"):
            problems.append(f"未知 rules_profile：{self.rules_profile}（应为 2023 或 2026）")
        if self.renderer not in ("auto", "word", "libreoffice"):
            problems.append(f"未知 renderer：{self.renderer}（应为 auto/word/libreoffice）")
        return problems


def default_config(work_dir: str | Path) -> ReviewConfig:
    """生成 26 秋默认配置；以后每轮复制改路径即可。"""
    work = Path(work_dir).expanduser().resolve()
    template = work / "入团积极分子＋发展对象推优" / "入团积极分子" / "附件：入团申请人团前培养考察表.docx"
    reference = work / "【参考优格式秀范例】2025年11月入团考查表德语232班张三.docx"
    return ReviewConfig(
        round_name="26秋",
        rules_profile="2023",
        roster=work / "roster.xlsx",
        input_dir=work / "pending_docs",
        calendar_dir=work / "校历",
        template=template,
        reference=reference,
        output_dir=work / "审查输出",
        renderer="auto",
        calendar_overrides={
            "2025-2026-1": {
                "start": "2025-09-08",
                "winter_vacation": ["2026-01-19", "2026-03-01"],
            },
            "2025-2026-2": {
                "start": "2026-03-02",
                "summer_vacation": ["2026-07-13", "2026-09-06"],
            },
            "2026-2027-1": {
                "start": "2026-09-07",
                "winter_vacation": ["2027-01-18", "2027-03-01"],
            },
        },
    )


def init_config(work_dir: str | Path, config_path: str | Path | None = None) -> Path:
    """生成默认配置（非交互）；返回配置文件路径。"""
    work = Path(work_dir).expanduser().resolve()
    config = default_config(work)
    target = Path(config_path) if config_path is not None else work / "review_config.json"
    return config.save(target)
