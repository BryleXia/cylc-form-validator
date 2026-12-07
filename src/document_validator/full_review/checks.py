"""发展对象材料全量审查：字段、日期、签名、空白栏、8学时、谈心谈话、发展对象。"""

from __future__ import annotations

import re
import tempfile
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Iterable

from docx import Document

from document_validator.core import (
    add_months,
    find_cell_by_label,
    format_chinese_date,
    parse_date_full,
    parse_date_year_month,
    safe_load_docx,
)
from document_validator.full_review.config import ReviewConfig
from document_validator.full_review.datefmt import find_date_tokens, validate_event_date_text
from document_validator.full_review.holidays import HolidayCalendar
from document_validator.full_review.layout import (
    LayoutResult,
    inspect_layout,
    layout_summary,
    render_docx_to_pdf,
)
from document_validator.full_review.anchor_map import TemplateMap, default_template_map
from document_validator.full_review.locator import FieldLocator
from document_validator.full_review.roster import (
    RosterEntry,
    class_token,
    find_entry,
    load_roster,
    normalize_name,
)
from document_validator.full_review.rules_catalog import resolve_rule_id
from document_validator.full_review.sections import (
    SectionLayout,
    is_blank_template_text,
    locate_sections,
    normalize,
    parse_hours,
    parse_signature_info,
)
from document_validator.full_review.tablegrid import TableGrid, select_form_table


# ---------------------------------------------------------------------------
# 规则 profile
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class RuleProfile:
    name: str
    allow_video_class: bool
    require_new_registration_form: bool = False


PROFILES = {
    "2023": RuleProfile("2023", allow_video_class=False),
    "2026": RuleProfile("2026", allow_video_class=True, require_new_registration_form=True),
}


def get_profile(name: str) -> RuleProfile:
    return PROFILES.get(str(name), PROFILES["2023"])


def _as_date(value: Any) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return None


def _is_placeholder_contact(text: str) -> bool:
    rest = text
    for key in ("姓名：", "联系方式：", "职务："):
        rest = rest.replace(key, "")
    return normalize(rest) == ""


# ---------------------------------------------------------------------------
# 数据模型
# ---------------------------------------------------------------------------

@dataclass
class Issue:
    severity: str  # hard | reminder | manual
    section: str
    message: str
    current: str = ""
    suggestion: str = ""
    source: str = ""
    rule_id: str = ""


@dataclass
class PersonResult:
    entry: RosterEntry
    docx_path: Path | None = None
    issues: list[Issue] = field(default_factory=list)
    dates: dict[str, str] = field(default_factory=dict)
    eight_hours_total: float = 0.0
    talk_count: int = 0
    talk_interval_days: int | None = None
    layout: LayoutResult | None = None
    error: str = ""

    def add(self, issue: Issue) -> None:
        if not issue.rule_id:
            issue.rule_id = resolve_rule_id(issue.section, issue.message)
        self.issues.append(issue)

    @property
    def hard_issues(self) -> list[Issue]:
        return [i for i in self.issues if i.severity == "hard"]

    @property
    def reminders(self) -> list[Issue]:
        return [i for i in self.issues if i.severity == "reminder"]

    @property
    def manuals(self) -> list[Issue]:
        return [i for i in self.issues if i.severity == "manual"]

    @property
    def hard_count(self) -> int:
        return len(self.hard_issues)

    @property
    def reminder_count(self) -> int:
        return len(self.reminders)

    @property
    def manual_count(self) -> int:
        return len(self.manuals)

    @property
    def status(self) -> str:
        if self.docx_path is None:
            return "缺失"
        if self.hard_count:
            return "需修改"
        if self.manual_count:
            return "需人工复核"
        return "通过"


@dataclass
class BatchResult:
    config: ReviewConfig
    results: list[PersonResult]
    extras: list[Path]
    skipped: list[Path]
    unreadable: list[Path]
    started_at: datetime
    finished_at: datetime
    tool_version: str
    config_hash: str
    roster_total: int = 0

    @property
    def total(self) -> int:
        return len(self.results)

    @property
    def passed(self) -> int:
        return sum(1 for r in self.results if r.status == "通过")

    @property
    def needs_fix(self) -> int:
        return sum(1 for r in self.results if r.status == "需修改")

    @property
    def needs_manual(self) -> int:
        return sum(1 for r in self.results if r.status == "需人工复核")

    @property
    def missing(self) -> int:
        return sum(1 for r in self.results if r.status == "缺失")


# ---------------------------------------------------------------------------
# 审查器
# ---------------------------------------------------------------------------

class Reviewer:
    def __init__(self, config: ReviewConfig):
        self.config = config
        self.entries = load_roster(config.roster)
        self.holiday = HolidayCalendar(
            config.calendar_overrides,
            strict_missing_calendar=config.local_rules.strict_missing_calendar,
        )
        self.profile = get_profile(config.rules_profile)
        self.template = default_template_map()
        if config.template_map is not None and config.template_map.exists():
            self.template = TemplateMap.load(config.template_map)

    # ------------------------------------------------------------------
    # 批次
    # ------------------------------------------------------------------
    def review_all(self, limit: int | None = None) -> BatchResult:
        started = datetime.now()
        files = self._discover_docx(self.config.input_dir)
        skipped = self._discover_unsupported(self.config.input_dir)
        by_name, unreadable = self._index_docx(files)

        results: list[PersonResult] = []
        matched: set[Path] = set()
        entries = self.entries[:limit] if limit else self.entries
        for entry in entries:
            path = by_name.get(normalize_name(entry.name))
            if path is None:
                path = self._match_by_filename(entry, files)
            if path is None:
                results.append(
                    PersonResult(
                        entry=entry,
                        issues=[
                            Issue(
                                "hard",
                                "名单",
                                "未找到对应 docx",
                                suggestion="请确认该同学是否已提交；文件名或文档内姓名需与名单一致",
                                source="名单核对",
                            )
                        ],
                    )
                )
                continue
            matched.add(path)
            results.append(self.review_person(entry, path))

        extras = [p for p in files if p not in matched]
        if limit is not None:
            # 调试模式：只审前 N 人时，多余文件仍按完整名单判断
            all_matched: set[Path] = set()
            for entry in self.entries:
                path = by_name.get(normalize_name(entry.name))
                if path is None:
                    path = self._match_by_filename(entry, files)
                if path is not None:
                    all_matched.add(path)
            extras = [p for p in files if p not in all_matched]
        return BatchResult(
            config=self.config,
            results=results,
            extras=extras,
            skipped=skipped,
            unreadable=unreadable,
            started_at=started,
            finished_at=datetime.now(),
            tool_version=_tool_version(),
            config_hash=self.config.config_hash(),
            roster_total=len(self.entries),
        )

    def calibrate(self, paths: Iterable[str | Path], skip_layout: bool = False) -> list[PersonResult]:
        results: list[PersonResult] = []
        expanded: list[Path] = []
        for raw in paths:
            path = Path(raw)
            if path.is_dir():
                expanded.extend(
                    p for p in sorted(path.rglob("*.docx")) if not p.name.startswith("~$")
                )
            elif path.exists() and path.suffix.lower() == ".docx":
                expanded.append(path)
        for path in expanded:
            entry = RosterEntry(
                index=0,
                class_name="",
                name=path.stem,
                grade_text="",
                active_date=None,
            )
            results.append(
                self.review_person(
                    entry, path, skip_roster=True, skip_layout=skip_layout
                )
            )
        return results

    # ------------------------------------------------------------------
    # 发现/索引
    # ------------------------------------------------------------------
    @staticmethod
    def _discover_docx(root: str | Path) -> list[Path]:
        root = Path(root)
        if not root.exists():
            return []
        if root.is_file() and root.suffix.lower() == ".docx":
            return [root]
        files: list[Path] = []
        for path in root.rglob("*.docx"):
            if path.name.startswith("~$"):
                continue
            files.append(path)
        return sorted(files)

    @staticmethod
    def _discover_unsupported(root: str | Path) -> list[Path]:
        root = Path(root)
        if not root.exists() or root.is_file():
            return []
        return sorted(
            p for p in root.rglob("*")
            if p.is_file() and p.suffix.lower() in (".doc", ".pdf", ".wps", ".rtf")
        )

    def _index_docx(self, files: list[Path]) -> tuple[dict[str, Path], list[Path]]:
        by_name: dict[str, Path] = {}
        unreadable: list[Path] = []
        for path in files:
            doc = safe_load_docx(path)
            if doc is None or not doc.tables:
                unreadable.append(path)
                continue
            template = default_template_map()
            headers = [
                alias for spec in template.sections.values() for alias in spec.aliases
            ]
            selection = select_form_table(doc, headers)
            if selection is None:
                unreadable.append(path)
                continue
            name = find_cell_by_label(selection.grid.table, ["姓名"]) or ""
            key = normalize_name(name)
            if key:
                by_name.setdefault(key, path)
        return by_name, unreadable

    @staticmethod
    def _match_by_filename(entry: RosterEntry, files: list[Path]) -> Path | None:
        target = normalize_name(entry.name)
        for path in files:
            if target and target in normalize_name(path.stem):
                return path
        return None

    # ------------------------------------------------------------------
    # 单文档
    # ------------------------------------------------------------------
    def review_person(
        self,
        entry: RosterEntry,
        docx_path: str | Path,
        skip_roster: bool = False,
        skip_layout: bool = False,
    ) -> PersonResult:
        path = Path(docx_path)
        result = PersonResult(entry=entry, docx_path=path)
        doc = safe_load_docx(path)
        if doc is None or not doc.tables:
            result.error = "无法读取文档或没有表格"
            result.add(
                Issue(
                    "hard",
                    "文件",
                    "无法读取文档或文档中没有表格",
                    current=path.name,
                    suggestion="请确认文件未损坏，另存为 .docx 后重新提交",
                    source="文件检查",
                )
            )
            return result

        table = doc.tables[0]
        sections = locate_sections(doc, template=self.template)
        if sections.missing_sections:
            result.add(
                Issue(
                    "hard",
                    "版式",
                    "无法定位以下章节：" + "、".join(sections.missing_sections),
                    suggestion="请使用院团委提供的空白模板，不要删除/重命名章节标题",
                    source="模板/版式检查",
                )
            )

        values = self._extract_values(table, sections)
        self._check_anchor_issues(values, result)
        self._check_wording(sections, str(values.get("name", "")), result)
        self._check_punctuation(sections, result)
        self._check_basic(entry, values, result, skip_roster)
        apply_dt = self._check_application_talk(values, result)
        branch_dt = self._check_branch_resolution(values, apply_dt, result)
        confirm_dt: date | None = None
        if branch_dt and self.config.local_rules.reserve_fentuan_confirm_workday:
            confirm_dt = self.holiday.next_allowed_workday(branch_dt)
            result.dates["分团委最早确认日期"] = format_chinese_date(confirm_dt)
        self._check_contacts(values, result)
        self._check_confirmation_blank(sections, result)
        self._check_eight_hours(
            sections.eight_hours,
            entry,
            values,
            result,
            branch_date=branch_dt,
            confirm_date=confirm_dt,
        )
        self._check_talks(
            sections.talks,
            entry,
            values,
            result,
            start_date=branch_dt,
            confirm_date=confirm_dt,
        )
        self._check_development(
            sections,
            entry,
            values,
            result,
            skip_roster=skip_roster,
            start_date=branch_dt,
            confirm_date=confirm_dt,
        )

        if not skip_layout:
            self._check_layout(path, result)
        return result

    # ------------------------------------------------------------------
    # 称呼
    # ------------------------------------------------------------------
    def _check_wording(
        self, sections: SectionLayout, applicant_name: str, result: PersonResult
    ) -> None:
        """指代被推荐人时必须用“同志”，不能写“该同学/姓名同学”等。

        “与同学相处”“帮助同学”“同学们”这类泛指同学可以保留；
        其余不确定的“同学”出现给人工复核，不直接判死。
        """
        grid = sections.grid
        if grid is None:
            return
        name = str(applicant_name or "").strip()
        hard_prefixes = ("该", "此", "这位", "申请人", "本人")
        generic_prefixes = (
            "与", "和", "跟", "同", "帮助", "关心", "团结", "服务",
            "带领", "带动", "影响", "身边", "团员", "老师", "各位",
            "帮扶", "照顾", "爱护", "尊重", "理解", "包容", "善待",
            "全体", "班级", "年级", "院系", "其他", "很多", "一些",
            "部分", "广大", "青年", "学生",
        )
        generic_suffixes = (
            "们", "相处", "关系", "之间", "交流", "合作", "互", "中",
            "里", "面前", "眼里", "心中", "评价", "认可", "支持",
            "信任", "欢迎", "喜爱", "拥护", "称赞", "学习", "生活",
            "活动", "工作",
        )
        for cell in grid.visible_cells():
            text = cell.text or ""
            hard_hits: list[str] = []
            manual_hits: list[str] = []
            for match in re.finditer("同学", text):
                start = match.start()
                end = match.end()
                prefix = text[max(0, start - 12):start]
                suffix = text[end:end + 8]
                snippet = " ".join(
                    text[max(0, start - 18): min(len(text), end + 18)].split()
                )
                if any(prefix.endswith(p) for p in hard_prefixes) or (
                    name and prefix.endswith(name)
                ):
                    hard_hits.append(snippet)
                    continue
                if any(prefix.endswith(p) for p in generic_prefixes) or any(
                    suffix.startswith(s) for s in generic_suffixes
                ):
                    continue
                manual_hits.append(snippet)
            if hard_hits:
                result.add(
                    Issue(
                        "hard",
                        "称呼",
                        f"指代被推荐人时必须用“同志”，不能写“同学”（本格 {len(hard_hits)} 处）",
                        current="；".join(hard_hits[:3]),
                        suggestion="把指代被推荐人的“同学”改为“同志”；与同学相处等泛指同学可保留",
                        source="院团委新要求：称被推荐人用同志",
                    )
                )

    def _check_punctuation(self, sections: SectionLayout, result: PersonResult) -> None:
        """检查明显误输入的标点异常（如“该同志，”多余逗号或连续重复标点）。"""
        grid = sections.grid
        if grid is None:
            return
        for cell in grid.visible_cells():
            text = cell.text or ""
            hits = [
                " ".join(
                    text[max(0, m.start() - 8) : min(len(text), m.end() + 12)].split()
                )
                for m in re.finditer(r"该同志[，,]|，，|。。|、、", text)
            ]
            if hits:
                result.add(
                    Issue(
                        "hard",
                        "标点",
                        f"正文中存在标点异常（如“该同志，”多余逗号或连续重复标点，本格 {len(hits)} 处）",
                        current="；".join(hits[:3]),
                        suggestion="删除多余逗号或重复标点",
                        source="校团委审核要求",
                    )
                )

    # ------------------------------------------------------------------
    # 字段提取
    # ------------------------------------------------------------------
    def _check_anchor_issues(self, values: dict[str, Any], result: PersonResult) -> None:
        labels = {
            "name": "姓名",
            "gender": "性别",
            "birth": "出生年月",
            "used_name": "曾用名",
            "ethnicity": "民族",
            "grade": "学院年级",
            "branch": "所在团支部",
            "apply": "何时提出入团申请",
            "position": "现任职务",
            "talker": "谈话人",
            "talk_time": "谈话时间",
            "talk_record": "申请人谈话",
            "contacts": "培养联系人",
        }
        for key, status in (values.get("_status") or {}).items():
            label = labels.get(key, key)
            if status == "anchor_missing":
                result.add(
                    Issue(
                        "hard",
                        "版式",
                        f"找不到字段标签“{label}”，版式可能被改动",
                        suggestion="请使用院团委模板；或用 dv-review inspect-template 核对锚点",
                        source="锚点地图/版式检查",
                    )
                )
            elif status == "ambiguous":
                result.add(
                    Issue(
                        "manual",
                        "版式",
                        f"找到多个“{label}”标签，无法确定取值位置",
                        suggestion="请人工确认，或把模板/文档发给开发者补锚点",
                        source="锚点地图/版式检查",
                    )
                )

    def _extract_values(self, table: Any, sections: SectionLayout) -> dict[str, Any]:
        grid = sections.grid or TableGrid.from_table(table)
        locator = FieldLocator(grid, self.template)
        field_names = (
            "name", "gender", "birth", "used_name", "ethnicity", "grade",
            "branch", "apply", "position", "talker", "talk_time", "talk_record",
            "contacts",
        )
        fields = {name: locator.field(name) for name in field_names}
        values: dict[str, Any] = {
            name: result.text for name, result in fields.items()
        }
        values["contacts"] = list(fields["contacts"].items) or ["", ""]
        values["branch_resolution"] = (
            sections.branch_resolution_text
            or locator.field("branch_resolution").text
        )
        values["confirmation"] = (
            sections.confirmation_text or locator.field("confirmation").text
        )
        values["development"] = (
            sections.development_text or locator.field("development_reason").text
        )
        values["fentuan_review"] = (
            sections.fentuan_review_text
            or locator.field("development_fentuan").text
        )
        values["xiaotuan_review"] = (
            sections.xiaotuan_review_text
            or locator.field("development_xiaotuan").text
        )
        # 供检查层区分“锚点缺失/版式变了”和“字段为空”
        values["_status"] = {name: result.status for name, result in fields.items()}
        values["_anchor"] = {name: result.anchor for name, result in fields.items()}
        return values

    @staticmethod
    def _normalize_branch_core(text: str) -> str:
        s = re.sub(r"\s+", "", str(text or ""))
        s = re.sub(r"^(?:北京共青团系统|共青团系统|北京共青团|智慧团建)", "", s)
        s = re.sub(r"(?<!葡萄)葡语", "葡萄牙语", s)
        s = re.sub(r"(?<!西班)西语", "西班牙语", s)
        s = re.sub(r"(?<!意大)意语", "意大利语", s)
        s = re.sub(r"(?<!阿拉)阿语", "阿拉伯语", s)
        s = re.sub(r"(?:班|级)?团支部$", "", s)
        s = re.sub(r"[班级]$", "", s)
        return s

    # ------------------------------------------------------------------
    # 基础信息
    # ------------------------------------------------------------------
    def _check_basic(
        self,
        entry: RosterEntry,
        values: dict[str, Any],
        result: PersonResult,
        skip_roster: bool,
    ) -> None:
        name = str(values["name"]).strip()
        if not name:
            result.add(Issue("hard", "姓名", "姓名不能为空", source="院团委表单要求"))
        else:
            if len(name) < 2 or len(name) > 10:
                result.add(
                    Issue("hard", "姓名", "姓名长度应为 2-10 个字符", current=name, source="院团委表单要求")
                )
            if re.search(r"[（(）)]", name):
                result.add(
                    Issue("hard", "姓名", "姓名不能包含括号", current=name, source="院团委表单要求")
                )
            if not skip_roster and normalize_name(name) != normalize_name(entry.name):
                result.add(
                    Issue(
                        "hard",
                        "姓名",
                        "文档内姓名与 15 人名单不一致",
                        current=f"文档：{name}；名单：{entry.name}",
                        suggestion="请核对姓名，确保与名单完全一致",
                        source="名单核对",
                    )
                )

        gender = str(values["gender"]).strip()
        if gender not in ("男", "女"):
            result.add(
                Issue("hard", "性别", "性别必须填写“男”或“女”", current=gender, source="院团委表单要求")
            )

        birth = str(values["birth"]).strip()
        self._check_birth(birth, values.get("apply", ""), result)

        used = str(values["used_name"]).strip()
        if not used:
            result.add(
                Issue("hard", "曾用名", "曾用名不能为空；没有曾用名请填“无”", source="院团委表单要求")
            )

        ethnicity = str(values["ethnicity"]).strip()
        if not ethnicity:
            result.add(Issue("hard", "民族", "民族不能为空", source="PDF批注/院团委表单"))
        elif any(x in ethnicity for x in ("学院", "年级", "专业")):
            result.add(
                Issue(
                    "hard",
                    "民族",
                    "民族填写到了错误的栏位",
                    current=ethnicity,
                    suggestion="请把民族填到“民族”栏",
                    source="PDF批注/院团委表单",
                )
            )
        elif not ethnicity.endswith("族"):
            result.add(
                Issue(
                    "hard",
                    "民族",
                    "民族必须以“族”结尾",
                    current=ethnicity,
                    suggestion=f"应改为“{ethnicity}族”",
                    source="PDF批注/院团委表单",
                )
            )

        grade = str(values["grade"]).strip()
        if not grade:
            result.add(Issue("hard", "学院年级", "学院年级不能为空", source="院团委表单要求"))
        else:
            m = re.search(r"(\d{4})\s*级", grade)
            has_college = bool(re.search(r"[\u4e00-\u9fff]+(?:学院|系|学部|书院|研究院)", grade))
            if not m:
                result.add(
                    Issue(
                        "hard",
                        "学院年级",
                        "学院年级格式应为“XX学院2025级”（需包含学院名称和四位年份）",
                        current=grade,
                        source="院团委表单要求",
                    )
                )
            elif not has_college:
                result.add(
                    Issue(
                        "hard",
                        "学院年级",
                        "学院年级缺少学院名称，需填写完整（如“XX学院2025级”）",
                        current=grade,
                        suggestion="补全学院名称，例如“XX学院2025级”",
                        source="校团委审核要求",
                    )
                )

        branch = str(values["branch"]).strip()
        if not branch:
            result.add(Issue("hard", "所在团支部", "所在团支部不能为空", source="院团委表单要求"))
        else:
            if "团支部" not in branch:
                if "支部" in branch:
                    result.add(
                        Issue(
                            "reminder",
                            "所在团支部",
                            "建议写完整“XX班团支部”，不要只写“XX支部”",
                            current=branch,
                            source="PDF批注/院团委表单",
                        )
                    )
                else:
                    result.add(
                        Issue(
                            "hard",
                            "所在团支部",
                            "所在团支部应包含“团支部”字样",
                            current=branch,
                            source="PDF批注/院团委表单",
                        )
                    )
            if re.search(r"北京共青团|共青团系统|系统|智慧团建", branch):
                result.add(
                    Issue(
                        "hard",
                        "所在团支部",
                        "所在团支部名称包含多余的系统前缀，请填写规范的班级团支部名称",
                        current=branch,
                        suggestion="删除“北京共青团系统”等系统前缀，如“意语251班团支部”",
                        source="校团委审核要求",
                    )
                )
            dev_text = str(values.get("development", ""))
            dev_match = re.search(r"经([\u4e00-\u9fff0-9A-Za-z（）()\-]+?团支部)", dev_text)
            if dev_match:
                dev_branch = dev_match.group(1)
                core_p1 = self._normalize_branch_core(branch)
                core_p4 = self._normalize_branch_core(dev_branch)
                if (
                    core_p1
                    and core_p4
                    and core_p1 != core_p4
                    and core_p1 not in core_p4
                    and core_p4 not in core_p1
                ):
                    result.add(
                        Issue(
                            "hard",
                            "所在团支部",
                            "第 1 页“所在团支部”与第 4 页推荐理由中的团支部名称不一致（请检查是否存在错别字）",
                            current=f"第 1 页：{branch}；第 4 页：{dev_branch}",
                            suggestion=f"核对并统一前后团支部名称（例如改为“{dev_branch}”）",
                            source="文档前后一致/校团委审核要求",
                        )
                    )

        position = str(values["position"]).strip()
        if not position:
            result.add(
                Issue("hard", "现任职务", "现任职务不能为空；没有职务请填“无”", source="院团委表单要求")
            )

    def _check_birth(self, birth: str, apply_text: str, result: PersonResult) -> None:
        if not birth:
            result.add(Issue("hard", "出生年月", "出生年月不能为空", source="PDF批注/院团委表单"))
            return
        if "日" in birth:
            result.add(
                Issue(
                    "hard",
                    "出生年月",
                    "出生年月只需填写到 xx年xx月，不需要具体到日",
                    current=birth,
                    suggestion="删除“日”及具体日期",
                    source="PDF批注/院团委表单",
                )
            )
            return
        clean = re.sub(r"\s+", "", birth)
        m = re.match(r"^(\d{4})年(\d{1,2})月$", clean)
        if not m:
            result.add(
                Issue(
                    "hard",
                    "出生年月",
                    "出生年月格式应为“YYYY年MM月”，例如 2006年9月",
                    current=birth,
                    source="PDF批注/院团委表单",
                )
            )
            return
        year, month = int(m.group(1)), int(m.group(2))
        now_year = datetime.now().year
        if year < 1900 or year > now_year:
            result.add(
                Issue("hard", "出生年月", "出生年份不合理，请核对", current=birth, source="团章/工具规则")
            )
        if not 1 <= month <= 12:
            result.add(
                Issue("hard", "出生年月", "出生月份不合理，应为 1-12 月", current=birth, source="工具规则")
            )
            return
        apply_dt = parse_date_full(apply_text)
        if apply_dt is None:
            result.add(
                Issue(
                    "manual",
                    "出生年月",
                    "无法核对年龄：入团申请日期缺失/格式错误",
                    current=birth,
                    source="团章/工具规则",
                )
            )
            return
        age = apply_dt.year - year - (1 if apply_dt.month < month else 0)
        years_diff = apply_dt.year - year
        definitely_over_28 = years_diff > 28 or (years_diff == 28 and apply_dt.month > month)
        if age < 0:
            result.add(
                Issue("hard", "出生年月", "出生年月晚于入团申请日期", current=birth, source="团章/工具规则")
            )
        elif age < 14:
            result.add(
                Issue(
                    "hard",
                    "出生年月",
                    f"入团申请时仅 {age} 周岁，未满 14 周岁",
                    current=birth,
                    source="团章/细则第六条",
                )
            )
        elif definitely_over_28:
            result.add(
                Issue(
                    "hard",
                    "出生年月",
                    "入团申请时已满 28 周岁，不符合入团年龄条件",
                    current=birth,
                    source="团章/细则第六条",
                )
            )

    # ------------------------------------------------------------------
    # 申请/谈话
    # ------------------------------------------------------------------
    def _check_application_talk(
        self, values: dict[str, Any], result: PersonResult
    ) -> date | None:
        apply_dt = parse_date_full(str(values["apply"]))
        apply_fmt = self._check_date_format(values["apply"], "入团申请日期", result)
        if apply_dt:
            result.dates["申请日期"] = format_chinese_date(apply_dt)
        else:
            if not (apply_fmt and apply_fmt.error):
                result.add(
                    Issue(
                        "hard",
                        "何时提出入团申请",
                        "入团申请日期格式不正确或为空",
                        current=str(values["apply"]),
                        suggestion="写成“2025年11月9日”",
                        source="细则第八条/院团委表单",
                    )
                )
            result.dates["申请日期"] = ""

        talker = str(values["talker"]).strip()
        talker = re.sub(r"^谈话人\s*[：:]\s*", "", talker).strip()
        if not talker:
            result.add(Issue("hard", "谈话人", "谈话人不能为空", source="院团委表单要求"))
        else:
            role_only = {"辅导员", "团支书", "团支部书记", "老师", "书记", "团总支书记"}
            if talker in role_only:
                result.add(
                    Issue(
                        "hard",
                        "谈话人",
                        "谈话人必须写具体人名，不能只写职务",
                        current=talker,
                        source="校团委红笔：写具体的人名",
                    )
                )
            elif re.search(r"[（(]|团支书|辅导员|老师|书记", talker):
                result.add(
                    Issue(
                        "reminder",
                        "谈话人",
                        "谈话人只写具体人名即可，不用标明职务/括号",
                        current=talker,
                        source="PDF批注/院团委表单",
                    )
                )
            roles = self._contact_roles(values.get("contacts") or [])
            if roles:
                role = roles.get(talker, "")
                if not role or not re.search(r"团支书|团支部书记|辅导员|书记", role):
                    result.add(
                        Issue(
                            "reminder",
                            "谈话人",
                            "请人工核对谈话人是否为学院辅导员/团支部书记",
                            current=f"谈话人：{talker}；联系人职务：{roles}",
                            source="校团委红笔：学院辅导员/团支部书记",
                        )
                    )
            result.dates["谈话人"] = talker

        talk_dt = parse_date_full(str(values["talk_time"]))
        talk_fmt = self._check_date_format(values["talk_time"], "谈话时间", result)
        if talk_dt:
            result.dates["谈话时间"] = format_chinese_date(talk_dt)
            self._event_date(talk_dt.date(), "谈话时间", result)
            if apply_dt:
                if talk_dt.date() < apply_dt.date():
                    result.add(
                        Issue(
                            "hard",
                            "谈话时间",
                            "谈话日期不能早于入团申请日期",
                            current=f"申请：{format_chinese_date(apply_dt)}；谈话：{format_chinese_date(talk_dt)}",
                            source="细则第八条",
                        )
                    )
                else:
                    latest = add_months(apply_dt, 1)
                    if talk_dt.date() > latest.date():
                        result.add(
                            Issue(
                                "hard",
                                "谈话时间",
                                "谈话应在收到入团申请书后 1 个月内进行",
                                current=f"申请：{format_chinese_date(apply_dt)}；最晚：{format_chinese_date(latest)}；谈话：{format_chinese_date(talk_dt)}",
                                source="细则第八条",
                            )
                        )
        else:
            if not (talk_fmt and talk_fmt.error):
                result.add(
                    Issue(
                        "hard",
                        "谈话时间",
                        "谈话时间格式不正确或为空",
                        current=str(values["talk_time"]),
                        suggestion="写成“谈话时间：2025年11月10日”",
                        source="细则第八条/院团委表单",
                    )
                )

        record = str(values["talk_record"]).strip()
        if not record:
            result.add(
                Issue("hard", "申请人谈话", "谈话记录不能为空", source="院团委表单要求")
            )
        else:
            record_dates = []
            tokens = find_date_tokens(record)
            # 优先取“受团支部委派”后面的日期，避免把正文里其他日期当成谈话时间
            anchor = record.find("委派")
            if anchor >= 0:
                anchored = find_date_tokens(record[anchor:])
                if anchored:
                    tokens = anchored
            for token in tokens:
                parsed = parse_date_full(token)
                if parsed:
                    record_dates.append((token, parsed))
            if record_dates and apply_dt:
                token, record_dt = record_dates[0]
                latest = add_months(apply_dt, 1)
                if record_dt.date() < apply_dt.date():
                    result.add(
                        Issue(
                            "hard",
                            "谈话时间",
                            "第一页谈话内容中的谈话时间不能早于入团申请日期",
                            current=f"申请：{format_chinese_date(apply_dt)}；谈话内容：{token}",
                            source="细则第八条/院团委新要求",
                        )
                    )
                elif record_dt.date() > latest.date():
                    result.add(
                        Issue(
                            "hard",
                            "谈话时间",
                            "第一页谈话内容中的谈话时间应在提交入团申请书后 1 个月内",
                            current=(
                                f"申请：{format_chinese_date(apply_dt)}；"
                                f"最晚：{format_chinese_date(latest)}；谈话内容：{token}"
                            ),
                            source="细则第八条/院团委新要求",
                        )
                    )
            if len(record) < 50:
                result.add(
                    Issue(
                        "hard",
                        "申请人谈话",
                        "谈话记录过短（少于 50 字）",
                        current=f"{len(record)} 字",
                        source="院团委表单要求",
                    )
                )
            context_text = str(values.get("branch", "")) + str(values.get("grade", ""))
            is_grad = bool(re.search(r"研|硕|博", context_text))
            if not is_grad:
                edu_match = re.search(
                    r"(?:文化程度|学历)\s*[：:为是]?\s*(?:大学)?本科|(?:大学)?本科\s*(?:文化|学历)",
                    record,
                )
                if edu_match:
                    result.add(
                        Issue(
                            "hard",
                            "申请人谈话",
                            "在读本科生尚未取得本科学历，谈话记录中文化程度应填写“高中”",
                            current=edu_match.group(0),
                            suggestion="将文化程度改为“高中”或“高中文化程度”",
                            source="校团委审核要求",
                        )
                    )
            doc_grade_m = re.search(r"(\d{4})\s*级", str(values.get("grade", "")))
            if doc_grade_m:
                doc_grade_year = int(doc_grade_m.group(1))
                enr_match = re.search(r"(20\d{2})\s*年\s*\d{1,2}\s*月\s*入学", record)
                if enr_match and int(enr_match.group(1)) != doc_grade_year:
                    result.add(
                        Issue(
                            "reminder",
                            "申请人谈话",
                            f"谈话记录中入学年份（{enr_match.group(1)}年）与所在年级（{doc_grade_year}级）不一致，请核对是否误填中小学入学年份",
                            current=enr_match.group(0),
                            suggestion=f"核对并改为“{doc_grade_year}年9月入学”",
                            source="校团委审核要求",
                        )
                    )
            sig = parse_signature_info(record, "谈话人签字")
            sig_fmt = self._check_date_format(sig.date_text, "谈话人签字日期", result)
            if sig.name:
                result.add(
                    Issue(
                        "hard",
                        "谈话人签字",
                        "谈话人签字姓名应留空手写，不能打印姓名",
                        current=sig.name,
                        source="PDF批注：签字手写，不可电子签",
                    )
                )
            if sig.date is None and not (sig_fmt and sig_fmt.error):
                result.add(
                    Issue(
                        "hard",
                        "谈话人签字",
                        "谈话人签字日期缺失",
                        suggestion="打印日期，姓名留空手写",
                        source="院团委表单",
                    )
                )
            else:
                self._event_date(sig.date, "谈话人签字日期", result)

        return apply_dt.date() if apply_dt else None

    # ------------------------------------------------------------------
    # 支部决议
    # ------------------------------------------------------------------
    def _check_branch_resolution(
        self, values: dict[str, Any], apply_dt: date | None, result: PersonResult
    ) -> date | None:
        text = str(values["branch_resolution"]).strip()
        if not text:
            result.add(Issue("hard", "支部决议", "支部决议不能为空", source="院团委表单要求"))
            return None
        if "入团积极分子" not in text:
            result.add(
                Issue(
                    "hard",
                    "支部决议",
                    "支部决议必须写明“入团积极分子”",
                    current=text[:80],
                    source="院团委表单/PDF批注",
                )
            )
        if not any(v in text for v in ("同意", "确定", "列为", "成为", "批准")):
            result.add(
                Issue(
                    "hard",
                    "支部决议",
                    "支部决议缺少明确结论（同意/确定/列为/成为/批准）",
                    current=text[:80],
                    source="院团委表单",
                )
            )
        elif "同意" not in text:
            result.add(
                Issue(
                    "reminder",
                    "支部决议",
                    "建议使用“同意XX同志为入团积极分子”的措辞",
                    current=text[:80],
                    source="院团委表单/范本",
                )
            )

        sig = parse_signature_info(text, "支部书记签名")
        branch_fmt = self._check_date_format(sig.date_text, "支部决议日期", result)
        branch_dt = sig.date
        branch_date = _as_date(branch_dt)
        if branch_date is None and not (branch_fmt and branch_fmt.error):
            result.add(
                Issue(
                    "hard",
                    "支部决议",
                    "支部决议日期格式不正确或为空",
                    current=text[-80:],
                    suggestion="写成“支部书记签名：    2025年11月11日”",
                    source="院团委表单",
                )
            )
            return None
        result.dates["支部决议日期"] = format_chinese_date(branch_date)
        self._event_date(branch_date, "支部决议日期", result)

        talk_dt = parse_date_full(str(values["talk_time"]))
        if talk_dt:
            if branch_date <= talk_dt.date():
                result.add(
                    Issue(
                        "hard",
                        "支部决议",
                        "支部决议日期必须在谈话之后，且不能是谈话当天",
                        current=f"谈话：{format_chinese_date(talk_dt)}；决议：{format_chinese_date(branch_date)}",
                        source="PDF批注/院团委表单",
                    )
                )
            elif self.config.local_rules.branch_resolution_30d != "off":
                if branch_date > talk_dt.date() + timedelta(days=30):
                    severity = "hard" if self.config.local_rules.branch_resolution_30d == "error" else "reminder"
                    result.add(
                        Issue(
                            severity,
                            "支部决议",
                            "支部决议距谈话超过 30 天，请院团委确认是否有内部时限",
                            current=f"谈话：{format_chinese_date(talk_dt)}；决议：{format_chinese_date(branch_date)}",
                            source="院团委内部口径（待确认）",
                        )
                    )

        if sig.name:
            result.add(
                Issue(
                    "hard",
                    "支部书记签名",
                    "支部书记签名姓名应留空手写，不能打印姓名",
                    current=sig.name,
                    source="PDF批注：签字手写，不可电子签",
                )
            )
        if sig.date is None and not (branch_fmt and branch_fmt.error):
            result.add(
                Issue(
                    "hard",
                    "支部书记签名",
                    "支部书记签名日期缺失",
                    suggestion="打印日期，姓名留空手写",
                    source="院团委表单",
                )
            )
        return branch_date

    # ------------------------------------------------------------------
    # 培养联系人
    # ------------------------------------------------------------------
    @staticmethod
    def _contact_names(contacts: list[str]) -> list[str]:
        names: list[str] = []
        for text in contacts:
            match = re.search(r"姓名[：:]\s*([^\s，,；;]+)", str(text))
            if match:
                names.append(match.group(1))
        return names

    @staticmethod
    def _contact_roles(contacts: list[str]) -> dict[str, str]:
        roles: dict[str, str] = {}
        for text in contacts:
            name = re.search(r"姓名[：:]\s*([^\s，,；;]+)", str(text))
            role = re.search(r"职务[：:]\s*([^\s，,；;]+)", str(text))
            if name and role:
                roles[name.group(1)] = role.group(1)
        return roles

    def _check_contacts(self, values: dict[str, Any], result: PersonResult) -> None:
        contacts = [str(c).strip() for c in values["contacts"]]
        contacts = ["" if _is_placeholder_contact(c) else c for c in contacts]
        filled = [c for c in contacts if c]
        if not filled:
            result.add(
                Issue("hard", "培养联系人", "至少需要填写 1 名培养联系人", source="细则第十条")
            )
            return
        for idx, contact in enumerate(contacts, 1):
            if not contact:
                continue
            for label in ("姓名", "联系方式", "职务"):
                if not re.search(rf"{label}\s*[：:]", contact):
                    result.add(
                        Issue(
                            "hard",
                            "培养联系人",
                            f"培养联系人{idx}缺少“{label}：”",
                            current=contact,
                            source="院团委表单",
                        )
                    )
            phone = re.search(r"(?:1[3-9]\d{9}|(?:0\d{2,3}[-\s]?)?\d{7,8})", contact)
            if not phone:
                result.add(
                    Issue(
                        "reminder",
                        "培养联系人",
                        f"培养联系人{idx}的联系方式不是 11 位手机号（也可能是座机，请核对）",
                        current=contact,
                        source="院团委表单",
                    )
                )

    # ------------------------------------------------------------------
    # 院团委/校团委空白栏
    # ------------------------------------------------------------------
    def _should_blank(self, label: str) -> bool:
        target = normalize(label)
        for item in self.config.local_rules.blank_sections:
            text = normalize(item)
            if text and (text in target or target in text):
                return True
        return False

    def _check_confirmation_blank(self, sections: SectionLayout, result: PersonResult) -> None:
        if not self._should_blank("分团委审核确认为入团积极分子"):
            return
        if sections.confirmation_text and not is_blank_template_text(sections.confirmation_text):
            result.add(
                Issue(
                    "hard",
                    "分团委审核确认为入团积极分子",
                    "此栏应由院团委填写，团支书提交时必须留空",
                    current=sections.confirmation_text[:100],
                    suggestion="清空签名和日期，只保留模板占位文字",
                    source="院团委提交要求",
                )
            )

    # ------------------------------------------------------------------
    # 8 学时
    # ------------------------------------------------------------------
    @staticmethod
    def _is_vague_place(place: str) -> bool:
        compact = re.sub(r"\s+", "", str(place or ""))
        if not compact:
            return False
        vague_exact = {
            "线下", "教室", "线下教室", "学校教室", "班级教室", "本班教室",
            "普通教室", "教学楼", "教学楼教室", "线下教学楼", "会议室",
            "自习室", "活动室", "多媒体教室", "团课教室", "学院教室", "学校", "校内",
        }
        if compact in vague_exact:
            return True
        if re.fullmatch(
            r"(?:线下|校内|学校|学院|班级)?(?:多媒体|普通|团课)?(?:教室|教学楼|会议室|自习室|活动室)",
            compact,
        ):
            return True
        return False

    @staticmethod
    def _looks_like_offline_place(place: str) -> bool:
        text = str(place or "").strip()
        if not text:
            return False
        if Reviewer._is_vague_place(text):
            return False
        if re.search(r"宿舍|寝室|家|食堂", text):
            return False
        if re.search(r"教室|教学楼|综合楼|实验楼|楼|室|馆|中心|校区", text):
            return True
        # “人文520”“明德101”这类楼名+房间号
        if re.search(r"[0-9]", text) and re.search(r"[一-龥]", text):
            return True
        return False

    def _check_eight_hours(
        self,
        entries: list[Any],
        entry: RosterEntry,
        values: dict[str, Any],
        result: PersonResult,
        branch_date: date | None = None,
        confirm_date: date | None = None,
    ) -> None:
        if not entries:
            result.add(
                Issue("hard", "8学时团前教育", "8 学时团前教育表为空", source="细则第十二条/PDF批注")
            )
            return
        total = 0.0
        active = entry.active_date
        dev_dt = parse_date_full(str(values["development"]))
        dev_date = dev_dt.date() if dev_dt else None
        for idx, item in enumerate(entries, start=1):
            date_hint = f"（{item.date_text}）" if item.date_text else ""
            label = f"8学时第{idx}条{date_hint}"
            hours = parse_hours(item.hours_text)
            if hours is None:
                result.add(
                    Issue("hard", "8学时团前教育", f"{label}学时不是数字", current=item.hours_text, source="院团委表单")
                )
            else:
                total += hours
            if not item.date_text:
                result.add(
                    Issue("hard", "8学时团前教育", f"{label}缺少时间", source="PDF批注/院团委表单")
                )
            else:
                dt = parse_date_full(item.date_text)
                date_fmt = self._check_date_format(item.date_text, f"{label}日期", result)
                if not dt and not (date_fmt and date_fmt.error):
                    result.add(
                        Issue(
                            "hard",
                            "8学时团前教育",
                            f"{label}日期格式不正确",
                            current=item.date_text,
                            source="PDF批注/院团委表单",
                        )
                    )
                else:
                    self._event_date(dt.date(), f"{label}日期", result)
                    if branch_date:
                        if dt.date() <= branch_date:
                            result.add(
                                Issue(
                                    "hard",
                                    "8学时团前教育",
                                    f"{label}应在支部决议之后",
                                    current=f"{dt.date()} <= {branch_date}",
                                    source="校团委红笔：支部决议之后",
                                )
                            )
                        elif confirm_date and dt.date() <= confirm_date:
                            result.add(
                                Issue(
                                    "hard",
                                    "8学时团前教育",
                                    (
                                        f"{label}开课时间应在分团委审核确认之后"
                                        f"（支部决议 {format_chinese_date(branch_date)} 后需留出最近工作日"
                                        f" {format_chinese_date(confirm_date)} 供分团委确认）"
                                    ),
                                    current=f"{dt.date()} <= 预留确认日 {confirm_date}",
                                    source="分团委审核确认预留工作日",
                                )
                            )
                    elif active and dt.date() < active:
                        result.add(
                            Issue(
                                "hard",
                                "8学时团前教育",
                                f"{label}早于成为入团积极分子的时间",
                                current=f"{dt.date()} < {active}",
                                source="细则第十一条",
                            )
                        )
                    if dev_date and dt.date() > dev_date:
                        result.add(
                            Issue(
                                "hard",
                                "8学时团前教育",
                                f"{label}晚于发展对象确立日期",
                                current=f"{dt.date()} > {dev_date}",
                                source="细则第十二条/2026指引",
                            )
                        )
            if not item.place:
                result.add(
                    Issue("hard", "8学时团前教育", f"{label}缺少地点", source="PDF批注/院团委表单")
                )
            elif re.search(r"线上|腾讯会议|钉钉|zoom|微信|网络", item.place, re.I):
                if self.profile.allow_video_class:
                    result.add(
                        Issue(
                            "reminder",
                            "8学时团前教育",
                            f"{label}地点为线上；2026 修订允许不具备线下条件时视频，但需说明",
                            current=item.place,
                            source="2026修订摘要",
                        )
                    )
                else:
                    result.add(
                        Issue(
                            "hard",
                            "8学时团前教育",
                            f"{label}地点应为线下教室，不能是线上",
                            current=item.place,
                            source="PDF批注：线下教室",
                        )
                    )
            elif self._is_vague_place(item.place):
                result.add(
                    Issue(
                        "hard",
                        "8学时团前教育",
                        f"{label}地点过于笼统，需写明具体楼宇和教室号",
                        current=item.place,
                        suggestion="写明具体教学楼和教室号（例如“人文楼101”），不能笼统写“线下教室”",
                        source="校团委审核要求",
                    )
                )
            elif not self._looks_like_offline_place(item.place):
                result.add(
                    Issue(
                        "reminder",
                        "8学时团前教育",
                        f"{label}地点请写明线下教室/楼/室，当前不像具体地点",
                        current=item.place,
                        source="PDF批注：线下教室",
                    )
                )
            if not item.content:
                result.add(
                    Issue("hard", "8学时团前教育", f"{label}缺少内容", source="院团委表单")
                )
            if item.witness:
                result.add(
                    Issue(
                        "hard",
                        "8学时团前教育",
                        f"{label}证明人应留空手写，不能打印姓名",
                        current=item.witness,
                        source="PDF批注：手写签名",
                    )
                )
        result.eight_hours_total = total
        if total < self.config.local_rules.eight_hours_total:
            result.add(
                Issue(
                    "hard",
                    "8学时团前教育",
                    f"8 学时合计不足：当前 {total:g} 学时，要求不少于 {self.config.local_rules.eight_hours_total:g} 学时",
                    current=f"{total:g}",
                    source="细则第十二条",
                )
            )

    # ------------------------------------------------------------------
    # 谈心谈话
    # ------------------------------------------------------------------
    def _check_talks(
        self,
        talks: list[Any],
        entry: RosterEntry,
        values: dict[str, Any],
        result: PersonResult,
        start_date: date | None = None,
        confirm_date: date | None = None,
    ) -> None:
        result.talk_count = len(talks)
        if len(talks) < 2:
            result.add(
                Issue(
                    "hard",
                    "谈心谈话",
                    f"谈心谈话至少 2 次，当前 {len(talks)} 次",
                    source="细则第十一条/PDF批注",
                )
            )
        # 统一以支部决议落款日期为培养考察期起点；没有支部决议时才回退名单日期
        start = start_date or entry.active_date
        dev_dt = parse_date_full(str(values["development"]))
        dev_date = dev_dt.date() if dev_dt else None
        dates: list[date] = []
        for idx, item in enumerate(talks, start=1):
            date_hint = f"（{item.date_text}）" if item.date_text else ""
            label = f"第{idx}次谈心谈话{date_hint}"
            talk_fmt = self._check_date_format(item.date_text, f"{label}日期", result)
            if item.date is None:
                if not (talk_fmt and talk_fmt.error):
                    result.add(
                        Issue(
                            "hard",
                            "谈心谈话",
                            f"{label}日期格式不正确或为空",
                            current=item.text[-80:],
                            source="PDF批注/院团委表单",
                        )
                    )
            else:
                dates.append(item.date)
                self._event_date(item.date, f"{label}日期", result)
                if start and item.date < start:
                    result.add(
                        Issue(
                            "hard",
                            "谈心谈话",
                            f"{label}早于支部决议日期" if start_date else f"{label}早于成为入团积极分子的时间",
                            current=f"{item.date} < {start}",
                            source="PDF批注/支部决议",
                        )
                    )
                elif start_date and confirm_date and item.date <= confirm_date:
                    result.add(
                        Issue(
                            "hard",
                            "谈心谈话",
                            (
                                f"{label}应在分团委审核确认之后"
                                f"（支部决议 {format_chinese_date(start_date)} 后需留出最近工作日"
                                f" {format_chinese_date(confirm_date)} 供分团委确认）"
                            ),
                            current=f"{item.date} <= 预留确认日 {confirm_date}",
                            source="分团委审核确认预留工作日",
                        )
                    )
                if dev_date and item.date > dev_date:
                    result.add(
                        Issue(
                            "hard",
                            "谈心谈话",
                            f"{label}晚于发展对象确立日期",
                            current=f"{item.date} > {dev_date}",
                            source="PDF批注",
                        )
                    )
            if item.talker_name:
                result.add(
                    Issue(
                        "hard",
                        "谈心谈话",
                        f"{label}谈话人姓名应留空手写，不能打印姓名",
                        current=item.talker_name,
                        source="PDF批注：手写签名",
                    )
                )
            if not item.content.strip():
                result.add(
                    Issue("hard", "谈心谈话", f"{label}谈话内容为空", source="院团委表单")
                )
        if len(dates) >= 2:
            dates.sort()
            interval = (dates[1] - dates[0]).days
            result.talk_interval_days = interval
            # 默认 0=不检查：用户确认只要在培养考察期（3 个月窗口）内即可，
            # 不要求“连着两个月/间隔≥1个月”。如某轮确需，再配置正整数。
            if (
                self.config.local_rules.talk_interval_days > 0
                and interval < self.config.local_rules.talk_interval_days
            ):
                result.add(
                    Issue(
                        "reminder",
                        "谈心谈话",
                        f"两次谈心谈话间隔不足 {self.config.local_rules.talk_interval_days} 天（仅提醒）",
                        current=f"{dates[0]} → {dates[1]}（{interval} 天）",
                        source="本地配置：talk_interval_days",
                    )
                )

    # ------------------------------------------------------------------
    # 发展对象
    # ------------------------------------------------------------------
    def _check_development_blank_sections(
        self, sections: SectionLayout, result: PersonResult
    ) -> None:
        """分团委/校团委两栏必须在提交时全空；独立于推荐理由是否为空。"""
        for label, value in (
            ("分团委审核意见", sections.fentuan_review_text),
            ("校团委意见", sections.xiaotuan_review_text),
        ):
            if not self._should_blank(label):
                continue
            if value and not is_blank_template_text(value):
                result.add(
                    Issue(
                        "hard",
                        label,
                        "此栏应由院团委/校团委填写，团支书提交时必须留空",
                        current=value[:100],
                        source="院团委提交要求",
                    )
                )

    def _check_development(
        self,
        sections: SectionLayout,
        entry: RosterEntry,
        values: dict[str, Any],
        result: PersonResult,
        skip_roster: bool = False,
        start_date: date | None = None,
        confirm_date: date | None = None,
    ) -> None:
        self._check_development_blank_sections(sections, result)
        text = str(values["development"]).strip()
        if not text:
            result.add(
                Issue("hard", "发展对象", "团支部推荐理由不能为空", source="院团委表单/PDF批注")
            )
            return
        if "同意推荐" not in text:
            result.add(
                Issue(
                    "hard",
                    "发展对象",
                    "推荐理由必须包含“同意推荐”",
                    current=text[:80],
                    source="PDF批注/范本",
                )
            )
        if "团员发展对象" not in text:
            result.add(
                Issue(
                    "hard",
                    "发展对象",
                    "推荐理由必须包含“团员发展对象”",
                    current=text[:80],
                    source="PDF批注/范本",
                )
            )
        if (
            "同意推荐" in text
            and "团员发展对象" in text
            and not re.search(
                r"同意推荐[\s\S]{0,40}同志[\s\S]{0,10}为[\s\S]{0,20}团员发展对象",
                text,
            )
        ):
            result.add(
                Issue(
                    "hard",
                    "发展对象",
                    "推荐理由应写成“同意推荐 xx 同志 为团员发展对象。”",
                    current=text[:120],
                    source="校团委红笔：完整句式",
                )
            )
        if not re.search(
            r"经[\s\S]{0,30}团支部(?:委员会)?(?:讨论)?决定[，,]\s*"
            r"同意推荐[\s\S]{0,30}同志[\s\S]{0,10}为[\s\S]{0,10}团员发展对象",
            text,
        ):
            result.add(
                Issue(
                    "hard",
                    "发展对象",
                    "推荐理由结尾需加标准结句“经XX班团支部讨论决定，同意推荐XX同志为团员发展对象。”",
                    current=text[:120],
                    source="院团委新要求：标准结句",
                )
            )

        sig = parse_signature_info(text, "支部书记签名")
        dev_fmt = self._check_date_format(sig.date_text, "发展对象日期", result)
        dev_dt = sig.date
        dev_date = _as_date(dev_dt)
        if dev_date is None and not (dev_fmt and dev_fmt.error):
            result.add(
                Issue(
                    "hard",
                    "发展对象",
                    "发展对象确立日期缺失",
                    suggestion="写成“支部书记签名：    2025年11月6日”",
                    source="院团委表单",
                )
            )
        else:
            result.dates["发展对象日期"] = format_chinese_date(dev_date)
            self._event_date(dev_date, "发展对象日期", result)
            # 统一以支部决议后预留的分团委最近工作日（confirm_date）为培养考察期起点；
            # 若关闭预留则回退支部决议落款日期，再无则回退名单日期
            calc_start = confirm_date or start_date or entry.active_date
            if calc_start:
                earliest = self.holiday.earliest_development_date(calc_start, 3)
                if dev_date < earliest:
                    if start_date and confirm_date:
                        detail = (
                            f"支部决议：{start_date} → 分团委确认（预留最近工作日）：{confirm_date}"
                            f"；最早可发展：{earliest}；当前：{dev_date}"
                        )
                    else:
                        detail = f"支部决议/确认：{calc_start}；最早可发展：{earliest}；当前：{dev_date}"
                    result.add(
                        Issue(
                            "hard",
                            "发展对象",
                            "培养考察期未满 3 个月（已扣寒暑假）",
                            current=detail,
                            source="细则第十一条/第十五条/PDF批注",
                        )
                    )
            else:
                result.add(
                    Issue(
                        "hard",
                        "发展对象",
                        "缺少支部决议落款日期/名单积极分子时间，无法核对 3 个月",
                        source="支部决议/名单核对",
                    )
                )
        if sig.name:
            result.add(
                Issue(
                    "hard",
                    "支部书记签名",
                    "发展对象支部书记签名姓名应留空手写，不能打印姓名",
                    current=sig.name,
                    source="PDF批注：签字手写，不可电子签",
                )
            )
        if sig.date is None and not (dev_fmt and dev_fmt.error):
            result.add(
                Issue(
                    "hard",
                    "支部书记签名",
                    "发展对象支部书记签名日期缺失",
                    suggestion="打印日期，姓名留空手写",
                    source="院团委表单",
                )
            )

    # ------------------------------------------------------------------
    # 页面结构
    # ------------------------------------------------------------------
    def _check_layout(self, docx_path: Path, result: PersonResult) -> None:
        policy = self.config.local_rules.layout_policy
        if policy == "off":
            return
        with tempfile.TemporaryDirectory(prefix="dv_layout_") as tmp:
            pdf = Path(tmp) / "review.pdf"
            rendered, renderer, error = render_docx_to_pdf(
                docx_path, pdf, renderer=self.config.renderer
            )
            if rendered is None:
                result.add(
                    Issue(
                        "manual",
                        "页面结构",
                        f"无法渲染 PDF，页面结构需人工复核（{error}）",
                        source="工具规则",
                    )
                )
                return
            layout = inspect_layout(rendered, expected_pages=4, renderer=renderer)
            result.layout = layout
            summary = layout_summary(layout, expected_pages=4)
            if summary:
                if renderer != "word":
                    result.add(
                        Issue(
                            "manual",
                            "页面结构",
                            summary,
                            source="LibreOffice 渲染",
                        )
                    )
                elif policy == "relaxed" and layout.page_count >= 4:
                    result.add(
                        Issue(
                            "reminder",
                            "页面结构",
                            f"{summary}（因 Word 版本差异已放宽为提醒）",
                            source="Word 渲染/PDF批注",
                        )
                    )
                else:
                    result.add(
                        Issue(
                            "hard",
                            "页面结构",
                            summary,
                            source="Word 渲染/PDF批注",
                        )
                    )

    # ------------------------------------------------------------------
    # 日期
    # ------------------------------------------------------------------
    def _check_date_format(
        self,
        text: Any,
        section: str,
        result: PersonResult,
        *,
        mode: str = "field",
        strict_all: bool = True,
    ):
        raw = str(text or "").strip()
        if not raw or not self.config.local_rules.strict_event_date_format:
            return None
        parsed = validate_event_date_text(
            raw,
            mode=mode,
            strict_all=strict_all and self.config.local_rules.strict_all_date_tokens,
        )
        if parsed.error:
            result.add(
                Issue(
                    "hard",
                    section,
                    f"{section}格式不正确：{parsed.detail}",
                    current=raw,
                    suggestion="必须写成 YYYY年M月D日，如 2025年9月9日",
                    source="校团委红笔/日期格式",
                )
            )
        return parsed

    def _event_date(self, d: date, label: str, result: PersonResult) -> None:
        d = _as_date(d)
        if d is None:
            return
        allowed, reason = self.holiday.is_allowed_event_date(d)
        if allowed is False:
            result.add(
                Issue(
                    "hard",
                    "日期",
                    f"{label}：{d.isoformat()} 是{reason}，不能填写",
                    current=d.isoformat(),
                    suggestion="改到工作日、非寒暑假、非法定节假日",
                    source="PDF批注/院团委要求",
                )
            )
        elif allowed is None:
            result.add(
                Issue(
                    "reminder",
                    "日期",
                    f"{label}：{d.isoformat()} 超出可判断范围（{reason}），请人工核对",
                    current=d.isoformat(),
                    source="工具规则",
                )
            )


def _tool_version() -> str:
    try:
        from document_validator import __version__
        return str(__version__)
    except Exception:  # noqa: BLE001
        return "unknown"
