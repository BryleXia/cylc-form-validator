"""规则目录：稳定 rule_id + 权威来源 + 人工核对说明。

`Issue.rule_id` 为空时，`resolve_rule_id(section, message)` 会按本目录的
`match` 模式兜底解析；解析不到返回 `FR-UNCLASSIFIED`，验证脚本会把它当
catalog 缺口。
"""

from __future__ import annotations

import re
from dataclasses import asdict, dataclass
from typing import Iterable


@dataclass(frozen=True)
class RuleSpec:
    rule_id: str
    title: str
    authority: str  # red_pen | central | beijing | school_form | tool_heuristic | manual_only
    default_severity: str  # hard | reminder | manual
    section: str
    how_to_check: str
    source_ref: str
    match: tuple[str, ...] = ()


def _norm(text: str | None) -> str:
    return re.sub(r"\s+", "", str(text or "")).replace("　", "")


RULES: tuple[RuleSpec, ...] = (
    # ---------------------------------------------------------------- batch/file/anchor
    RuleSpec(
        "FR-ROSTER-001", "名单有人但没有 docx", "school_form", "hard", "名单",
        "按名单姓名核对 docx 是否齐全", "名单核对",
        ("未找到对应docx",),
    ),
    RuleSpec(
        "FR-FILE-001", "docx 无法读取或没有表格", "tool_heuristic", "hard", "文件",
        "确认文件未损坏、另存为 .docx", "文件检查",
        ("无法读取文档", "文档中没有表格"),
    ),
    RuleSpec(
        "FR-ANCHOR-001", "找不到章节/字段锚点", "tool_heuristic", "hard", "版式",
        "用 inspect-template 核对模板，确认章节标题/标签存在", "锚点地图/版式检查",
        ("无法定位以下章节", "找不到字段标签"),
    ),
    RuleSpec(
        "FR-ANCHOR-002", "锚点重复/多个候选", "tool_heuristic", "manual", "版式",
        "人工确认多个候选哪个是真实字段", "锚点地图/版式检查",
        ("找到多个", "多个候选表单表格"),
    ),
    # ---------------------------------------------------------------- wording
    RuleSpec("FR-WORD-001", "指代被推荐人必须用“同志”", "school_form", "hard", "称呼", "检查是否用“该同学/此同学/这位同学/申请人同学/本人同学/姓名+同学”指代被推荐人；泛指同学可保留，模糊处人工复核", "院团委新要求 2026-11-28", ("指代被推荐人", "必须用“同志”", "该同学", "此同学", "这位同学", "申请人同学", "本人同学")),
    RuleSpec("FR-WORD-002", "正文标点异常", "school_form", "hard", "标点", "检查“该同志，”多余逗号及连续重复标点（，，/。。/、、）", "校团委审核要求", ("标点异常", "多余逗号", "重复标点")),
    # ---------------------------------------------------------------- basic
    RuleSpec("FR-BASIC-001", "姓名", "school_form", "hard", "姓名", "核对姓名非空、2-10字、无括号、与名单一致", "院团委表单/名单", ("姓名不能为空", "姓名长度", "姓名不能包含", "文档内姓名")),
    RuleSpec("FR-BASIC-002", "性别", "school_form", "hard", "性别", "核对为男/女", "院团委表单", ("性别",)),
    RuleSpec("FR-BASIC-003", "出生年月", "school_form", "hard", "出生年月", "核对 YYYY年M月、年龄14-28", "PDF批注/团章", ("出生年月", "出生年份", "出生月份", "未满14", "已满28", "出生年月晚于")),
    RuleSpec("FR-BASIC-004", "曾用名", "school_form", "hard", "曾用名", "没有曾用名写“无”", "院团委表单", ("曾用名",)),
    RuleSpec("FR-BASIC-005", "民族", "school_form", "hard", "民族", "必须以“族”结尾，不能填错栏", "PDF批注/院团委表单", ("民族",)),
    RuleSpec("FR-BASIC-006", "学院年级", "school_form", "hard", "学院年级", "格式 XX学院YYYY级（含学院名与四位年份）", "院团委表单/名单", ("学院年级", "年级与名单")),
    RuleSpec("FR-BASIC-007", "所在团支部", "school_form", "hard", "所在团支部", "写完整 XX班团支部；不带系统前缀，前后一致", "PDF批注/名单", ("所在团支部", "团支部名称", "多余的系统前缀", "前后不一致", "团支部名称不一致")),
    RuleSpec("FR-BASIC-008", "现任职务", "school_form", "hard", "现任职务", "没有职务写“无”", "院团委表单", ("现任职务",)),
    # ---------------------------------------------------------------- application/talk
    RuleSpec("FR-DATE-001", "事件日期格式", "red_pen", "hard", "日期", "所有事件日期必须 YYYY年M月D日，月/日单位数，真实日期", "校团委红笔/日期格式", ("日期格式不正确", "日期必须写成", "日期不存在", "格式不正确：日期")),
    RuleSpec("FR-DATE-002", "事件日期工作日/寒暑假", "red_pen", "hard", "日期", "除出生年月外，事件日期不能是周末/寒暑假/法定节假日；调休工作日可以", "PDF批注/院团委要求", ("是周末", "是寒暑假", "是法定节假日", "不能填写")),
    RuleSpec("FR-DATE-003", "日期超出可判断范围", "tool_heuristic", "reminder", "日期", "2027 或缺少校历/节假日数据时人工核对", "工具规则", ("超出可判断范围",)),
    RuleSpec("FR-APPLY-001", "入团申请日期", "school_form", "hard", "何时提出入团申请", "核对完整日期、在 1 个月谈话窗口内", "细则第八条/院团委表单", ("入团申请日期",)),
    RuleSpec("FR-APPLY-002", "谈话人", "red_pen", "hard", "谈话人", "写具体人名，且为学院辅导员/团支部书记", "校团委红笔/院团委表单", ("谈话人不能为空", "谈话人必须写具体人名", "只写具体人名", "请人工核对谈话人")),
    RuleSpec("FR-APPLY-003", "谈话时间", "central", "hard", "谈话时间", "申请后 1 个月内、申请之后", "细则第八条", ("谈话时间", "谈话日期不能早于", "1个月内", "1 个月内")),
    RuleSpec("FR-APPLY-004", "申请人谈话记录", "school_form", "hard", "申请人谈话", "记录非空、不少于 50 字、含对团的认识/入团动机", "院团委表单/PDF批注", ("谈话记录", "申请人谈话", "文化程度", "入学年份")),
    RuleSpec("FR-APPLY-005", "谈话人签字", "red_pen", "hard", "谈话人签字", "姓名留空手写、日期打印；不可电子签", "PDF批注：签字手写", ("谈话人签字",)),
    # ---------------------------------------------------------------- branch
    RuleSpec("FR-BRANCH-001", "支部决议文本", "school_form", "hard", "支部决议", "含“入团积极分子”和明确结论", "院团委表单/PDF批注", ("支部决议必须", "支部决议缺少", "建议使用“同意")),
    RuleSpec("FR-BRANCH-002", "支部决议日期", "red_pen", "hard", "支部决议", "在谈话之后，不能当天；30 天仅提醒", "PDF批注/院团委内部口径", ("支部决议日期", "支部决议距谈话", "支部决议晚于")),
    RuleSpec("FR-BRANCH-003", "支部书记签名（支部决议）", "red_pen", "hard", "支部书记签名", "姓名留空手写、日期打印", "PDF批注：签字手写", ("支部书记签名姓名", "支部书记签名日期", "支部书记签名")),
    # ---------------------------------------------------------------- contacts
    RuleSpec("FR-CONTACT-001", "培养联系人", "central", "hard", "培养联系人", "1-2 名，每位有姓名/联系方式/职务；是否团员/党员人工核对", "细则第十条/校团委红笔", ("培养联系人",)),
    RuleSpec("FR-CONTACT-002", "培养联系人电话", "tool_heuristic", "reminder", "培养联系人", "11 位手机号或座机人工核对", "院团委表单", ("联系方式不是",)),
    # ---------------------------------------------------------------- blank
    RuleSpec("FR-BLANK-001", "分团委审核确认栏留空", "school_form", "hard", "分团委审核确认为入团积极分子", "提交时签名/日期/文字全部留空", "院团委提交要求", ("分团委审核确认为入团积极分子",)),
    RuleSpec("FR-BLANK-002", "分团委审核意见栏留空", "school_form", "hard", "分团委审核意见", "提交时全空", "院团委提交要求", ("分团委审核意见",)),
    RuleSpec("FR-BLANK-003", "校团委意见栏留空", "school_form", "hard", "校团委意见", "提交时全空", "院团委提交要求", ("校团委意见",)),
    # ---------------------------------------------------------------- 8 hours
    RuleSpec("FR-EIGHT-001", "8学时表为空", "central", "hard", "8学时团前教育", "至少 4 行、合计≥8", "细则第十二条/PDF批注", ("8学时团前教育表为空", "8 学时团前教育表为空")),
    RuleSpec("FR-EIGHT-002", "8学时学时数字", "school_form", "hard", "8学时团前教育", "每行学时为数字", "院团委表单", ("学时不是数字",)),
    RuleSpec("FR-EIGHT-003", "8学时日期/时序", "red_pen", "hard", "8学时团前教育", "完整日期；在分团委审核确认之后（支部决议后预留最近工作日）、发展对象之前", "PDF批注/细则", ("缺少时间", "早于成为入团积极分子", "应在支部决议之后", "开课时间应在分团委审核确认之后", "晚于发展对象确立日期")),
    RuleSpec("FR-EIGHT-004", "8学时地点", "red_pen", "hard", "8学时团前教育", "线下教室/楼/室；不能线上", "PDF批注：线下教室", ("缺少地点", "地点应为线下", "地点请写明", "地点过于笼统")),
    RuleSpec("FR-EIGHT-005", "8学时内容", "school_form", "hard", "8学时团前教育", "内容非空", "院团委表单", ("缺少内容",)),
    RuleSpec("FR-EIGHT-006", "8学时证明人", "red_pen", "hard", "8学时团前教育", "证明人整列留空手写", "PDF批注：手写签名", ("证明人应留空",)),
    RuleSpec("FR-EIGHT-007", "8学时合计", "central", "hard", "8学时团前教育", "合计≥8", "细则第十二条", ("8学时合计不足", "8 学时合计不足")),
    # ---------------------------------------------------------------- talks
    RuleSpec("FR-TALK-001", "谈心谈话次数", "central", "hard", "谈心谈话", "≥2 次真实谈话", "细则第十一条/PDF批注", ("谈心谈话至少",)),
    RuleSpec("FR-TALK-002", "谈心谈话日期/3个月窗口", "red_pen", "hard", "谈心谈话", "在分团委审核确认之后（支部决议后预留最近工作日）、发展对象之前、3个月培养考察期内", "校团委红笔：3个月内即可", ("日期格式不正确或为空", "早于成为入团积极分子", "早于支部决议日期", "应在分团委审核确认之后", "超出3个月培养考察期", "超出 3 个月", "晚于发展对象确立日期")),
    RuleSpec("FR-TALK-003", "谈心谈话签名", "red_pen", "hard", "谈心谈话", "谈话人姓名留空手写、日期打印", "PDF批注：手写签名", ("谈话人姓名应留空",)),
    RuleSpec("FR-TALK-004", "谈心谈话内容", "school_form", "hard", "谈心谈话", "内容非空", "院团委表单", ("谈话内容为空",)),
    RuleSpec("FR-TALK-005", "谈心谈话由培养联系人谈", "red_pen", "reminder", "谈心谈话", "正文或签名能看出培养联系人", "校团委红笔：培养联系人谈话", ("未看出由培养联系人谈",)),
    RuleSpec("FR-TALK-006", "谈心谈话间隔（可选）", "tool_heuristic", "reminder", "谈心谈话", "默认关闭；只有配置 talk_interval_days>0 时才提醒", "本地配置", ("间隔不足",)),
    RuleSpec("FR-TALK-007", "谈心谈话第三视角", "school_form", "hard", "谈心谈话", "从第三视角写，如“通过谈话，该同志……”；不能出现“我/我们”；缺少标准开头仅提醒", "院团委新要求 2026-11-28", ("第三视角", "通过谈话")),
    # ---------------------------------------------------------------- development
    RuleSpec("FR-DEV-001", "发展对象推荐理由", "school_form", "hard", "发展对象", "非空且含完整句式", "PDF批注/范本", ("推荐理由不能为空",)),
    RuleSpec("FR-DEV-005", "推荐理由标准结句", "school_form", "hard", "发展对象", "具体推荐理由后需加“经XX班团支部讨论决定，同意推荐XX同志为团员发展对象。”", "院团委新要求 2026-11-28", ("标准结句", "经XX班团支部讨论决定", "建议写明“经XX团支部讨论决定", "建议写明")),
    RuleSpec("FR-DEV-002", "发展对象推荐理由措辞", "red_pen", "hard", "发展对象", "同意推荐 xx 同志 为团员发展对象", "校团委红笔：完整句式", ("同意推荐", "团员发展对象", "推荐理由应写成")),
    RuleSpec("FR-DEV-003", "发展对象日期", "red_pen", "hard", "发展对象", "签名日期完整且在支部决议落款日期后≥3个月", "PDF批注/细则", ("发展对象确立日期", "培养考察期未满", "缺少支部决议落款日期/名单积极分子时间")),
    RuleSpec("FR-DEV-004", "发展对象支部书记签名", "red_pen", "hard", "支部书记签名", "姓名留空手写、日期打印", "PDF批注：签字手写", ("发展对象支部书记签名",)),
    # ---------------------------------------------------------------- layout
    RuleSpec("FR-LAYOUT-001", "四页页数", "school_form", "hard", "页面结构", "Word 渲染正好 4 页", "PDF批注/院团委要求", ("页数应为", "页数应为4页")),
    RuleSpec("FR-LAYOUT-002", "四页章节/页首", "school_form", "hard", "页面结构", "第1页谈话、第2页积极分子+8学时、第3页谈心、第4页发展对象", "PDF批注/院团委要求", ("缺少“", "不应出现", "页首不是", "没有文本内容")),
    RuleSpec("FR-LAYOUT-003", "页面渲染失败/需人工", "tool_heuristic", "manual", "页面结构", "Word 优先；LibreOffice 兜底时人工复核", "工具规则", ("无法渲染", "LibreOffice", "需人工复核")),
)


def resolve_rule_id(section: str, message: str) -> str:
    combined = _norm(section) + "|" + _norm(message)
    # 发展对象签名与支部决议签名共用 section，先按“发展对象”区分
    if "发展对象支部书记签名" in combined:
        return "FR-DEV-004"
    # “培养联系人”也出现在谈心谈话提醒里，先归谈心规则
    if "未看出由培养联系人谈" in combined:
        return "FR-TALK-005"
    # 版式问题优先归 LAYOUT，避免“谈话人签字”被 APPLY-005 抢走
    if "页面结构" in combined:
        if "无法渲染" in combined or "LibreOffice" in combined:
            return "FR-LAYOUT-003"
        if "页数应为" in combined:
            return "FR-LAYOUT-001"
        return "FR-LAYOUT-002"
    for rule in RULES:
        for pattern in rule.match:
            if _norm(pattern) and _norm(pattern) in combined:
                return rule.rule_id
    return "FR-UNCLASSIFIED"


def get_rule(rule_id: str) -> RuleSpec | None:
    for rule in RULES:
        if rule.rule_id == rule_id:
            return rule
    return None


def catalog_dict() -> list[dict]:
    return [asdict(rule) for rule in RULES]


def rule_ids() -> set[str]:
    return {rule.rule_id for rule in RULES}


def validate_catalog() -> list[str]:
    problems: list[str] = []
    seen: set[str] = set()
    for rule in RULES:
        if rule.rule_id in seen:
            problems.append(f"重复 rule_id：{rule.rule_id}")
        seen.add(rule.rule_id)
        if rule.authority not in (
            "red_pen", "central", "beijing", "school_form", "tool_heuristic", "manual_only"
        ):
            problems.append(f"{rule.rule_id} authority 非法：{rule.authority}")
        if rule.default_severity not in ("hard", "reminder", "manual"):
            problems.append(f"{rule.rule_id} severity 非法：{rule.default_severity}")
    return problems
