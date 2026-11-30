"""文档验证器：基础验证与基于硬性要求的严格验证。"""

from __future__ import annotations

import re
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Optional

from docx import Document

from document_validator.core import (
    add_months,
    default_rules_path,
    find_cell_by_label,
    format_chinese_date,
    normalize_text,
    parse_date_full,
    parse_date_year_month,
    safe_get_cell,
    safe_load_docx,
)
from document_validator.rules import RuleSet, load_rules


# 固定行列位置读不到值时，按字段名回退到标签查找。
# 不同班级的表格合并方式可能略有差异，这样可以避免误报“不能为空”。
_FIELD_LABEL_FALLBACKS: dict[str, tuple[str, ...]] = {
    "姓名": ("姓名",),
    "性别": ("性别",),
    "出生年月": ("出生年月", "出生"),
    "曾用名": ("曾用名",),
    "民族": ("民族",),
    "学院年级": ("学院年级",),
    "所在团支部": ("所在团支部",),
    "何时提出入团申请": ("何时提出入团申请",),
    "现任职务": ("现任职务",),
    "谈话人": ("谈话人",),
    "谈话时间": ("谈话时间",),
    "支部决议": ("支部决议",),
    "分团委审核确认": ("分团委审核",),
}


class DocumentValidator:
    """基于 JSON 规则的基础文档验证器。"""

    def __init__(self, rules: RuleSet | str | Path | None = None):
        """初始化验证器。

        Args:
            rules: RuleSet 对象、规则文件路径，或 None 使用默认规则。
        """
        if isinstance(rules, RuleSet):
            self.rules = rules
        elif rules is None:
            self.rules = load_rules(default_rules_path())
        else:
            self.rules = load_rules(rules)
        self.errors: list[str] = []
        self.warnings: list[str] = []

    # -----------------------------------------------------------------------
    # 字段读取
    # -----------------------------------------------------------------------

    def get_field_value(self, doc: Document, field_rule: Any) -> str:
        """根据字段规则从文档中读取值。

        优先按标签查找（对不同列数的模板更稳），标签找不到时再回退到
        规则文件里的固定行列位置。
        """
        location = field_rule.location
        if location.get("类型") != "表格":
            return ""
        table_idx = location.get("表格索引", 0)
        row = location.get("行", 0)
        col = location.get("列", 0)

        if table_idx >= len(doc.tables):
            return ""

        table = doc.tables[table_idx]
        keywords = _FIELD_LABEL_FALLBACKS.get(field_rule.field_name, ())
        if keywords:
            found = find_cell_by_label(table, keywords)
            if found:
                return found
        return safe_get_cell(table, row, col)

    # -----------------------------------------------------------------------
    # 规则验证
    # -----------------------------------------------------------------------

    def _check_text(self, value: str, rules: dict[str, Any]) -> list[str]:
        """文本类型验证。"""
        errors: list[str] = []
        if rules.get("不能为空") and not value:
            errors.append("不能为空")
            return errors

        if "最小长度" in rules and len(value) < rules["最小长度"]:
            errors.append(f"长度不足，最小长度为{rules['最小长度']}")

        if "最大长度" in rules and len(value) > rules["最大长度"]:
            errors.append(f"长度超过限制，最大长度为{rules['最大长度']}")

        if "不能包含特殊字符" in rules:
            for char in rules["不能包含特殊字符"]:
                if char in value:
                    errors.append(f"不能包含特殊字符：{char}")
        return errors

    def _check_option(self, value: str, rules: dict[str, Any]) -> list[str]:
        """选项验证。"""
        options = rules.get("选项", [])
        if value not in options:
            return [f"必须是以下选项之一：{', '.join(options)}"]
        return []

    def _check_date(self, value: str, rules: dict[str, Any]) -> list[str]:
        """日期格式验证：根据“日期格式”判断是否需要精确到日。"""
        date_text = normalize_text(value)
        for separator in ("：", ":"):
            if separator in date_text:
                date_text = date_text.split(separator)[-1].strip()

        formats = rules.get("日期格式", [])
        needs_day = any("D" in fmt or "日" in fmt for fmt in formats)

        if needs_day:
            if parse_date_full(date_text):
                return []
            return ["日期格式不正确"]

        # 只要求年月：出现“日”说明填写过细
        if "日" in date_text:
            return ["日期格式不正确（应只填写到月，不能包含“日”）"]
        if parse_date_year_month(date_text):
            return []
        return ["日期格式不正确"]

    def _check_regex(self, value: str, rules: dict[str, Any]) -> list[str]:
        """正则验证。"""
        pattern = rules.get("正则表达式", "")
        if not pattern or not re.match(pattern, value):
            return ["格式不符合要求"]
        return []

    @staticmethod
    def _normalize_contains_text(text: str) -> str:
        """统一空白和常见全半角标点，避免因冒号写法不同造成误报。"""
        return (
            re.sub(r"\s+", "", text)
            .replace("：", ":")
            .replace("，", ",")
            .replace("、", ",")
        )

    def _check_contains(self, value: str, keywords: Any) -> list[str]:
        """关键词包含验证（忽略空白和全半角冒号差异）。"""
        if isinstance(keywords, str):
            keywords = [keywords]
        normalized_value = self._normalize_contains_text(value)
        missing = [
            kw
            for kw in keywords
            if self._normalize_contains_text(str(kw)) not in normalized_value
        ]
        if missing:
            return [f"必须包含：{', '.join(missing)}"]
        return []

    def validate_field(self, doc: Document, field_rule: Any) -> list[str]:
        """验证单个字段，返回错误列表。"""
        errors: list[str] = []
        value = self.get_field_value(doc, field_rule)
        rules = field_rule.rules

        # 处理允许为空
        if not rules.get("必填", False) and not value:
            allowed_empty = rules.get("允许为空值", [])
            if value in allowed_empty or not allowed_empty:
                return []

        # 必填检查
        if rules.get("必填", False) and not value:
            errors.append(f"{field_rule.field_name}：不能为空")
            return errors

        # 文本类型
        if rules.get("类型") == "文本":
            errors.extend(f"{field_rule.field_name}：{msg}" for msg in self._check_text(value, rules))

        # 选项
        if "选项" in rules:
            errors.extend(f"{field_rule.field_name}：{msg}" for msg in self._check_option(value, rules))

        # 日期格式（仅完整日期）
        if rules.get("格式") == "日期" and "日期格式" in rules:
            errors.extend(f"{field_rule.field_name}：{msg}" for msg in self._check_date(value, rules))

        # 正则
        if rules.get("格式") == "正则" and "正则表达式" in rules:
            errors.extend(f"{field_rule.field_name}：{msg}" for msg in self._check_regex(value, rules))

        # 必须包含
        for key in ("必须包含", "必须包含关键词"):
            if key in rules:
                errors.extend(f"{field_rule.field_name}：{msg}" for msg in self._check_contains(value, rules[key]))

        # 必须包含日期
        if rules.get("必须包含日期"):
            if "年" not in value or "月" not in value or "日" not in value:
                errors.append(f"{field_rule.field_name}：必须包含日期信息（年月日）")

        return errors

    def _validate_loaded_doc(self, doc: Document, doc_path: Path) -> dict[str, Any]:
        """对已加载的文档执行字段规则验证，避免重复解析同一个文件。"""
        all_errors: list[str] = []
        for field_rule in self.rules.fields:
            all_errors.extend(self.validate_field(doc, field_rule))

        return {
            "文档路径": str(doc_path),
            "总检查项": len(self.rules.fields),
            "错误数量": len(all_errors),
            "是否通过": len(all_errors) == 0,
            "错误列表": all_errors,
            "警告列表": [],
        }

    def validate(self, doc_path: str | Path) -> dict[str, Any]:
        """验证整个文档。"""
        doc_path = Path(doc_path)
        doc = safe_load_docx(doc_path)
        if doc is None:
            return {
                "文档路径": str(doc_path),
                "总检查项": len(self.rules.fields),
                "错误数量": 1,
                "是否通过": False,
                "错误列表": ["无法读取文档或文档格式不支持"],
                "警告列表": [],
            }

        return self._validate_loaded_doc(doc, doc_path)

    def print_report(self, result: dict[str, Any]) -> None:
        """打印基础验证报告。"""
        print("\n" + "=" * 60)
        print("验证报告")
        print("=" * 60)
        print(f"文档：{result['文档路径']}")
        print(f"总检查项：{result['总检查项']}")
        print(f"错误数量：{result['错误数量']}")
        print(f"验证结果：{'✅ 通过' if result['是否通过'] else '❌ 未通过'}")

        if result.get("错误列表"):
            print("\n错误详情：")
            for i, error in enumerate(result["错误列表"], 1):
                print(f"  {i}. {error}")
        else:
            print("\n✅ 所有检查项均通过！")

        print("=" * 60)


class StrictValidator(DocumentValidator):
    """严格验证器，基于院团委硬性要求。"""

    def __init__(self, rules: RuleSet | str | Path | None = None):
        super().__init__(rules)

    # -----------------------------------------------------------------------
    # 字段智能读取（兼容历史行为）
    # -----------------------------------------------------------------------

    def smart_get_field(
        self,
        doc: Document,
        label_keywords: list[str],
        fallback_position: tuple[int, int, int] | None = None,
        exact_match: bool = False,
    ) -> str:
        """先按标签查找字段，失败时回退到固定位置。"""
        if doc.tables:
            value = find_cell_by_label(
                doc.tables[0],
                label_keywords,
                search_rows=range(len(doc.tables[0].rows)),
                exact_match=exact_match,
            )
            if value:
                return value
        if fallback_position:
            table_idx, row, col = fallback_position
            if table_idx < len(doc.tables):
                return safe_get_cell(doc.tables[table_idx], row, col)
        return ""

    # -----------------------------------------------------------------------
    # 硬性要求验证
    # -----------------------------------------------------------------------

    def validate_minzu_format(self, doc: Document) -> list[str]:
        """民族必须以'族'结尾。"""
        errors: list[str] = []
        minzu_text = self.smart_get_field(doc, ["民族", "民 族"], (0, 3, 5))

        if not minzu_text:
            errors.append("【硬性要求】民族：不能为空")
            return errors

        if "学院" in minzu_text or "年级" in minzu_text or "专业" in minzu_text:
            errors.append(f"【硬性要求】民族：填写错误（当前为'{minzu_text}'），请检查是否填写在正确的栏位")
            return errors

        if not minzu_text.endswith("族"):
            errors.append(f"【硬性要求】民族：必须以'族'结尾（当前为'{minzu_text}'，应改为'{minzu_text}族'）")
        return errors

    def validate_birth_date_format(self, doc: Document) -> list[str]:
        """出生年月只到月份，不含“日”，并做年份/月份合理性检查。"""
        errors: list[str] = []
        birth_text = self.smart_get_field(doc, ["出生年月", "出生"], (0, 2, 8))

        if not birth_text:
            errors.append("【硬性要求①】出生年月：不能为空")
            return errors

        if "日" in birth_text:
            errors.append("【硬性要求①】出生年月：只需要填写到xx年xx月，不需要具体到日（当前包含'日'）")
            return errors

        clean = re.sub(r"\s+", "", birth_text)
        match = re.match(r"^(\d{4})年(\d{1,2})月", clean)
        if not match:
            errors.append("【硬性要求①】出生年月：格式应为'YYYY年MM月'，例如：2006年9月")
            return errors

        year, month = int(match.group(1)), int(match.group(2))
        current_year = datetime.now().year
        if year < 1900 or year > current_year:
            errors.append(f"【硬性要求①】出生年月：年份不合理（当前为{year}年），请核对")
        if not 1 <= month <= 12:
            errors.append(f"【硬性要求①】出生年月：月份不合理（当前为{month}月），应为1-12月")

        # 与入团申请日期对照，防止把出生年份写成申请年份（如 2025年12月）
        if 1900 <= year <= current_year and 1 <= month <= 12:
            apply_text = self.smart_get_field(doc, ["何时提出入团申请"], (0, 4, 8), exact_match=True)
            apply_date = parse_date_full(apply_text)
            if apply_date:
                age = apply_date.year - year - (1 if apply_date.month < month else 0)
                # 只填到年月，无法判断生日当天；这里只在“确定已满 28 周岁”时报错，
                # 避免出生月份与申请月份相同的边界情况误报。
                years_diff = apply_date.year - year
                definitely_over_28 = years_diff > 28 or (
                    years_diff == 28 and apply_date.month > month
                )

                if age < 0:
                    errors.append(
                        f"【硬性要求①】出生年月：与入团申请日期不匹配。"
                        f"出生年月（{year}年{month}月）晚于入团申请日期"
                        f"（{format_chinese_date(apply_date)}），请核对"
                    )
                elif age > 100:
                    errors.append(
                        f"【硬性要求①】出生年月：与入团申请日期不匹配。"
                        f"按{year}年{month}月计算，申请时已{age}周岁，请核对出生年份"
                    )
                elif age < 14:
                    errors.append(
                        f"【硬性要求①】出生年月：与入团申请日期不匹配。"
                        f"按{year}年{month}月计算，{format_chinese_date(apply_date)}申请时仅{age}周岁"
                        f"（入团须年满14周岁），请核对出生年份"
                    )
                elif definitely_over_28:
                    errors.append(
                        f"【硬性要求①】出生年月：按{year}年{month}月计算，"
                        f"{format_chinese_date(apply_date)}申请时已满28周岁，"
                        f"不符合入团年龄条件（团章规定年龄在28周岁以下）"
                    )

        return errors

    def validate_apply_date_format(self, doc: Document) -> list[str]:
        """入团申请日期必须具体到日。"""
        errors: list[str] = []
        apply_text = self.smart_get_field(doc, ["何时提出入团申请"], (0, 4, 8), exact_match=True)

        if not apply_text:
            errors.append("【硬性要求②】何时提出入团申请：不能为空")
            return errors

        if not parse_date_full(apply_text):
            errors.append("【硬性要求②】何时提出入团申请：日期格式不正确，应为'YYYY年MM月DD日'或'YYYY.MM.DD'格式")
        return errors

    def validate_talk_date_logic(self, doc: Document) -> list[str]:
        """谈话日期在申请后一个月内，且谈话人格式正确。"""
        errors: list[str] = []
        apply_text = self.smart_get_field(doc, ["何时提出入团申请"], (0, 4, 8), exact_match=True)
        apply_date = parse_date_full(apply_text)

        talk_text = self.smart_get_field(doc, ["谈话时间"], (0, 6, 8))
        talk_text_clean = normalize_text(talk_text)
        talk_date = parse_date_full(talk_text_clean)

        if not apply_date:
            errors.append("【硬性要求③】无法验证谈话日期：入团申请日期格式不正确或为空")
            return errors

        if not talk_date:
            talk_content = self.smart_get_field(doc, ["谈话记录", "申请人\n谈话"], (0, 7, 2))
            if not talk_content or len(talk_content) < 20:
                errors.append("【硬性要求③】谈话内容缺失：没有找到谈话时间和谈话记录，请确保填写了完整的谈话信息")
            else:
                errors.append("【硬性要求③】谈话时间：日期格式不正确或为空，应为'YYYY年MM月DD日'或'YYYY.MM.DD'格式")
            return errors

        if talk_date < apply_date:
            errors.append(
                f"【硬性要求③】谈话日期错误：谈话日期（{format_chinese_date(talk_date)}）"
                f"不能在入团申请日期（{format_chinese_date(apply_date)}）之前"
            )

        one_month_later = apply_date + timedelta(days=30)
        if talk_date > one_month_later:
            errors.append(
                f"【硬性要求③】谈话日期超期：谈话应在提交入团申请书后的一个月内进行。"
                f"申请日期：{format_chinese_date(apply_date)}，"
                f"最晚应于{format_chinese_date(one_month_later)}前谈话，"
                f"当前谈话日期：{format_chinese_date(talk_date)}"
            )

        # 谈话人格式检查
        talker_text = safe_get_cell(doc.tables[0], 6, 2) if doc.tables else ""
        if talker_text and "谈话人：" in talker_text:
            name = talker_text.replace("谈话人：", "").strip()
            if not name or len(name) < 2:
                errors.append("【硬性要求③】谈话人：谈话人姓名不能为空或过短")
        return errors

    def validate_resolution_date_logic(self, doc: Document) -> list[str]:
        """支部决议日期在谈话后一个月内，不能是当天。"""
        errors: list[str] = []
        talk_text = self.smart_get_field(doc, ["谈话时间"], (0, 6, 8))
        talk_text_clean = normalize_text(talk_text)
        talk_date = parse_date_full(talk_text_clean)

        resolution_text = self.smart_get_field(doc, ["支部决议"], (0, 9, 2))
        if not resolution_text or len(resolution_text) < 10:
            errors.append("【硬性要求④】支部决议：内容缺失，请确保填写了支部决议")
            return errors

        resolution_date = parse_date_full(resolution_text)

        if not talk_date:
            errors.append("【硬性要求④】无法验证支部决议日期：谈话日期格式不正确或为空")
            return errors

        if not resolution_date:
            errors.append("【硬性要求④】支部决议日期：日期格式不正确或为空，应为'YYYY年MM月DD日'格式")
            return errors

        if resolution_date.date() == talk_date.date():
            errors.append(
                f"【硬性要求④】支部决议日期错误：不能是谈话完的当天。"
                f"谈话日期：{format_chinese_date(talk_date)}，"
                f"支部决议日期：{format_chinese_date(resolution_date)}"
            )

        if resolution_date < talk_date:
            errors.append(
                f"【硬性要求④】支部决议日期错误：不能在谈话日期之前。"
                f"谈话日期：{format_chinese_date(talk_date)}，"
                f"支部决议日期：{format_chinese_date(resolution_date)}"
            )

        one_month_after_talk = talk_date + timedelta(days=30)
        if resolution_date > one_month_after_talk:
            errors.append(
                f"【硬性要求④】支部决议日期超期：应在申请人谈话后的一个月内。"
                f"谈话日期：{format_chinese_date(talk_date)}，"
                f"最晚应于{format_chinese_date(one_month_after_talk)}前决议，"
                f"当前决议日期：{format_chinese_date(resolution_date)}"
            )

        if "同意" not in resolution_text:
            errors.append("【硬性要求④】支部决议内容：必须包含'同意'字样")
        if "为入团积极分子" not in resolution_text:
            errors.append("【硬性要求④】支部决议内容：必须包含'为入团积极分子'字样")
        return errors

    def check_three_month_observation(self, doc: Document) -> list[str]:
        """考察期是否满三个月（以分团委审核确认日期为起点，作为警告）。"""
        warnings: list[str] = []

        confirm_text = self.smart_get_field(doc, ["分团委审核"], (0, 12, 2))
        confirm_date = parse_date_full(confirm_text) or parse_date_year_month(confirm_text)
        if not confirm_date:
            # 兼容尚未填写分团委审核日期的旧文档，退回支部决议日期
            resolution_text = self.smart_get_field(doc, ["支部决议"], (0, 9, 2))
            confirm_date = parse_date_full(resolution_text)

        if not confirm_date:
            return warnings

        earliest_develop = add_months(confirm_date, 3)
        develop_text = self.smart_get_field(doc, ["团支部推荐理由"], (0, 27, 2))
        develop_date = parse_date_full(develop_text) or parse_date_year_month(develop_text)

        if develop_date:
            if develop_date < earliest_develop:
                warnings.append(
                    f"【硬性要求④】考察期提醒：发展对象确立日期早于培养考察期满三个月。"
                    f"分团委审核确认日期：{format_chinese_date(confirm_date)}，"
                    f"最早可发展日期：{format_chinese_date(earliest_develop)}，"
                    f"当前发展对象日期：{format_chinese_date(develop_date)}"
                    f"（不含寒暑假，请人工核对）"
                )
        else:
            today = datetime.now()
            if today < earliest_develop:
                days_remaining = (earliest_develop - today).days
                warnings.append(
                    f"【硬性要求④】考察期提醒：确立为入团积极分子后培养考察期应满三个月。"
                    f"分团委审核确认日期：{format_chinese_date(confirm_date)}，"
                    f"还需{days_remaining}天才能发展（最早可发展日期：{format_chinese_date(earliest_develop)}，"
                    f"不含寒暑假，请人工核对）"
                )
        return warnings

    # -----------------------------------------------------------------------
    # 总体验证
    # -----------------------------------------------------------------------

    def validate(self, doc_path: str | Path) -> dict[str, Any]:
        """执行严格验证。"""
        doc_path = Path(doc_path)
        doc = safe_load_docx(doc_path)
        if doc is None:
            return {
                "文档路径": str(doc_path),
                "总检查项": len(self.rules.fields),
                "错误数量": 1,
                "是否通过": False,
                "错误列表": ["【硬性要求】无法读取文档或文档格式不支持"],
                "警告列表": [],
                "硬性要求错误": 1,
                "考察期警告": 0,
            }

        # 基础验证与硬性检查复用同一份已加载的文档，避免重复解析
        basic_result = self._validate_loaded_doc(doc, doc_path)

        hard_errors: list[str] = []
        hard_errors.extend(self.validate_minzu_format(doc))
        hard_errors.extend(self.validate_birth_date_format(doc))
        hard_errors.extend(self.validate_apply_date_format(doc))
        hard_errors.extend(self.validate_talk_date_logic(doc))
        hard_errors.extend(self.validate_resolution_date_logic(doc))

        observation_warnings = self.check_three_month_observation(doc)

        all_errors = basic_result["错误列表"] + hard_errors

        return {
            **basic_result,
            "错误数量": len(all_errors) + len(observation_warnings),
            "是否通过": len(hard_errors) == 0,
            "错误列表": all_errors,
            "警告列表": observation_warnings,
            "硬性要求错误": len(hard_errors),
            "考察期警告": len(observation_warnings),
        }

    def print_report(self, result: dict[str, Any]) -> None:
        """打印严格验证报告。"""
        print("\n" + "=" * 60)
        print("严格验证报告（基于硬性要求）")
        print("=" * 60)
        print(f"文档：{result['文档路径']}")
        print(f"总检查项：{result['总检查项']}")
        basic_count = result["错误数量"] - result.get("硬性要求错误", 0) - result.get("考察期警告", 0)
        print(f"基础验证错误：{max(0, basic_count)}")
        print(f"硬性要求错误：{result.get('硬性要求错误', 0)}")
        print(f"考察期警告：{result.get('考察期警告', 0)}")
        print(f"总错误/警告数：{result['错误数量']}")
        is_pass = result.get("硬性要求错误", 0) == 0
        print(f"验证结果：{'✅ 通过' if is_pass else '❌ 未通过（存在硬性要求错误）'}")

        if result.get("错误列表"):
            print("\n【错误详情】")
            for i, error in enumerate(result["错误列表"], 1):
                error_type = "⚠️ 硬性要求" if "硬性要求" in error else "❌"
                print(f"  {i}. {error_type} {error}")

        if result.get("警告列表"):
            print("\n【警告信息】")
            for i, warning in enumerate(result["警告列表"], 1):
                print(f"  {i}. ⚠️ {warning}")

        if not result.get("错误列表") and not result.get("警告列表"):
            print("\n✅ 所有检查项均通过！")

        print("=" * 60)
        print("\n硬性要求说明：")
        print("• 年龄：年满14周岁、不满28周岁（团章）")
        print("• 培养联系人：1-2名团员或党员")
        print("• 民族：必须以'族'结尾（例如：汉族、回族）")
        print("① 出生年月：只需填写到xx年xx月，不需要具体到日")
        print("② 入团申请日期：需要具体到日")
        print("③ 谈话日期：应在提交入团申请书后的一个月内，谈话人只写人名即可，不用标明职务")
        print("④ 支部决议：日期应在谈话后的一个月内，不能是谈话当天，考察期应满三个月")
