"""规则目录与 rule_id 解析测试。"""

from __future__ import annotations

from document_validator.full_review.rules_catalog import (
    RULES,
    resolve_rule_id,
    validate_catalog,
)


def test_catalog_is_valid_and_unique():
    assert validate_catalog() == []
    ids = [rule.rule_id for rule in RULES]
    assert len(ids) == len(set(ids))
    assert all(rule.rule_id.startswith("FR-") for rule in RULES)


def test_resolve_common_rules():
    assert resolve_rule_id("8学时团前教育", "8学时（第16行）证明人应留空手写") == "FR-EIGHT-006"
    assert resolve_rule_id("8学时团前教育", "8学时（第16行）应在支部决议之后") == "FR-EIGHT-003"
    assert resolve_rule_id("谈心谈话", "谈心谈话（第25行）谈话人姓名应留空手写") == "FR-TALK-003"
    assert resolve_rule_id("谈心谈话", "谈心谈话（第22行）未看出由培养联系人谈，请人工核对") == "FR-TALK-005"
    assert resolve_rule_id("发展对象", "推荐理由应写成“同意推荐 xx 同志 为团员发展对象。”") == "FR-DEV-002"
    assert resolve_rule_id("发展对象", "建议写明“经XX团支部讨论决定，同意推荐XX同志为团员发展对象”") == "FR-DEV-005"
    assert resolve_rule_id("分团委审核意见", "此栏应由院团委/校团委填写，团支书提交时必须留空") == "FR-BLANK-002"
    assert resolve_rule_id("页面结构", "页数应为 4 页，实际 5 页") == "FR-LAYOUT-001"
    assert resolve_rule_id("页面结构", "第 1 页缺少“谈话人签字”") == "FR-LAYOUT-002"


def test_unclassified_for_unknown():
    assert resolve_rule_id("未知章节", "未知问题") == "FR-UNCLASSIFIED"
