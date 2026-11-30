"""严格事件日期格式测试。"""

from __future__ import annotations

from datetime import date

import pytest

from document_validator.full_review.datefmt import (
    find_date_tokens,
    validate_event_date_text,
)


@pytest.mark.parametrize(
    "text,expected",
    [
        ("2025年9月9日", date(2025, 9, 9)),
        ("2025年10月1日", date(2025, 10, 1)),
        ("2025年12月31日", date(2025, 12, 31)),
        ("2025年1月1日", date(2025, 1, 1)),
        (" 2025 年 9 月 9 日 ", date(2025, 9, 9)),
        ("谈话时间：2025年9月9日", date(2025, 9, 9)),
    ],
)
def test_accepts_strict_dates(text: str, expected: date):
    result = validate_event_date_text(text)
    assert result.ok, result.detail
    assert result.value == expected


@pytest.mark.parametrize(
    "text",
    [
        "2025年09月09日",
        "2025年9月09日",
        "2025年09月9日",
        "2025.9.9",
        "2025-9-9",
        "2025/9/9",
        "2025年9月",
        "2025年9月9",
        "二〇二五年九月九日",
        "2025年2月30日",
        "2025年13月1日",
        "2025年0月1日",
        "2025年1月0日",
        "2025年9月9日（周一）",
    ],
)
def test_rejects_non_strict_dates(text: str):
    result = validate_event_date_text(text)
    assert not result.ok
    assert result.error in ("format", "invalid")


def test_empty_is_missing():
    result = validate_event_date_text("")
    assert result.error == "missing"


def test_embedded_last_date():
    result = validate_event_date_text(
        "支部书记签名： 2025年9月9日", mode="embedded"
    )
    assert result.ok
    assert result.value == date(2025, 9, 9)


def test_embedded_strict_all_rejects_non_strict():
    text = "2025.9.9 谈话，2025年10月1日签名"
    assert validate_event_date_text(text, mode="embedded", strict_all=True).error == "format"
    # 只校验最后一个 token 时，前面的点号日期不阻塞签名日期
    result = validate_event_date_text(text, mode="embedded", strict_all=False)
    assert result.ok
    assert result.value == date(2025, 10, 1)


def test_find_date_tokens():
    tokens = find_date_tokens("2025.9.9 / 2025年10月1日 / 2025年9月")
    assert len(tokens) == 2
    assert tokens[0].strip() == "2025.9.9"
    assert "2025年10月1日" in tokens
