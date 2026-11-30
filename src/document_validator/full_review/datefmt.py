"""严格事件日期：`YYYY年M月D日`，月/日只允许单位数。

规则来自校团委红笔：
- 必须是中文年月日，不能是 `2025.9.9` / `2025-9-9` / `2025/9/9`；
- 月/日不允许前导零：`2025年9月9日` 可以，`2025年09月09日` 不行；
- 必须是阿拉伯数字，不能用中文数字/全角数字；
- 必须是真实存在的日期（`2025年2月30日` 不行）。

出生年月不适用本模块（仍为 `YYYY年M月`）。
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date

# 注意：用 [0-9] 而不是 \d，避免把全角数字当成合法日期。
EVENT_DATE_RE = re.compile(
    r"^(?P<year>[0-9]{4})年"
    r"(?P<month>[1-9]|1[0-2])月"
    r"(?P<day>[1-9]|[12][0-9]|3[01])日$"
)

# 用来找“看起来像日期”的 token，便于给出具体错误。
DATE_LIKE_RE = re.compile(
    r"[0-9]{4}\s*[年./-]\s*[0-9]{1,2}\s*[月./-]\s*[0-9]{1,2}\s*日?"
)

_WS_RE = re.compile(r"\s+")
# 允许字段值前面带“谈话时间：”“日期：”等标签
_LEADING_LABEL_RE = re.compile(r"^[^0-9]{0,30}[：:]\s*")

_DATE_FORMAT_HINT = "日期必须写成 YYYY年M月D日（如 2025年9月9日）"


@dataclass(frozen=True)
class EventDateResult:
    """严格日期校验结果。"""

    token: str = ""
    value: date | None = None
    error: str = ""  # "" | "missing" | "format" | "invalid"
    detail: str = ""

    @property
    def ok(self) -> bool:
        return self.error == ""

    @property
    def is_missing(self) -> bool:
        return self.error == "missing"


def clean_date_text(text: str | None) -> str:
    """去掉空白，仅用于格式判定；不改变原值。"""
    return _WS_RE.sub("", str(text or ""))


def find_date_tokens(text: str | None) -> list[str]:
    """找出文本里所有“像日期”的 token（包括不合规的）。"""
    return [m.group(0) for m in DATE_LIKE_RE.finditer(str(text or ""))]


def _parse_token(token: str) -> tuple[date | None, str, str]:
    cleaned = clean_date_text(token)
    match = EVENT_DATE_RE.fullmatch(cleaned)
    if not match:
        return None, "format", f"{_DATE_FORMAT_HINT}，当前：{token}"
    try:
        value = date(
            int(match.group("year")),
            int(match.group("month")),
            int(match.group("day")),
        )
    except ValueError:
        return None, "invalid", f"日期不存在：{token}"
    return value, "", ""


def validate_event_date_text(
    text: str | None,
    *,
    mode: str = "field",
    strict_all: bool = True,
) -> EventDateResult:
    """校验事件日期文本。

    mode:
    - ``field``：整段（去掉空白/前置标签）必须正好是一个严格日期；
    - ``embedded``：从文本里找日期 token，默认所有 token 都必须严格；
      签名类文本可用 ``strict_all=False`` 只校验最后一个 token。
    """
    raw = str(text or "")
    if mode == "field":
        cleaned = clean_date_text(_LEADING_LABEL_RE.sub("", raw))
        if not cleaned:
            return EventDateResult(error="missing", detail="日期缺失")
        match = EVENT_DATE_RE.fullmatch(cleaned)
        if not match:
            tokens = find_date_tokens(raw)
            token = tokens[0] if tokens else cleaned
            return EventDateResult(
                token=token,
                error="format",
                detail=f"{_DATE_FORMAT_HINT}，当前：{token}",
            )
        try:
            value = date(
                int(match.group("year")),
                int(match.group("month")),
                int(match.group("day")),
            )
        except ValueError:
            return EventDateResult(
                token=cleaned,
                error="invalid",
                detail=f"日期不存在：{cleaned}",
            )
        return EventDateResult(token=cleaned, value=value, detail="")

    # embedded
    tokens = find_date_tokens(raw)
    if not tokens:
        return EventDateResult(error="missing", detail="日期缺失")
    selected = tokens if strict_all else tokens[-1:]
    last_value: date | None = None
    last_token = selected[-1]
    for token in selected:
        value, error, detail = _parse_token(token)
        if error:
            return EventDateResult(token=token, error=error, detail=detail)
        last_value = value
        last_token = token
    return EventDateResult(token=last_token, value=last_value, detail="")
