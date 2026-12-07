"""法定节假日/调休 + 校历寒暑假 + 缺失年份严苛范围。"""

from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from typing import Any, Iterable

from document_validator.core import add_months, parse_date_full

try:  # pragma: no cover - 依赖环境
    import chinese_calendar
except Exception:  # noqa: BLE001
    chinese_calendar = None


HOLIDAY_NAMES = {
    "New Year's Day": "元旦",
    "Spring Festival": "春节",
    "Tomb-sweeping Day": "清明节",
    "Labour Day": "劳动节",
    "Dragon Boat Festival": "端午节",
    "Mid-autumn Festival": "中秋节",
    "National Day": "国庆节",
    "new_years_day": "元旦",
    "spring_festival": "春节",
    "tomb_sweeping_day": "清明节",
    "labour_day": "劳动节",
    "dragon_boat_festival": "端午节",
    "mid_autumn_festival": "中秋节",
    "national_day": "国庆节",
}


@dataclass(frozen=True)
class CalendarRange:
    start: date
    end: date
    name: str

    def contains(self, d: date) -> bool:
        return self.start <= d <= self.end


def parse_date_value(value: Any) -> date | None:
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    if not text:
        return None
    iso = re.fullmatch(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", text)
    if iso:
        try:
            return date(int(iso.group(1)), int(iso.group(2)), int(iso.group(3)))
        except ValueError:
            return None
    parsed = parse_date_full(text)
    return parsed.date() if parsed else None


class HolidayCalendar:
    """判断某个日期能不能作为表单事件日期。

    - 法定节假日/调休：chinesecalendar（2004-2026）。
    - 校历寒暑假：config 的 calendar_overrides；缺失年份用严苛范围：
      寒假 1 月 1 日–3 月 1 日；暑假 7 月 1 日–9 月 7 日。
    """

    def __init__(
        self,
        calendar_overrides: dict[str, dict[str, Any]] | None = None,
        strict_missing_calendar: bool = True,
    ):
        self.strict_missing_calendar = strict_missing_calendar
        self.term_ranges: list[CalendarRange] = []
        self.vacation_ranges: list[CalendarRange] = []
        self._load_overrides(calendar_overrides or {})

    # ------------------------------------------------------------------
    # 校历
    # ------------------------------------------------------------------
    def _load_overrides(self, overrides: dict[str, dict[str, Any]]) -> None:
        for key, data in overrides.items():
            start = parse_date_value(data.get("start"))
            if start is None:
                continue
            for field_name, label in (("winter_vacation", "寒假"), ("summer_vacation", "暑假")):
                value = data.get(field_name)
                if not value or len(value) != 2:
                    continue
                vac_start = parse_date_value(value[0])
                vac_end = parse_date_value(value[1])
                if vac_start is None or vac_end is None or vac_end < vac_start:
                    continue
                term_end = vac_start - timedelta(days=1)
                if start <= term_end:
                    self.term_ranges.append(CalendarRange(start, term_end, f"{key} 学期"))
                self.vacation_ranges.append(CalendarRange(vac_start, vac_end, label))
        self.term_ranges.sort(key=lambda r: r.start)
        self.vacation_ranges.sort(key=lambda r: r.start)

    def _in_explicit_vacation(self, d: date) -> bool:
        return any(r.contains(d) for r in self.vacation_ranges)

    def _in_explicit_term(self, d: date) -> bool:
        return any(r.contains(d) for r in self.term_ranges)

    def _strict_vacation(self, d: date) -> bool:
        return (
            d.month in (1, 2)
            or (d.month == 3 and d.day == 1)
            or d.month in (7, 8)
            or (d.month == 9 and d.day <= 7)
        )

    def is_vacation(self, d: date) -> bool:
        if self._in_explicit_vacation(d):
            return True
        if self._in_explicit_term(d):
            return False
        if self.strict_missing_calendar:
            return self._strict_vacation(d)
        return False

    # ------------------------------------------------------------------
    # 法定节假日
    # ------------------------------------------------------------------
    def is_workday(self, d: date) -> bool | None:
        if chinese_calendar is None:
            return None
        try:
            return bool(chinese_calendar.is_workday(d))
        except Exception:  # noqa: BLE001
            return None

    def holiday_name(self, d: date) -> str | None:
        if chinese_calendar is None:
            return None
        try:
            detail = chinese_calendar.get_holiday_detail(d)
        except Exception:  # noqa: BLE001
            return None
        if isinstance(detail, tuple) and len(detail) == 2:
            on_holiday, name = detail
        else:
            return None
        if not on_holiday or not name:
            return None
        raw = str(name)
        if "." in raw:
            raw = raw.rsplit(".", 1)[-1]
        return HOLIDAY_NAMES.get(raw, raw)

    # ------------------------------------------------------------------
    # 对外判断
    # ------------------------------------------------------------------
    def is_allowed_event_date(self, d: date) -> tuple[bool | None, str]:
        """返回 (是否允许, 原因)。None 表示超出可判断范围。"""
        if self.is_vacation(d):
            return False, "寒暑假"
        workday = self.is_workday(d)
        if workday is None:
            return None, "日期超出可判断范围（缺节假日/校历数据）"
        if not workday:
            if d.weekday() >= 5:
                # 可能是调休上班日；is_workday 已经给出 False，说明不是
                return False, "周末"
            name = self.holiday_name(d)
            return False, f"法定节假日（{name}）" if name else "非工作日"
        return True, "工作日"

    def describe(self, d: date) -> str:
        allowed, reason = self.is_allowed_event_date(d)
        return reason if allowed is not True else "工作日"

    def next_allowed_workday(self, after_date: date) -> date:
        """返回严格晚于 after_date 的最近可用工作日（跳过周末、法定节假日、寒暑假；含调休上班日）。"""
        cur = after_date + timedelta(days=1)
        for _ in range(365):
            allowed, _ = self.is_allowed_event_date(cur)
            if allowed is True:
                return cur
            if allowed is None and not self.is_vacation(cur) and cur.weekday() < 5:
                return cur
            cur += timedelta(days=1)
        return after_date + timedelta(days=1)

    # ------------------------------------------------------------------
    # 3 个月培养考察期
    # ------------------------------------------------------------------
    def vacation_days_between(self, start: date, end: date) -> int:
        """统计 [start, end) 内的寒暑假天数（不含周末/法定节假日）。"""
        if end <= start:
            return 0
        count = 0
        d = start
        while d < end:
            if self.is_vacation(d):
                count += 1
            d += timedelta(days=1)
        return count

    def earliest_development_date(self, active_date: date, months: int = 3) -> date:
        """自然月满 N 个月，再把区间内的寒暑假天数补回来。"""
        base_dt = add_months(datetime.combine(active_date, time.min), months)
        base = base_dt.date()
        vacation_days = self.vacation_days_between(active_date, base)
        return base + timedelta(days=vacation_days)

    # ------------------------------------------------------------------
    # 输出
    # ------------------------------------------------------------------
    def summary(self) -> list[dict[str, str]]:
        return [
            {"start": r.start.isoformat(), "end": r.end.isoformat(), "name": r.name}
            for r in (*self.term_ranges, *self.vacation_ranges)
        ]


def iter_dates(start: date, end: date) -> Iterable[date]:
    d = start
    while d <= end:
        yield d
        d += timedelta(days=1)
