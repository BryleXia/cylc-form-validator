"""full_review 子包的回归测试（不依赖 Word / 桌面路径）。"""

from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest
from docx import Document
from openpyxl import Workbook

from document_validator.full_review.checks import Reviewer
from document_validator.full_review.config import LocalRules, ReviewConfig
from document_validator.full_review.holidays import HolidayCalendar
from document_validator.full_review.roster import (
    load_roster,
    parse_active_date,
    parse_grade_year,
)
from document_validator.full_review.sections import (
    is_blank_template_text,
    locate_sections,
    parse_hours,
    parse_signature_info,
    parse_talk_entry,
)


# ---------------------------------------------------------------------------
# 夹具
# ---------------------------------------------------------------------------

def _make_roster(path: Path, name: str = "张三", class_name: str = "法语253",
                 grade: str = "2025级大二", active: date = date(2026, 9, 1)) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.append(["序号", "班级", "姓名", "年级", "成为入团积极分子时间（年月日）"])
    ws.append([1, class_name, name, grade, active])
    wb.save(path)
    wb.close()
    return path


def _make_filled_docx(path: Path) -> Path:
    """构造一份 31×11、各栏都填好的样表（签名姓名留空、日期打印）。"""
    doc = Document()
    t = doc.add_table(rows=31, cols=11)

    def put(r: int, c: int, value: str) -> None:
        t.cell(r, c).text = value

    put(0, 0, "入团申请人团前培养考察表")
    put(2, 0, "姓名"); put(2, 1, "张三")
    put(2, 2, "性别"); put(2, 3, "男")
    put(2, 4, "出生年月"); put(2, 5, "2006年9月")
    put(3, 0, "曾用名"); put(3, 1, "无")
    put(3, 2, "民族"); put(3, 3, "汉族")
    put(3, 4, "学院年级"); put(3, 5, "示例学院2025级")
    put(4, 0, "所在团支部"); put(4, 1, "法语253班团支部")
    put(4, 2, "何时提出入团申请"); put(4, 3, "2026年9月10日")
    put(5, 0, "现任职务"); put(5, 1, "无")
    put(6, 0, "申请人谈话")
    put(6, 2, "谈话人：李四")
    put(6, 6, "谈话时间：2026年9月21日")
    put(7, 2,
        "受团支部委派，2026年9月21日，我与入团申请人张三同志进行了谈话。"
        "谈到对团的认识，该同志认为共青团是党的助手和后备军；"
        "在谈到入团动机时，她表示希望向团组织靠拢。"
        "通过谈话，我认为该同志符合申请入团的基本条件。\n"
        "谈话人签字：\n 2026年9月21日")
    put(8, 0, "入团积极分子确认及培养")
    put(9, 0, "支部决议")
    put(9, 1, "同意张三同志为入团积极分子。\n支部书记签名： 2026年9月29日")
    put(10, 0, "培养联系人信息")
    put(10, 2, "姓名：王五 联系方式：13800000000 职务：团支书")
    put(11, 0, "培养联系人信息")
    put(11, 2, "姓名：赵六 联系方式：13900000000 职务：辅导员")
    put(12, 0, "分团委审核确认为入团积极分子")
    put(12, 1, "分团委书记签名：（手写签字） 年 月 日")
    put(13, 0, "8学时团前教育情况")
    put(14, 0, "时间"); put(14, 2, "地点"); put(14, 4, "内容")
    put(14, 6, "学时"); put(14, 8, "证明人")
    entries = [
        ("2026年10月8日", "人文楼101", "主题团课一"),
        ("2026年10月15日", "人文楼102", "主题团课二"),
        ("2026年10月22日", "人文楼103", "主题团课三"),
        ("2026年10月29日", "人文楼104", "主题团课四"),
    ]
    for idx, (d, place, content) in enumerate(entries, start=15):
        put(idx, 0, d); put(idx, 2, place); put(idx, 4, content); put(idx, 6, "2")
    put(23, 0, "谈心谈话情况")
    put(24, 0, "通过谈话，该同志思想积极、表现良好。\n谈话人：\n2026年11月2日")
    put(25, 0, "通过谈话，该同志学习认真、乐于助人。\n谈话人：\n2026年12月2日")
    put(26, 0, "发展对象确立意见")
    put(27, 0, "团支部推荐理由")
    put(27, 1,
        "经法语253班团支部讨论决定，同意推荐张三同志为团员发展对象。\n"
        "支部书记签名： 2026年12月30日")
    put(28, 0, "分团委审核意见")
    put(28, 1, "负责人签章： 年 月 日")
    put(29, 0, "校团委意见")
    put(29, 1, "负责人签章： 年 月 日")
    put(30, 0, "注： 此表一式两份")

    # 模拟真实模板的合并结构：章节标题整行宽、谈话人/时间、联系人标签、谈心块
    for row in (0, 8, 13, 23, 26, 30):
        t.cell(row, 0).merge(t.cell(row, 10))
    t.cell(6, 0).merge(t.cell(6, 1))
    t.cell(6, 2).merge(t.cell(6, 5))
    t.cell(6, 6).merge(t.cell(6, 10))
    t.cell(7, 0).merge(t.cell(7, 1))
    t.cell(7, 2).merge(t.cell(7, 10))
    t.cell(10, 0).merge(t.cell(10, 1))
    t.cell(11, 0).merge(t.cell(11, 1))
    t.cell(24, 0).merge(t.cell(24, 10))
    t.cell(25, 0).merge(t.cell(25, 10))
    doc.save(path)
    return path


def _review_filled(tmp_path: Path, docx_path: Path):
    roster = _make_roster(tmp_path / "roster.xlsx")
    config = ReviewConfig(
        round_name="测试",
        rules_profile="2023",
        roster=roster,
        input_dir=tmp_path,
        calendar_dir=None,
        template=None,
        reference=None,
        output_dir=tmp_path / "out",
        renderer="word",
        local_rules=LocalRules(),
        calendar_overrides={
            "2026-2027-1": {
                "start": "2026-09-07",
                "winter_vacation": ["2027-01-18", "2027-03-01"],
            }
        },
    )
    reviewer = Reviewer(config)
    return reviewer.review_person(reviewer.entries[0], docx_path, skip_layout=True)


# ---------------------------------------------------------------------------
# 配置/名单
# ---------------------------------------------------------------------------
class TestRoster:
    def test_parse_grade_year(self):
        assert parse_grade_year("2025级大二", "法语253") == 2025
        assert parse_grade_year("24俄语语言文学", "24俄语学硕") == 2024
        assert parse_grade_year("2023级大四", "德语232") == 2023
        assert parse_grade_year("", "葡语251") == 2025

    def test_parse_active_date_serial(self):
        assert parse_active_date(45994) == date(2025, 12, 3)
        assert parse_active_date("2025年12月4日") == date(2025, 12, 4)

    def test_load_roster(self, tmp_path: Path):
        xlsx = _make_roster(tmp_path / "roster.xlsx")
        entries = load_roster(xlsx)
        assert len(entries) == 1
        e = entries[0]
        assert e.name == "张三"
        assert e.class_name == "法语253"
        assert e.grade_year == 2025
        assert e.active_date == date(2026, 9, 1)


# ---------------------------------------------------------------------------
# 节假日/寒暑假
# ---------------------------------------------------------------------------

class TestHolidayCalendar:
    def test_statutory_and_adjusted_workday(self):
        cal = HolidayCalendar({
            "2026-2027-1": {
                "start": "2026-09-07",
                "winter_vacation": ["2027-01-18", "2027-03-01"],
            }
        })
        assert cal.is_allowed_event_date(date(2026, 10, 1))[0] is False
        assert cal.is_allowed_event_date(date(2026, 10, 10))[0] is True
        assert cal.is_allowed_event_date(date(2026, 11, 26))[0] is True

    def test_vacation_strict_ranges(self):
        cal = HolidayCalendar({})
        assert cal.is_vacation(date(2026, 1, 20))
        assert cal.is_vacation(date(2026, 7, 20))
        assert cal.is_vacation(date(2026, 9, 1))
        assert not cal.is_vacation(date(2026, 11, 20))

    def test_earliest_development(self):
        cal = HolidayCalendar({
            "2026-2027-1": {
                "start": "2026-09-07",
                "winter_vacation": ["2027-01-18", "2027-03-01"],
            }
        })
        # 2026-09-01 是暑假，3 个月区间内有 6 天暑假，最早可发展 = 2026-12-07
        assert cal.earliest_development_date(date(2026, 9, 1), 3) == date(2026, 12, 7)

    def test_next_allowed_workday(self):
        cal = HolidayCalendar({
            "2026-2027-1": {
                "start": "2026-09-07",
                "winter_vacation": ["2027-01-18", "2027-03-01"],
            }
        })
        # 普通工作日顺延一天
        assert cal.next_allowed_workday(date(2026, 9, 29)) == date(2026, 9, 30)
        # 跨国庆假期 10-01~10-07，最近工作日为 10-08
        assert cal.next_allowed_workday(date(2026, 9, 30)) == date(2026, 10, 8)
        # 调休上班周六 10-10 也算可用工作日
        assert cal.next_allowed_workday(date(2026, 10, 9)) == date(2026, 10, 10)
        # 跨周末与寒假（起止闭区间含 2027-03-01），顺延至 2027-03-02
        assert cal.next_allowed_workday(date(2027, 1, 15)) == date(2027, 3, 2)


# ---------------------------------------------------------------------------
# 章节定位
# ---------------------------------------------------------------------------

class TestSections:
    def test_template_31x11(self, project_root: Path):
        path = project_root / "examples" / "blank_template.docx"
        doc = Document(str(path))
        layout = locate_sections(doc)
        assert not layout.missing_sections
        assert layout.header_rows["eight_hours"] == 13
        assert layout.header_rows["talks"] == 23
        assert layout.header_rows["development"] == 26
        assert len(layout.talks) == 0  # 空白占位块不计入真实谈话
        assert "团支部推荐理由" in layout.development_rows
        assert "分团委书记签名" in layout.confirmation_text
        assert "支部书记签名" in layout.branch_resolution_text

    def test_synthetic_28x10(self, tmp_path: Path):
        doc = Document()
        t = doc.add_table(rows=28, cols=10)
        t.cell(0, 0).text = "入团申请人团前培养考察表"
        t.cell(8, 0).text = "入团积极分子确认及培养"
        t.cell(9, 0).text = "支部决议"
        t.cell(9, 1).text = "同意张三同志为入团积极分子。\n支部书记签名： 2025年11月30日"
        t.cell(12, 0).text = "分团委审核确认为入团积极分子"
        t.cell(12, 1).text = "分团委书记签名： 年 月 日"
        t.cell(13, 0).text = "8学时团前教育情况"
        for c, text in ((0, "时间"), (1, "地点"), (4, "内容"), (7, "学时"), (9, "证明人")):
            t.cell(14, c).text = text
        for r, d, place, content in (
            (15, "2023年12月10日", "人文楼113", "团课一"),
            (16, "2023年12月28日", "人文楼110", "团课二"),
            (17, "2024年3月15日", "人文楼521", "团课三"),
            (18, "2024年4月15日", "人文楼417", "团课四"),
        ):
            t.cell(r, 0).text = d
            t.cell(r, 1).text = place
            t.cell(r, 4).text = content
            t.cell(r, 7).text = "2"
        t.cell(20, 0).text = "谈心谈话情况"
        t.cell(21, 0).text = "第一次谈话内容。\n谈话人：\n2023年12月21日"
        t.cell(22, 0).text = "第二次谈话内容。\n谈话人：\n2024年3月19日"
        t.cell(23, 0).text = "发展对象确立意见"
        t.cell(24, 0).text = "团支部推荐理由"
        t.cell(24, 1).text = "同意推荐张三同志为团员发展对象。\n支部书记签名： 2025年11月6日"
        t.cell(25, 0).text = "分团委审核意见"
        t.cell(25, 1).text = "负责人签章： 年 月 日"
        t.cell(26, 0).text = "校团委意见"
        t.cell(26, 1).text = "负责人签章： 年 月 日"
        t.cell(27, 0).text = "注： 此表一式两份"
        # 模拟真实模板：章节标题/谈心块整行宽
        for row in (0, 8, 13, 20, 23, 27):
            t.cell(row, 0).merge(t.cell(row, 9))
        t.cell(21, 0).merge(t.cell(21, 9))
        t.cell(22, 0).merge(t.cell(22, 9))
        path = tmp_path / "28x10.docx"
        doc.save(path)
        layout = locate_sections(Document(str(path)))
        assert not layout.missing_sections
        assert len(layout.eight_hours) == 4
        assert [x.hours_text for x in layout.eight_hours] == ["2", "2", "2", "2"]
        assert len(layout.talks) == 2
        assert "团支部推荐理由" in layout.development_rows


# ---------------------------------------------------------------------------
# 签名/占位符/学时/谈话
# ---------------------------------------------------------------------------

class TestParsers:
    def test_signature_placeholder(self):
        sig = parse_signature_info(
            "谈话人签字：（必须要手写签字）\n  年     月     日", "谈话人签字"
        )
        assert sig.name == ""
        assert sig.date is None

    def test_signature_blank_name_with_date(self):
        sig = parse_signature_info("支部书记签名： 2023年11月30日", "支部书记签名")
        assert sig.name == ""
        assert sig.date == date(2023, 11, 30)

    def test_signature_typed_name(self):
        sig = parse_signature_info("支部书记签名：张三 2023年11月30日", "支部书记签名")
        assert sig.name == "张三"
        assert sig.date == date(2023, 11, 30)

    def test_blank_template_text(self):
        assert is_blank_template_text("分团委书记签名：（手写签字） 年 月 日")
        assert is_blank_template_text("分团委书记签名： 年 月 日")
        assert is_blank_template_text("负责人签章： 年 月 日")
        assert not is_blank_template_text("同意推荐张三同志为团员发展对象。")

    def test_parse_hours(self):
        assert parse_hours("2") == 2
        assert parse_hours("2学时") == 2
        assert parse_hours("2.0") == 2.0
        assert parse_hours("") is None

    def test_talk_placeholder(self):
        talk = parse_talk_entry("谈话人：\n 年 月 日", 1)
        assert talk.talker_name == ""
        assert talk.date is None

    def test_talk_with_date(self):
        talk = parse_talk_entry("谈话内容。\n谈话人：\n2023年12月21日", 2)
        assert talk.talker_name == ""
        assert talk.date == date(2023, 12, 21)
        assert "谈话内容" in talk.content

    def test_talk_signature_and_date_labels(self):
        talk = parse_talk_entry("谈话内容。\n签字：张三\n日期：2023年12月21日", 3)
        assert talk.talker_name == "张三"
        assert talk.date == date(2023, 12, 21)
        assert "谈话内容" in talk.content

    def test_talk_date_label_placeholder(self):
        talk = parse_talk_entry("签字：\n日期：年 月 日", 4)
        assert talk.is_placeholder
        assert talk.date is None
        assert talk.talker_name == ""


# ---------------------------------------------------------------------------
# 端到端（跳过 Word 页面检查）
# ---------------------------------------------------------------------------

class TestReviewerIntegration:
    def test_filled_form_passes(self, tmp_path: Path):
        roster = _make_roster(tmp_path / "roster.xlsx")
        docx = _make_filled_docx(tmp_path / "filled.docx")
        config = ReviewConfig(
            round_name="测试",
            rules_profile="2023",
            roster=roster,
            input_dir=tmp_path,
            calendar_dir=None,
            template=None,
            reference=None,
            output_dir=tmp_path / "out",
            renderer="word",
            local_rules=LocalRules(),
            calendar_overrides={
                "2026-2027-1": {
                    "start": "2026-09-07",
                    "winter_vacation": ["2027-01-18", "2027-03-01"],
                }
            },
        )
        reviewer = Reviewer(config)
        entry = reviewer.entries[0]
        result = reviewer.review_person(entry, docx, skip_layout=True)
        assert result.hard_count == 0, [i.message for i in result.hard_issues]
        assert result.status == "通过"
        assert all(
            i.rule_id and i.rule_id != "FR-UNCLASSIFIED" for i in result.issues
        ), [(i.section, i.message) for i in result.issues if not i.rule_id or i.rule_id == "FR-UNCLASSIFIED"]


class TestRedPenRules:
    def _docx(self, tmp_path: Path) -> Path:
        return _make_filled_docx(tmp_path / "filled.docx")

    def test_eight_hour_before_branch_is_hard(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(15, 0).text = "2026年9月10日"
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert any("支部决议之后" in i.message for i in result.hard_issues)

    def test_eight_hour_online_is_hard(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(15, 2).text = "腾讯会议"
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert any("不能是线上" in i.message for i in result.hard_issues)

    def test_eight_hour_building_room_is_not_reminder(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(15, 2).text = "人文520"
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert not any(
            "8学时第1条" in i.message and "地点请写明" in i.message
            for i in result.reminders
        )

    def test_eight_hour_dorm_is_reminder(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(15, 2).text = "宿舍520"
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert any(
            "8学时第1条" in i.message and "地点请写明" in i.message
            for i in result.reminders
        )

    def test_development_wording_requires_tongzhi(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(27, 1).text = (
            "经法语253班团支部讨论决定，同意推荐张三为团员发展对象。\n"
            "支部书记签名： 2026年12月30日"
        )
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert any("推荐理由应写成" in i.message for i in result.hard_issues)

    def test_development_empty_reason_still_checks_blank_columns(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(27, 1).text = ""
        doc.tables[0].cell(28, 1).text = "同意推荐张三同志为团员发展对象。"
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert any(
            i.section == "分团委审核意见" and "留空" in i.message
            for i in result.hard_issues
        )

    def test_applicant_reference_must_use_tongzhi(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(7, 2).text += " 该同学表现良好。"
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        issues = [i for i in result.hard_issues if i.rule_id == "FR-WORD-001"]
        assert issues
        assert "被推荐人" in issues[0].message

    def test_generic_classmate_tongxue_is_allowed(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(7, 2).text += " 该同志与同学相处和睦，经常帮助同学。"
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert not any(i.rule_id == "FR-WORD-001" for i in result.issues)

    def test_ambiguous_tongxue_does_not_trigger_manual_or_hard(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(7, 2).text += " 团结友爱同学，结对帮带一名同学，倾听同学诉求。"
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert not any(i.rule_id == "FR-WORD-001" for i in result.issues)

    def test_first_page_talk_record_date_outside_one_month(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(7, 2).text = (
            "受团支部委派，2026年12月21日，我与入团申请人张三同志进行了谈话。"
            "谈到对团的认识，该同志认为共青团是党的助手和后备军；"
            "在谈到入团动机时，她表示希望向团组织靠拢。"
            "通过谈话，我认为该同志符合申请入团的基本条件。"
            + chr(10)
            + "谈话人签字："
            + chr(10)
            + " 2026年12月21日"
        )
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert any(
            "第一页谈话内容中的谈话时间" in i.message
            for i in result.hard_issues
        )

    def test_development_standard_sentence_required(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(27, 1).text = (
            "张三同志思想上积极要求进步，学习认真。"
            "同意推荐张三同志为团员发展对象。"
            + chr(10)
            + "支部书记签名： 2026年12月30日"
        )
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert any(
            "标准结句" in i.message for i in result.hard_issues
        )

    def test_talk_first_person_is_allowed(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(24, 0).text = (
            "受团支部委派，2026年11月2日，我作为培养联系人与张三同志进行了谈心谈话。"
            "该同志思想积极，表现良好。"
            + chr(10)
            + "谈话人："
            + chr(10)
            + "2026年11月2日"
        )
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert not any(
            i.rule_id == "FR-TALK-007" for i in result.issues
        )

    def test_contact_landline_phone_is_allowed(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(10, 2).text = "姓名：赵六 联系方式：010-65778888 职务：辅导员"
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert not any(
            i.rule_id == "FR-CONTACT-001" and "联系方式" in i.message
            for i in result.issues
        )

    def test_talk_third_person_without_fixed_opening_has_no_reminder(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(24, 0).text = (
            "本次谈话了解了该同志的思想动态。"
            + chr(10)
            + "谈话人："
            + chr(10)
            + "2026年11月2日"
        )
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert not any(
            "第三视角" in i.message for i in result.reminders
        )
        assert not any(
            i.rule_id in ("FR-TALK-005", "FR-CONTACT-001", "FR-BASIC-007")
            and "非" not in i.message
            for i in result.reminders
        )

    def test_talk_after_three_months_before_development_is_allowed(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        # 2027年3月2日、3月3日已超过3个月考察期下限，但早于发展对象确立日期 2027年3月10日
        doc.tables[0].cell(24, 0).text = "通过谈话，该同志思想积极、表现良好。\n谈话人：\n2027年3月2日"
        doc.tables[0].cell(25, 0).text = "通过谈话，该同志学习认真、乐于助人。\n谈话人：\n2027年3月3日"
        doc.tables[0].cell(27, 1).text = (
            "张三同志表现优异。经1班团支部讨论决定，同意推荐张三同志为团员发展对象。"
            "\n支部书记签名： 2027年3月10日"
        )
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert not any("超出 3 个月" in i.message for i in result.issues)
        assert not any(i.severity == "hard" and i.section == "谈心谈话" for i in result.issues)

    def test_contact_ascii_colon_is_allowed(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(10, 2).text = "姓名: 赵六 联系方式: 13900000000 职务: 辅导员"
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert not any(
            i.rule_id == "FR-CONTACT-001" for i in result.hard_issues
        )

    def test_talk_short_interval_is_not_checked_by_default(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(24, 0).text = "通过谈话，该同志思想积极、表现良好。\n谈话人：\n2026年11月2日"
        doc.tables[0].cell(25, 0).text = "通过谈话，该同志学习认真、乐于助人。\n谈话人：\n2026年11月20日"
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        # 默认 talk_interval_days=0：只要求 3 个月窗口内，不检查“间隔≥1个月”
        assert not any("间隔不足" in i.message for i in result.hard_issues)
        assert not any("间隔不足" in i.message for i in result.reminders)

    def test_grade_missing_college_is_hard(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(3, 5).text = "2025级"
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert any(
            i.rule_id == "FR-BASIC-006" and "缺少学院名称" in i.message
            for i in result.hard_issues
        )

    def test_branch_system_prefix_and_typo_are_hard(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(4, 1).text = "北京共青团系统法语253班团支部"
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert any(
            i.rule_id == "FR-BASIC-007" and "系统前缀" in i.message
            for i in result.hard_issues
        )

        doc.tables[0].cell(4, 1).text = "法院253班团支部"
        doc.save(str(docx))
        result2 = _review_filled(tmp_path, docx)
        assert any(
            i.rule_id == "FR-BASIC-007" and "不一致" in i.message
            for i in result2.hard_issues
        )

        doc.tables[0].cell(4, 1).text = "葡萄牙语251班团支部"
        doc.tables[0].cell(27, 1).text = (
            "经葡语251班团支部讨论决定，同意推荐张三同志为团员发展对象。\n"
            "支部书记签名： 2026年12月30日"
        )
        doc.save(str(docx))
        result3 = _review_filled(tmp_path, docx)
        assert not any(i.rule_id == "FR-BASIC-007" for i in result3.issues)

    def test_eight_hour_vague_place_is_hard(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(15, 2).text = "线下教室"
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert any(
            i.rule_id == "FR-EIGHT-004" and "过于笼统" in i.message
            for i in result.hard_issues
        )

    def test_undergrad_bachelor_education_is_hard_and_grad_allowed(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(7, 2).text = (
            "受团支部委派，2026年9月21日，我与入团申请人张三同志进行了谈话。"
            "张三，女，汉族，文化程度大学本科，2025年9月入学。"
            "谈到对团的认识，该同志认为共青团是党的助手和后备军；入团动机端正。\n"
            "谈话人签字：\n 2026年9月21日"
        )
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert any(
            i.rule_id == "FR-APPLY-004" and "文化程度" in i.message
            for i in result.hard_issues
        )

        doc.tables[0].cell(3, 5).text = "示例学院2024级"
        doc.tables[0].cell(4, 1).text = "俄语学硕24级团支部"
        doc.tables[0].cell(27, 1).text = (
            "经俄语学硕24级团支部讨论决定，同意推荐张三同志为团员发展对象。\n"
            "支部书记签名： 2026年12月30日"
        )
        doc.tables[0].cell(7, 2).text = (
            "受团支部委派，2026年9月21日，我与入团申请人张三同志进行了谈话。"
            "张三，女，汉族，本科文化，2024年9月入学。"
            "谈到对团的认识，该同志认为共青团是党的助手和后备军；入团动机端正。\n"
            "谈话人签字：\n 2026年9月21日"
        )
        doc.save(str(docx))
        result_grad = _review_filled(tmp_path, docx)
        assert not any("文化程度" in i.message for i in result_grad.issues)

    def test_enrollment_year_mismatch_is_reminder(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(7, 2).text = (
            "受团支部委派，2026年9月21日，我与入团申请人张三同志进行了谈话。"
            "张三，女，汉族，文化程度高中，2013年9月入学。"
            "谈到对团的认识，该同志认为共青团是党的助手和后备军；入团动机端正。\n"
            "谈话人签字：\n 2026年9月21日"
        )
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert any("入学年份" in i.message for i in result.reminders)

    def test_punctuation_anomaly_is_hard(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(24, 0).text = (
            "本次谈心谈话顺利。该同志，主动关注团的相关知识。\n"
            "谈话人：\n2026年11月2日"
        )
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert any(i.rule_id == "FR-WORD-002" for i in result.hard_issues)

    def test_eight_hour_on_reserved_confirm_workday_is_hard(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        # _make_filled_docx 支部决议为 2026-09-29，预留分团委确认工作日为 2026-09-30
        doc.tables[0].cell(15, 0).text = "2026年9月30日"
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert result.dates["分团委最早确认日期"] == "2026年9月30日"
        assert any(
            i.rule_id == "FR-EIGHT-003" and "应在分团委审核确认之后" in i.message
            for i in result.hard_issues
        )

    def test_talk_on_reserved_confirm_workday_is_hard(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        doc.tables[0].cell(24, 0).text = (
            "通过谈话，该同志思想积极、表现良好。\n谈话人：\n2026年9月30日"
        )
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert any(
            i.rule_id == "FR-TALK-002" and "应在分团委审核确认之后" in i.message
            for i in result.hard_issues
        )

    def test_development_three_months_counted_from_confirm_workday(self, tmp_path: Path):
        docx = self._docx(tmp_path)
        doc = Document(str(docx))
        # 支部决议 2026-09-30，跨国庆假期后最近工作日为 2026-10-08；
        # 8 学时改至 10-12（避开 10-08 冲突），发展对象若仍填 2026-12-30 则未满 3 个月
        doc.tables[0].cell(9, 1).text = "同意张三同志为入团积极分子。\n支部书记签名： 2026年9月30日"
        doc.tables[0].cell(15, 0).text = "2026年10月12日"
        doc.save(str(docx))
        result = _review_filled(tmp_path, docx)
        assert result.dates["分团委最早确认日期"] == "2026年10月8日"
        assert any(
            "培养考察期未满 3 个月" in i.message and "2026-10-08" in i.current
            for i in result.hard_issues
        )

        # 改到 2027-01-08（满 3 个月）后不应再报未满 3 个月
        doc.tables[0].cell(27, 1).text = (
            "张三同志表现优异。经法语253班团支部讨论决定，同意推荐张三同志为团员发展对象。"
            "\n支部书记签名： 2027年1月8日"
        )
        doc.save(str(docx))
        result_ok = _review_filled(tmp_path, docx)
        assert not any("培养考察期未满 3 个月" in i.message for i in result_ok.hard_issues)
