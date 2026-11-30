from document_validator.full_review.layout import LayoutResult, layout_summary


def test_page_count_mismatch_is_one_sentence():
    layout = LayoutResult(
        ok=False,
        renderer="word",
        page_count=6,
        issues=["页数应为 4 页，实际 6 页", "第 1 页缺少“谈话人签字”"],
    )
    summary = layout_summary(layout)
    assert summary == "不符合四页格式：页数应为 4 页，实际 6 页，且章节分布不对。"
    assert summary.count("。") == 1


def test_structure_only_is_one_sentence():
    layout = LayoutResult(
        ok=False,
        renderer="word",
        page_count=4,
        issues=["第 1 页缺少“谈话人签字”"],
    )
    summary = layout_summary(layout)
    assert summary == "不符合四页格式：页数为 4 页，但章节分布/页首不符合要求。"


def test_ok_layout_has_no_summary():
    layout = LayoutResult(ok=True, renderer="word", page_count=4)
    assert layout_summary(layout) == ""


def test_libreoffice_remains_manual():
    layout = LayoutResult(
        ok=True,
        renderer="libreoffice",
        page_count=6,
        issues=["页数应为 4 页，实际 6 页"],
        manual_review=True,
    )
    summary = layout_summary(layout)
    assert "LibreOffice" in summary
    assert "人工复核" in summary
