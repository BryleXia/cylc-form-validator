"""Word COM / LibreOffice 渲染 + 四页结构检查。"""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

try:
    import fitz  # PyMuPDF
except Exception:  # noqa: BLE001
    fitz = None


EXPECTED_PAGE_MARKERS = {
    1: (("入团申请人团前培养考察表", "申请人谈话", "谈话人签字"), ("入团积极分子确认及培养",)),
    2: (("入团积极分子确认及培养", "8学时团前教育情况"), ("谈心谈话情况", "发展对象确立意见")),
    3: (("谈心谈话情况",), ("入团积极分子确认及培养", "8学时团前教育情况", "发展对象确立意见")),
    4: (("发展对象确立意见",), ("谈心谈话情况",)),
}

FIRST_BLOCK_EXPECTED = {
    1: "入团申请人团前培养考察表",
    2: "入团积极分子确认及培养",
    3: "谈心谈话情况",
    4: "发展对象确立意见",
}


@dataclass
class LayoutResult:
    ok: bool
    renderer: str
    page_count: int
    page_markers: dict[int, list[str]] = field(default_factory=dict)
    page_first_blocks: dict[int, str] = field(default_factory=dict)
    issues: list[str] = field(default_factory=list)
    manual_review: bool = False
    error: str = ""


def _norm(text: str) -> str:
    return re.sub(r"\s+", "", text or "")


def _find_soffice() -> str | None:
    for candidate in (
        r"E:\dev-tools\LibreOffice\program\soffice.com",
        r"E:\dev-tools\LibreOffice\program\soffice.exe",
    ):
        if Path(candidate).exists():
            return candidate
    return shutil.which("soffice") or shutil.which("soffice.com")


def render_with_word(docx_path: Path, pdf_path: Path) -> None:
    """用 Word COM 导出 PDF；失败时抛异常。"""
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore

    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(docx_path), ReadOnly=True, AddToRecentFiles=False)
        doc.ExportAsFixedFormat(str(pdf_path), 17)
    finally:
        try:
            if doc is not None:
                doc.Close(False)
        except Exception:  # noqa: BLE001
            pass
        try:
            if word is not None:
                word.Quit()
        except Exception:  # noqa: BLE001
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:  # noqa: BLE001
            pass


def render_with_libreoffice(docx_path: Path, pdf_path: Path) -> None:
    soffice = _find_soffice()
    if not soffice:
        raise RuntimeError("未找到 LibreOffice soffice")
    with tempfile.TemporaryDirectory(prefix="dv_lo_") as tmp:
        profile = Path(tmp) / "profile"
        outdir = Path(tmp) / "out"
        outdir.mkdir()
        args = [
            soffice,
            "--headless",
            f"-env:UserInstallation={profile.as_uri()}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(outdir),
            str(docx_path),
        ]
        proc = subprocess.run(
            args,
            capture_output=True,
            text=True,
            timeout=180,
            encoding="utf-8",
            errors="replace",
        )
        pdfs = list(outdir.glob("*.pdf"))
        if proc.returncode != 0 or not pdfs:
            raise RuntimeError(
                f"LibreOffice 转换失败（exit={proc.returncode}）：{proc.stderr[-500:]}"
            )
        shutil.copyfile(pdfs[0], pdf_path)


def render_docx_to_pdf(
    docx_path: str | Path,
    pdf_path: str | Path,
    renderer: str = "auto",
) -> tuple[Path | None, str, str]:
    """返回 (pdf_path, 实际渲染器, 错误)。

    Word 优先；Word 失败且 renderer=auto 时用 LibreOffice。
    """
    docx_path = Path(docx_path)
    pdf_path = Path(pdf_path)
    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    errors: list[str] = []

    if renderer in ("auto", "word"):
        try:
            render_with_word(docx_path, pdf_path)
            return pdf_path, "word", ""
        except Exception as exc:  # noqa: BLE001
            errors.append(f"Word: {exc}")
            if renderer == "word":
                return None, "word", "; ".join(errors)

    if renderer in ("auto", "libreoffice"):
        try:
            render_with_libreoffice(docx_path, pdf_path)
            return pdf_path, "libreoffice", ""
        except Exception as exc:  # noqa: BLE001
            errors.append(f"LibreOffice: {exc}")

    return None, renderer, "; ".join(errors)


def _first_block(page: Any) -> str:
    try:
        blocks = page.get_text("blocks")
    except Exception:  # noqa: BLE001
        return ""
    blocks = sorted(blocks, key=lambda b: (round(float(b[1]), 1), float(b[0])))
    for block in blocks:
        text = str(block[4]).strip()
        if text:
            return text
    return ""


def layout_summary(layout: LayoutResult, expected_pages: int = 4) -> str:
    """把四页结构问题压成一句话；没有问题返回空串。

    详细的分页/章节问题仍保留在 ``LayoutResult.issues``，供证据卡调试；
    面向用户的 Issue 只报一句总括，避免同一份文档刷出十几条。
    """
    if layout.manual_review:
        renderer_name = (
            "LibreOffice" if layout.renderer == "libreoffice" else layout.renderer
        )
        if layout.page_count and layout.page_count != expected_pages:
            return (
                f"当前用 {renderer_name} 渲染为 {layout.page_count} 页"
                f"（要求 {expected_pages} 页），四页结构需人工复核。"
            )
        return (
            f"当前用 {renderer_name} 渲染，分页可能与 Word 不一致，"
            "四页结构需人工复核。"
        )
    if layout.page_count != expected_pages:
        extra = ""
        if any(not issue.startswith("页数应为") for issue in layout.issues):
            extra = "，且章节分布不对"
        return (
            f"不符合四页格式：页数应为 {expected_pages} 页，"
            f"实际 {layout.page_count} 页{extra}。"
        )
    if layout.issues:
        return "不符合四页格式：页数为 4 页，但章节分布/页首不符合要求。"
    return ""


def inspect_layout(
    pdf_path: str | Path,
    expected_pages: int = 4,
    renderer: str = "word",
) -> LayoutResult:
    if fitz is None:
        return LayoutResult(
            ok=False,
            renderer=renderer,
            page_count=0,
            issues=["未安装 PyMuPDF，无法检查页面结构"],
            manual_review=True,
            error="PyMuPDF missing",
        )
    pdf_path = Path(pdf_path)
    try:
        doc = fitz.open(pdf_path)
    except Exception as exc:  # noqa: BLE001
        return LayoutResult(
            ok=False,
            renderer=renderer,
            page_count=0,
            issues=[f"无法打开渲染后的 PDF：{exc}"],
            manual_review=renderer != "word",
            error=str(exc),
        )

    page_count = doc.page_count
    page_markers: dict[int, list[str]] = {}
    page_first_blocks: dict[int, str] = {}
    issues: list[str] = []

    for idx in range(page_count):
        page = doc[idx]
        text = page.get_text()
        norm = _norm(text)
        present = []
        for key in ("入团申请人团前培养考察表", "申请人谈话", "谈话人签字",
                    "入团积极分子确认及培养", "8学时团前教育情况",
                    "谈心谈话情况", "发展对象确立意见"):
            if _norm(key) in norm:
                present.append(key)
        page_markers[idx + 1] = present
        page_first_blocks[idx + 1] = _first_block(page)

    if page_count != expected_pages:
        issues.append(f"页数应为 {expected_pages} 页，实际 {page_count} 页")

    for page_no, (required, forbidden) in EXPECTED_PAGE_MARKERS.items():
        markers = page_markers.get(page_no, [])
        norm_markers = {_norm(m) for m in markers}
        for req in required:
            if _norm(req) not in norm_markers:
                issues.append(f"第 {page_no} 页缺少“{req}”")
        for forb in forbidden:
            if _norm(forb) in norm_markers:
                issues.append(f"第 {page_no} 页不应出现“{forb}”")

    # 页首块检查：上一章节内容不能先于本章节标题出现
    for page_no, expected in FIRST_BLOCK_EXPECTED.items():
        if page_no > page_count:
            continue
        first = _norm(page_first_blocks.get(page_no, ""))
        if not first:
            issues.append(f"第 {page_no} 页没有文本内容（空白页？）")
        elif _norm(expected) not in first:
            issues.append(
                f"第 {page_no} 页页首不是“{expected}”，可能章节串页（页首：{page_first_blocks.get(page_no, '')[:40]}）"
            )

    doc.close()
    manual = renderer != "word"
    return LayoutResult(
        ok=(not issues) if not manual else True,
        renderer=renderer,
        page_count=page_count,
        page_markers=page_markers,
        page_first_blocks=page_first_blocks,
        issues=issues,
        manual_review=manual,
    )
