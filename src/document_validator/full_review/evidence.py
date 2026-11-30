"""证据卡：把每条 Issue 对到 PDF 页码/裁图 + 单元格原文 + 规则来源。"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Any, Iterable

from docx import Document

try:
    import fitz  # PyMuPDF
except Exception:  # noqa: BLE001
    fitz = None

from document_validator.full_review.checks import Issue, Reviewer
from document_validator.full_review.config import ReviewConfig
from document_validator.full_review.inspect import inspect_template
from document_validator.full_review.layout import (
    inspect_layout,
    layout_summary,
    render_docx_to_pdf,
)
from document_validator.full_review.roster import RosterEntry
from document_validator.full_review.rules_catalog import get_rule, resolve_rule_id
from document_validator.full_review.tablegrid import TableGrid


def _safe_id(name: str) -> str:
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip() or "doc"


@dataclass
class EvidenceCard:
    docx_path: Path
    out_dir: Path
    pdf_path: Path | None = None
    pages: list[Path] = field(default_factory=list)
    rows: list[dict[str, Any]] = field(default_factory=list)
    layout: dict[str, Any] = field(default_factory=dict)
    fields: dict[str, Any] = field(default_factory=dict)
    index: Path | None = None


def _render_pages(pdf_path: Path, pages_dir: Path, dpi: int = 150) -> list[Path]:
    if fitz is None:
        return []
    pages_dir.mkdir(parents=True, exist_ok=True)
    doc = fitz.open(pdf_path)
    out: list[Path] = []
    try:
        for idx, page in enumerate(doc):
            path = pages_dir / f"page-{idx + 1:02d}.png"
            page.get_pixmap(dpi=dpi).save(path)
            out.append(path)
    finally:
        doc.close()
    return out


def _norm(text: str | None) -> str:
    return re.sub(r"\s+", "", str(text or ""))


def _date_variants(text: str) -> list[str]:
    match = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", text.strip())
    if not match:
        return []
    year, month, day = match.groups()
    return [
        f"{year}.{int(month)}.{int(day)}",
        f"{year}.{month}.{day}",
        f"{year}年{int(month)}月{int(day)}日",
    ]


def _tokens(issue: Issue) -> list[str]:
    tokens: list[str] = []
    current = str(issue.current or "").strip()
    if current:
        tokens.append(current[:40])
        tokens.extend(_date_variants(current))
    for text in (issue.section, issue.message):
        text = str(text or "").strip()
        if text and text not in tokens:
            tokens.append(text[:40])
    # 8学时/谈心等动态行号，去掉括号部分再试
    for text in list(tokens):
        simplified = re.sub(r"（第\d+行）", "", text)
        if simplified and simplified not in tokens:
            tokens.append(simplified)
    return tokens


def _locate(pdf, issue: Issue) -> tuple[int | None, str]:
    if pdf is None:
        return None, ""
    # 版式问题字符串里有“第 N 页”，优先直接使用
    page_match = re.search(r"第\s*(\d+)\s*页", issue.message or "")
    if page_match:
        page_no = int(page_match.group(1)) - 1
        if 0 <= page_no < pdf.page_count:
            return page_no, ""
    tokens = _tokens(issue)
    section_norm = _norm(issue.section)
    section_pages: list[int] = []
    page_texts: dict[int, str] = {}
    for page_idx in range(pdf.page_count):
        text_norm = _norm(pdf[page_idx].get_text())
        page_texts[page_idx] = text_norm
        if section_norm and section_norm in text_norm:
            section_pages.append(page_idx)
    # 优先在含章节标题的页里找 current，避免“骆韵伊”在第 1 页先命中
    for page_idx in section_pages:
        for token in tokens:
            token_norm = _norm(token)
            if token_norm and token_norm != section_norm and token_norm in page_texts[page_idx]:
                return page_idx, token
    if section_pages:
        return section_pages[0], ""
    for page_idx, text_norm in page_texts.items():
        for token in tokens:
            if _norm(token) and _norm(token) in text_norm:
                return page_idx, token
    return None, tokens[0] if tokens else ""


def _crop(pdf, page_idx: int, token: str, out_path: Path) -> bool:
    if pdf is None or page_idx is None or page_idx >= pdf.page_count:
        return False
    page = pdf[page_idx]
    rects = page.search_for(token) if token else []
    if rects:
        rect = rects[0]
        rect = fitz.Rect(rect.x0 - 20, rect.y0 - 16, rect.x1 + 20, rect.y1 + 16)
        rect = rect & page.rect
    else:
        rect = page.rect
    pix = page.get_pixmap(dpi=180, clip=rect)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    pix.save(out_path)
    return bool(rects)


def _issue_row(pdf, issue: Issue, cards_dir: Path, idx: int) -> dict[str, Any]:
    page_idx, token = _locate(pdf, issue)
    crop = cards_dir / f"issue-{idx:03d}.png"
    cropped = _crop(pdf, page_idx, token, crop) if page_idx is not None else False
    rule = get_rule(issue.rule_id)
    return {
        "rule_id": issue.rule_id or resolve_rule_id(issue.section, issue.message),
        "rule_title": rule.title if rule else "",
        "authority": rule.authority if rule else "",
        "severity": issue.severity,
        "section": issue.section,
        "message": issue.message,
        "current": issue.current,
        "source": issue.source,
        "page": page_idx + 1 if page_idx is not None else None,
        "token": token,
        "crop": str(crop.relative_to(cards_dir.parent)) if cropped else "",
        "how_to_check": rule.how_to_check if rule else "",
        "source_ref": rule.source_ref if rule else "",
    }


def build_evidence(
    config: ReviewConfig,
    docx_path: str | Path,
    out_dir: str | Path,
    *,
    render_pdf: bool = True,
    context: dict[str, Any] | None = None,
) -> EvidenceCard:
    docx_path = Path(docx_path)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    card = EvidenceCard(docx_path=docx_path, out_dir=out_dir)

    try:
        card.fields = inspect_template(docx_path)
    except Exception as exc:  # noqa: BLE001
        card.fields = {"error": str(exc)}
    name = str(
        ((card.fields.get("fields") or {}).get("name") or {}).get("text")
        or docx_path.stem
    ).strip()
    active_date = None
    if context and context.get("active_date"):
        try:
            active_date = date.fromisoformat(str(context["active_date"]))
        except ValueError:
            active_date = None

    reviewer = Reviewer(config)
    entry = RosterEntry(0, "", name, "", active_date)
    result = reviewer.review_person(
        entry,
        docx_path,
        skip_roster=active_date is None,
        skip_layout=True,
    )

    pdf = None
    if render_pdf:
        card.pdf_path = out_dir / "doc.pdf"
        rendered, renderer, error = render_docx_to_pdf(
            docx_path, card.pdf_path, renderer=config.renderer
        )
        if rendered is not None:
            card.pages = _render_pages(card.pdf_path, out_dir / "pages")
            if fitz is not None:
                pdf = fitz.open(card.pdf_path)
            layout = inspect_layout(
                card.pdf_path, expected_pages=4, renderer=renderer
            )
            summary = layout_summary(layout, expected_pages=4)
            card.layout = {
                "ok": layout.ok,
                "renderer": layout.renderer,
                "page_count": layout.page_count,
                "manual_review": layout.manual_review,
                "issues": [summary] if summary else [],
                "issues_detail": list(layout.issues),
                "page_markers": layout.page_markers,
            }
            if summary:
                issue = Issue(
                    "hard" if renderer == "word" else "manual",
                    "页面结构",
                    summary,
                    source="Word 渲染/PDF批注" if renderer == "word" else "LibreOffice 渲染",
                )
                issue.rule_id = resolve_rule_id(issue.section, issue.message)
                result.add(issue)
        else:
            card.layout = {"ok": False, "error": error}
            issue = Issue("manual", "页面结构", f"无法渲染 PDF：{error}", source="工具规则")
            issue.rule_id = resolve_rule_id(issue.section, issue.message)
            result.add(issue)

    cards_dir = out_dir / "cards"
    cards_dir.mkdir(exist_ok=True)
    for idx, issue in enumerate(result.issues, 1):
        card.rows.append(_issue_row(pdf, issue, cards_dir, idx))
    if pdf is not None:
        pdf.close()

    try:
        doc = Document(str(docx_path))
        if doc.tables:
            grid = TableGrid.from_table(doc.tables[0])
            (out_dir / "raw_cells.json").write_text(
                json.dumps(grid.dump(), ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
    except Exception as exc:  # noqa: BLE001
        (out_dir / "raw_cells.json").write_text(
            json.dumps({"error": str(exc)}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    card.index = out_dir / "index.md"
    card.index.write_text(_format_index(card), encoding="utf-8")
    (out_dir / "issues.json").write_text(
        json.dumps(card.rows, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return card


def _format_index(card: EvidenceCard) -> str:
    lines = [
        f"# 证据卡：{card.docx_path.name}",
        "",
        f"- 原文件：`{card.docx_path}`",
        f"- 渲染：{card.layout.get('renderer', '未渲染')}；页数：{card.layout.get('page_count', '—')}",
        f"- 页面图片：{len(card.pages)} 张（`pages/`）",
        "",
        "## 问题",
        "",
        "| # | rule_id | 严重度 | 章节 | 问题 | 当前值 | 页 | 裁图 |",
        "|---|---|---|---|---|---|---:|---|",
    ]
    for idx, row in enumerate(card.rows, 1):
        crop = f"[图]({row['crop']})" if row["crop"] else "—"
        current = row["current"].replace("|", "\\|")[:50]
        message = row["message"].replace("|", "\\|")[:80]
        lines.append(
            f"| {idx} | {row['rule_id']} | {row['severity']} | {row['section']} | "
            f"{message} | {current} | {row['page'] or '—'} | {crop} |"
        )
    lines += ["", "## 字段提取（inspect-template）", ""]
    fields = card.fields.get("fields", {}) if isinstance(card.fields, dict) else {}
    if fields:
        lines += ["| 字段 | 状态 | 值 | anchor | cell |", "|---|---|---|---|---|"]
        for key, item in fields.items():
            lines.append(
                f"| {key} | {item.get('status','')} | {str(item.get('text',''))[:40]} | "
                f"{item.get('anchor','')} | {item.get('cell','')} |"
            )
    if card.layout:
        lines += ["", "## 页面结构", "", "```json", json.dumps(card.layout, ensure_ascii=False, indent=2), "```"]
    return "\n".join(lines) + "\n"


def build_evidence_dir(
    config: ReviewConfig,
    paths: Iterable[str | Path],
    out_root: str | Path,
    *,
    render_pdf: bool = True,
    context_manifest: str | Path | None = None,
) -> list[EvidenceCard]:
    out_root = Path(out_root)
    context_map: dict[str, dict[str, Any]] = {}
    if context_manifest:
        payload = json.loads(Path(context_manifest).read_text(encoding="utf-8-sig"))
        for doc in payload.get("docs", []):
            if doc.get("path"):
                context_map[str(Path(doc["path"]).resolve())] = doc
    expanded: list[Path] = []
    for raw in paths:
        path = Path(raw)
        if path.is_dir():
            expanded.extend(
                p for p in sorted(path.rglob("*.docx")) if not p.name.startswith("~$")
            )
        elif path.exists() and path.suffix.lower() == ".docx":
            expanded.append(path)
    cards: list[EvidenceCard] = []
    for path in expanded:
        card = build_evidence(
            config,
            path,
            out_root / _safe_id(path.stem),
            render_pdf=render_pdf,
            context=context_map.get(str(path.resolve())),
        )
        cards.append(card)
    summary = out_root / "summary.md"
    lines = ["# 证据卡汇总", "", "| 文件 | 页数 | 必须修改 | 提醒 | 人工 | 证据 |", "|---|---:|---:|---:|---:|---|"]
    for card in cards:
        hard = sum(1 for r in card.rows if r["severity"] == "hard")
        rem = sum(1 for r in card.rows if r["severity"] == "reminder")
        man = sum(1 for r in card.rows if r["severity"] == "manual")
        lines.append(
            f"| {card.docx_path.name} | {card.layout.get('page_count','—')} | {hard} | {rem} | {man} | "
            f"[{card.out_dir.name}]({card.out_dir.name}/index.md) |"
        )
    summary.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return cards
