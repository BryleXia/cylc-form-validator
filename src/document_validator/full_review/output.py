"""总表 Excel + 每人修改意见 + 汇总 Markdown + JSON。"""

from __future__ import annotations

import json
import re
from dataclasses import asdict
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from document_validator.full_review.checks import BatchResult, PersonResult


SEVERITY_LABEL = {
    "hard": "必须修改",
    "reminder": "提醒",
    "manual": "人工复核",
}

STATUS_FILL = {
    "通过": "C6EFCE",
    "需修改": "FFC7CE",
    "需人工复核": "FFEB9C",
    "缺失": "FFC7CE",
}


def _safe_name(name: str) -> str:
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip() or "未命名"


def _timestamp_dir(root: str | Path) -> Path:
    base = Path(root)
    base.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    target = base / stamp
    suffix = 1
    while target.exists():
        target = base / f"{stamp}_{suffix}"
        suffix += 1
    target.mkdir(parents=True)
    return target


def write_outputs(batch: BatchResult, output_root: str | Path) -> Path:
    run_dir = _timestamp_dir(output_root)
    write_master_excel(batch, run_dir / "审查总表.xlsx")
    write_person_reports(batch, run_dir / "修改意见")
    write_summary_md(batch, run_dir / "审查汇总.md")
    write_json(batch, run_dir / "review_result.json")
    return run_dir


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------

def _style_header(ws: Any, row: int = 1) -> None:
    fill = PatternFill("solid", fgColor="1F4E78")
    font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="D9E2F3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for cell in ws[row]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border


def _set_widths(ws: Any, widths: dict[str, int]) -> None:
    for col, width in widths.items():
        ws.column_dimensions[col].width = width


def write_master_excel(batch: BatchResult, path: str | Path) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    # Sheet1 总表
    ws = wb.active
    ws.title = "总表"
    headers = [
        "序号", "班级", "姓名", "docx 文件", "结论", "必须修改", "提醒", "人工复核",
        "申请日期", "谈话时间", "支部决议日期", "确认日期（名单）",
        "发展对象日期", "8 学时合计", "谈心次数", "谈话间隔（天）",
        "页数", "页面结构", "备注",
    ]
    ws.append(headers)
    _style_header(ws)
    for row_idx, result in enumerate(batch.results, start=2):
        entry = result.entry
        layout = result.layout
        note = result.error
        if not note and result.hard_issues:
            note = result.hard_issues[0].message
        ws.append([
            entry.index,
            entry.class_name,
            entry.name,
            result.docx_path.name if result.docx_path else "",
            result.status,
            result.hard_count,
            result.reminder_count,
            result.manual_count,
            result.dates.get("申请日期", ""),
            result.dates.get("谈话时间", ""),
            result.dates.get("支部决议日期", ""),
            str(entry.active_date or ""),
            result.dates.get("发展对象日期", ""),
            result.eight_hours_total or "",
            result.talk_count,
            result.talk_interval_days if result.talk_interval_days is not None else "",
            layout.page_count if layout else "",
            ("✅" if layout and layout.ok else "❌" if layout and not layout.manual_review else "需人工"),
            note,
        ])
        fill = STATUS_FILL.get(result.status)
        if fill:
            ws.cell(row=row_idx, column=5).fill = PatternFill("solid", fgColor=fill)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    _set_widths(ws, {
        "A": 6, "B": 14, "C": 10, "D": 28, "E": 12, "F": 10, "G": 8, "H": 10,
        "I": 14, "J": 14, "K": 14, "L": 16, "M": 14, "N": 10, "O": 8, "P": 12,
        "Q": 6, "R": 10, "S": 40,
    })
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    # Sheet2 问题明细
    ws2 = wb.create_sheet("问题明细")
    ws2.append([
        "序号", "班级", "姓名", "章节/字段", "严重度", "规则ID", "问题描述",
        "当前值", "建议修改", "规则依据",
    ])
    _style_header(ws2)
    row_idx = 2
    for result in batch.results:
        for issue in result.issues:
            ws2.append([
                result.entry.index,
                result.entry.class_name,
                result.entry.name,
                issue.section,
                SEVERITY_LABEL.get(issue.severity, issue.severity),
                issue.rule_id,
                issue.message,
                issue.current,
                issue.suggestion,
                issue.source,
            ])
            fill = {"hard": "FFC7CE", "reminder": "FFEB9C", "manual": "DDEBF7"}.get(issue.severity)
            if fill:
                ws2.cell(row=row_idx, column=5).fill = PatternFill("solid", fgColor=fill)
            row_idx += 1
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = ws2.dimensions
    _set_widths(ws2, {
        "A": 6, "B": 14, "C": 10, "D": 18, "E": 10, "F": 16,
        "G": 55, "H": 28, "I": 32, "J": 28,
    })
    for row in ws2.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    # Sheet3 批次汇总
    ws3 = wb.create_sheet("批次汇总")
    summary_rows = [
        ("批次", batch.config.round_name),
        ("规则版本", batch.config.rules_profile),
        ("名单人数", batch.roster_total or batch.total),
        ("实审人数", batch.total),
        ("docx 匹配数", batch.total - batch.missing),
        ("缺失", batch.missing),
        ("多余 docx", len(batch.extras)),
        ("通过", batch.passed),
        ("需修改", batch.needs_fix),
        ("需人工复核", batch.needs_manual),
        ("开始时间", batch.started_at.strftime("%Y-%m-%d %H:%M:%S")),
        ("结束时间", batch.finished_at.strftime("%Y-%m-%d %H:%M:%S")),
        ("工具版本", batch.tool_version),
        ("配置哈希", batch.config_hash),
        ("渲染器", batch.config.renderer),
        ("名单文件", str(batch.config.roster)),
        ("待审目录", str(batch.config.input_dir)),
        ("校历目录", str(batch.config.calendar_dir or "")),
    ]
    ws3.append(["项目", "值"])
    _style_header(ws3)
    for item in summary_rows:
        ws3.append(list(item))
    if batch.extras:
        ws3.append([])
        ws3.append(["多余 docx", ""])
        for path in batch.extras:
            ws3.append(["", path.name])
    if batch.skipped:
        ws3.append([])
        ws3.append(["跳过的不支持文件", ""])
        for path in batch.skipped:
            ws3.append(["", path.name])
    if batch.unreadable:
        ws3.append([])
        ws3.append(["无法读取的 docx", ""])
        for path in batch.unreadable:
            ws3.append(["", path.name])
    _set_widths(ws3, {"A": 22, "B": 70})
    for row in ws3.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    wb.save(path)
    return path


# ---------------------------------------------------------------------------
# 每人意见
# ---------------------------------------------------------------------------

def _issue_block(title: str, issues: list[Any]) -> list[str]:
    lines = [title]
    if not issues:
        lines.append("  无")
    for idx, issue in enumerate(issues, 1):
        lines.append(f"  {idx}. 【{issue.section}】{issue.message}")
        if issue.current:
            lines.append(f"     当前：{issue.current}")
        if issue.suggestion:
            lines.append(f"     建议：{issue.suggestion}")
    lines.append("")
    return lines


def write_person_reports(batch: BatchResult, directory: str | Path) -> Path:
    output = Path(directory)
    output.mkdir(parents=True, exist_ok=True)
    for result in batch.results:
        if result.status == "通过":
            continue
        entry = result.entry
        filename = f"{entry.index:02d}_{_safe_name(entry.name)}.txt"
        lines = [
            "=" * 70,
            f"{batch.config.round_name} 入团发展对象材料审查意见",
            "=" * 70,
            f"姓名：{entry.name}",
            f"班级：{entry.class_name}",
            f"文档：{result.docx_path.name if result.docx_path else '未找到'}",
            f"结论：{result.status}",
            f"必须修改：{result.hard_count} 项；提醒：{result.reminder_count} 项；人工复核：{result.manual_count} 项",
            "",
        ]
        if result.docx_path is None:
            lines.append("未找到对应 docx，请确认是否已提交，或文件名/文档内姓名是否与名单一致。")
        else:
            lines += _issue_block("一、必须修改", result.hard_issues)
            lines += _issue_block("二、提醒（不判不合格，但建议核对）", result.reminders)
            lines += _issue_block("三、人工复核（打印/签字/盖章等）", result.manuals)
            lines += [
                "  以下表单物理项请人工确认：",
                "  - 双面打印",
                "  - 一式两份",
                "  - 分团委/校团委签字+盖章（团支书提交时这两栏应留空）",
                "  - 手写签名，不可电子签",
                "  - 公示期不少于 5 个工作日",
                "  - 谈话人是否为学院辅导员/团支部书记",
                "  - 培养联系人是否为团员或党员",
                "",
            ]
            lines += [
                "四、关键数据",
                f"  申请日期：{result.dates.get('申请日期', '') or '—'}",
                f"  谈话时间：{result.dates.get('谈话时间', '') or '—'}",
                f"  入团积极分子支部决议日期：{result.dates.get('支部决议日期', '') or '—'}",
                f"  分团委最早确认日期（预留1工作日）：{result.dates.get('分团委最早确认日期', '') or '—'}",
                f"  发展对象日期：{result.dates.get('发展对象日期', '') or '—'}",
                f"  8 学时合计：{result.eight_hours_total:g} 学时",
                f"  谈心谈话：{result.talk_count} 次"
                + (f"，间隔 {result.talk_interval_days} 天" if result.talk_interval_days is not None else ""),
                f"  页面结构：{result.layout.page_count if result.layout else '未渲染'} 页"
                + (f"（{result.layout.renderer}）" if result.layout else ""),
                "",
            ]
        lines += [
            "=" * 70,
            "请按“必须修改”逐项修改后重新提交；签名处保留空白、打印后手写。",
            "=" * 70,
        ]
        (output / filename).write_text("\n".join(lines) + "\n", encoding="utf-8-sig")
    return output


# ---------------------------------------------------------------------------
# 汇总 Markdown
# ---------------------------------------------------------------------------

def write_summary_md(batch: BatchResult, path: str | Path) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    lines = [
        f"# {batch.config.round_name} 入团发展对象材料审查汇总",
        "",
        f"- 生成时间：{batch.finished_at.strftime('%Y-%m-%d %H:%M:%S')}",
        f"- 规则版本：{batch.config.rules_profile}",
        f"- 工具版本：{batch.tool_version}",
        f"- 配置哈希：{batch.config_hash}",
        f"- 名单：`{batch.config.roster}`",
        f"- 待审目录：`{batch.config.input_dir}`",
        f"- 校历目录：`{batch.config.calendar_dir or ''}`",
        "",
        "## 总体统计",
        "",
        "| 项目 | 数量 |",
        "|---|---|",
        f"| 名单人数 | {batch.roster_total or batch.total} |",
        f"| 实审人数 | {batch.total} |",
        f"| 匹配 docx | {batch.total - batch.missing} |",
        f"| 缺失 | {batch.missing} |",
        f"| 多余 docx | {len(batch.extras)} |",
        f"| 通过 | {batch.passed} |",
        f"| 需修改 | {batch.needs_fix} |",
        f"| 需人工复核 | {batch.needs_manual} |",
        "",
        "## 逐人结论",
        "",
        "| 序号 | 班级 | 姓名 | 结论 | 必须修改 | 提醒 | 人工复核 |",
        "|---|---|---|---|---|---|---|",
    ]
    for result in batch.results:
        lines.append(
            f"| {result.entry.index} | {result.entry.class_name} | {result.entry.name} | "
            f"{result.status} | {result.hard_count} | {result.reminder_count} | {result.manual_count} |"
        )
    lines.append("")

    if batch.missing:
        lines += ["## 缺失名单", ""]
        for result in batch.results:
            if result.docx_path is None:
                lines.append(f"- {result.entry.index}. {result.entry.class_name} {result.entry.name}")
        lines.append("")
    if batch.extras:
        lines += ["## 多余 docx（不在 15 人名单内）", ""]
        for p in batch.extras:
            lines.append(f"- `{p.name}`")
        lines.append("")
    if batch.skipped:
        lines += ["## 跳过的不支持文件", ""]
        for p in batch.skipped:
            lines.append(f"- `{p.name}`（仅支持 .docx）")
        lines.append("")
    if batch.unreadable:
        lines += ["## 无法读取的 docx", ""]
        for p in batch.unreadable:
            lines.append(f"- `{p.name}`（文件损坏或缺少表格，请另存为 .docx 后重试）")
        lines.append("")

    # 共性问题
    from collections import Counter
    counter: Counter[tuple[str, str]] = Counter()
    for result in batch.results:
        for issue in result.issues:
            counter[(issue.severity, issue.section)] += 1
    if counter:
        lines += ["## 问题分布", "", "| 严重度 | 章节/字段 | 次数 |", "|---|---|---|"]
        for (severity, section), count in counter.most_common():
            lines.append(f"| {SEVERITY_LABEL.get(severity, severity)} | {section} | {count} |")
        lines.append("")

    lines += [
        "## 人工复核清单（表单物理项）",
        "",
        "- [ ] 手写签名是否真正手写（谈话人签字、支部书记签名、谈心谈话谈话人、8 学时证明人）",
        "- [ ] 双面打印",
        "- [ ] 分团委/校团委签字+盖章（提交时这两栏应留空）",
        "- [ ] 公示期不少于 5 个工作日",
        "- [ ] 谈话人是否为学院辅导员/团支部书记",
        "- [ ] 培养联系人是否为团员或党员",
        "- [ ] 一式两份",
        "- [ ] 字体、字号、行距、页边距是否符合审批细节 PDF",
        "",
        "## 规则来源",
        "",
        "- 团中央《中国共产主义青年团发展团员工作细则》（中青发〔2023〕13号）",
        "- 共青团中央基层建设部《发展团员工作手册（2026年3月版）》",
        "- 北京高校共青团 2025/2026 年团员发展工作指引",
        "- 院团委《入团考察表审批细节》PDF（含校团委红笔批注）",
        "- 2026-10 修订版《发展团员工作细则》为 2027-01-01 施行，本轮未启用（规则版本 2026 仅骨架）",
        "",
    ]
    path.write_text("\n".join(lines), encoding="utf-8")
    return path


# ---------------------------------------------------------------------------
# JSON
# ---------------------------------------------------------------------------

def _person_to_dict(result: PersonResult) -> dict[str, Any]:
    data = asdict(result)
    data["entry"] = asdict(result.entry)
    data["docx_path"] = str(result.docx_path) if result.docx_path else None
    data["status"] = result.status
    if result.layout is not None:
        data["layout"] = {
            "ok": result.layout.ok,
            "renderer": result.layout.renderer,
            "page_count": result.layout.page_count,
            "issues": result.layout.issues,
            "manual_review": result.layout.manual_review,
            "page_markers": result.layout.page_markers,
        }
    return data


def write_json(batch: BatchResult, path: str | Path) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    payload = {
        "round_name": batch.config.round_name,
        "rules_profile": batch.config.rules_profile,
        "tool_version": batch.tool_version,
        "config_hash": batch.config_hash,
        "started_at": batch.started_at.isoformat(),
        "finished_at": batch.finished_at.isoformat(),
        "config": batch.config.to_dict(),
        "summary": {
            "total": batch.total,
            "roster_total": batch.roster_total or batch.total,
            "missing": batch.missing,
            "passed": batch.passed,
            "needs_fix": batch.needs_fix,
            "needs_manual": batch.needs_manual,
            "extras": [str(p) for p in batch.extras],
            "skipped": [str(p) for p in batch.skipped],
            "unreadable": [str(p) for p in batch.unreadable],
        },
        "results": [_person_to_dict(r) for r in batch.results],
    }
    path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2, default=str) + "\n",
        encoding="utf-8",
    )
    return path


# ---------------------------------------------------------------------------
# 校准
# ---------------------------------------------------------------------------

def write_calibration_report(results: list[PersonResult], output: str | Path) -> Path:
    path = Path(output)
    path.parent.mkdir(parents=True, exist_ok=True)
    lines = [
        "# 校准报告（非正式审查结论）",
        "",
        "| 文件 | 状态 | 必须修改 | 提醒 | 人工复核 | 页数 | 页面结构 |",
        "|---|---|---|---|---|---|---|",
    ]
    for result in results:
        lines.append(
            f"| {result.docx_path.name if result.docx_path else result.entry.name} | "
            f"{result.status} | {result.hard_count} | {result.reminder_count} | "
            f"{result.manual_count} | {result.layout.page_count if result.layout else '-'} | "
            f"{'✅' if result.layout and result.layout.ok else '❌' if result.layout else '-'} |"
        )
    lines.append("")
    for result in results:
        lines += [f"## {result.docx_path.name if result.docx_path else result.entry.name}", ""]
        for severity, label in (("hard", "必须修改"), ("reminder", "提醒"), ("manual", "人工复核")):
            issues = [i for i in result.issues if i.severity == severity]
            if not issues:
                continue
            lines.append(f"### {label}")
            for issue in issues[:20]:
                lines.append(f"- [{issue.rule_id}] 【{issue.section}】{issue.message}")
                if issue.current:
                    lines.append(f"  - 当前：{issue.current}")
            lines.append("")
    path.write_text("\n".join(lines), encoding="utf-8")
    return path
