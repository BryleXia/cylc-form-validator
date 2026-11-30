"""dv-review 命令行：init / run / calibrate。"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
except Exception:  # noqa: BLE001
    pass

from document_validator.full_review.checks import Reviewer
from document_validator.full_review.config import ReviewConfig, init_config
from document_validator.full_review.evaluate import (
    evaluate_labels,
    load_labels,
    write_evaluation_report,
)
from document_validator.full_review.validation import build_manifest
from document_validator.full_review.evidence import build_evidence_dir
from document_validator.full_review.inspect import (
    format_inspection,
    inspect_template,
    write_template_map,
)
from document_validator.full_review.output import (
    write_calibration_report,
    write_outputs,
)


def cmd_init(args: argparse.Namespace) -> int:
    work = Path(args.work_dir).expanduser().resolve()
    work.mkdir(parents=True, exist_ok=True)
    target = Path(args.config)
    if not target.is_absolute():
        target = work / target
    if target.exists() and not args.force:
        print(f"配置已存在：{target}")
        print("如需覆盖，请加 --force")
        return 1
    path = init_config(work, target)
    print(f"已生成配置：{path}")
    print(f"名单：{work / 'roster.xlsx'}")
    print(f"待审目录：{work / 'pending_docs'}")
    print(f"校历：{work / '校历'}")
    print(f"输出：{work / '审查输出'}")
    print("请把 15 份 docx 放入待审目录，然后运行：")
    print(f'  dv-review run --config "{path}"')
    return 0


def cmd_inspect_template(args: argparse.Namespace) -> int:
    path = Path(args.template).expanduser().resolve()
    if not path.exists():
        print(f"模板不存在：{path}")
        return 1
    try:
        data = inspect_template(path)
    except Exception as exc:  # noqa: BLE001
        print(f"检查模板失败：{exc}")
        return 1
    if args.json:
        print(json.dumps(data, ensure_ascii=False, indent=2))
    else:
        print(format_inspection(data))
    return 0


def cmd_map_template(args: argparse.Namespace) -> int:
    template = Path(args.template).expanduser().resolve()
    if not template.exists():
        print(f"模板不存在：{template}")
        return 1
    output = Path(args.output).expanduser().resolve() if args.output else (
        template.parent / "template_map.json"
    )
    try:
        path = write_template_map(template, output)
    except Exception as exc:  # noqa: BLE001
        print(f"生成锚点地图失败：{exc}")
        return 1
    print(f"已生成锚点地图：{path}")
    print("把它写进 review_config.json 的 template_map 即可复用。")
    return 0


def cmd_manifest(args: argparse.Namespace) -> int:
    paths = [Path(p) for p in args.path]
    if not paths:
        print("至少给一个 --path（文档或目录）")
        return 1
    out = Path(args.out).expanduser().resolve() if args.out else (
        paths[0].parent / "manifest.json"
    )
    payload = build_manifest(paths, out)
    docs = payload["docs"]
    print(f"已生成清单：{out}")
    print(f"文档数：{len(docs)}；排除：{sum(1 for d in docs if d['excluded'])}")
    for doc in docs:
        if doc["excluded"]:
            print(f"  exclude {Path(doc['path']).name} duplicate_of={doc['duplicate_of']}")
    return 0


def cmd_evidence(args: argparse.Namespace) -> int:
    config_path = Path(args.config).expanduser().resolve()
    if not config_path.exists():
        print(f"配置文件不存在：{config_path}")
        return 1
    config = ReviewConfig.load(config_path)
    paths = [Path(p) for p in args.path] or [config.input_dir]
    out = Path(args.out).expanduser().resolve() if args.out else (
        config.output_dir / "证据卡"
    )
    try:
        cards = build_evidence_dir(
            config,
            paths,
            out,
            render_pdf=not args.no_pdf,
            context_manifest=args.context,
        )
    except Exception as exc:  # noqa: BLE001
        print(f"生成证据卡失败：{exc}")
        return 1
    print("=" * 80)
    print(f"证据卡：{out}")
    print(f"文档数：{len(cards)}")
    for card in cards:
        hard = sum(1 for row in card.rows if row["severity"] == "hard")
        print(
            f"{card.docx_path.name:<50} 页数 {card.layout.get('page_count', '—')} "
            f"必须修改 {hard} 证据 {len(card.rows)}"
        )
    print(f"汇总：{out / 'summary.md'}")
    return 0


def cmd_evaluate(args: argparse.Namespace) -> int:
    labels_path = Path(args.labels).expanduser().resolve()
    if not labels_path.exists():
        print(f"标签文件不存在：{labels_path}")
        return 1
    labels = load_labels(labels_path)
    result = evaluate_labels(labels)
    out = Path(args.out).expanduser().resolve() if args.out else (
        labels_path.parent / "evaluation.md"
    )
    report = write_evaluation_report(result, out)
    print("=" * 80)
    print(f"标签数：{result['total_labels']}")
    print(f"TP/FP/FN：{result['tp']}/{result['fp']}/{result['fn']}")
    print(f"Precision：{result['precision'] if result['precision'] is not None else '—'}")
    print(f"Recall：{result['recall'] if result['recall'] is not None else '—'}")
    print(f"报告：{report}")
    return 0


def cmd_run(args: argparse.Namespace) -> int:
    config_path = Path(args.config).expanduser().resolve()
    if not config_path.exists():
        print(f"配置文件不存在：{config_path}")
        print('先运行：dv-review init --work-dir "C:\\path\\to\\work_dir"')
        return 1
    config = ReviewConfig.load(config_path)
    if args.renderer:
        config.renderer = args.renderer
    problems = config.validate()
    if problems:
        print("配置检查未通过：")
        for item in problems:
            print(f"  - {item}")
        print("\n请修正 review_config.json 中的路径后重试。")
        return 1

    reviewer = Reviewer(config)
    print("=" * 80)
    print(f"{config.round_name} 入团发展对象材料审查")
    print("=" * 80)
    print(f"名单：{config.roster}")
    print(f"待审：{config.input_dir}")
    print(f"规则版本：{config.rules_profile} | 渲染器：{config.renderer}")
    print(f"锚点地图：{config.template_map or '内置默认地图'}")
    print("开始扫描...\n")

    batch = reviewer.review_all(limit=args.limit)
    run_dir = write_outputs(batch, args.output or config.output_dir)

    print("-" * 80)
    print(f"名单人数：{batch.roster_total or batch.total}")
    print(f"实审人数：{batch.total}")
    print(f"匹配 docx：{batch.total - batch.missing}")
    print(f"缺失：{batch.missing}")
    print(f"多余 docx：{len(batch.extras)}")
    print(f"通过：{batch.passed}")
    print(f"需修改：{batch.needs_fix}")
    print(f"需人工复核：{batch.needs_manual}")
    if batch.skipped:
        print(f"跳过不支持文件：{len(batch.skipped)}")
    if batch.unreadable:
        print(f"无法读取 docx：{len(batch.unreadable)}")
    print("-" * 80)
    print(f"总表：{run_dir / '审查总表.xlsx'}")
    print(f"每人意见：{run_dir / '修改意见'}")
    print(f"汇总：{run_dir / '审查汇总.md'}")
    print(f"JSON：{run_dir / 'review_result.json'}")
    return 0


def cmd_calibrate(args: argparse.Namespace) -> int:
    config_path = Path(args.config).expanduser().resolve()
    if not config_path.exists():
        print(f"配置文件不存在：{config_path}")
        return 1
    config = ReviewConfig.load(config_path)
    paths: list[Path] = []
    for item in (config.template, config.reference):
        if item is not None and item.exists():
            paths.append(item)
    paths.extend(Path(p) for p in args.path)
    if not paths:
        print("没有可校准的文件；请在配置中设置 template/reference，或用 --path 指定。")
        return 1

    reviewer = Reviewer(config)
    results = reviewer.calibrate(paths, skip_layout=args.skip_layout)
    output = Path(args.output) if args.output else (config.output_dir / "校准报告.md")
    write_calibration_report(results, output)
    print("=" * 80)
    print("校准完成（非正式审查结论）")
    print("=" * 80)
    for result in results:
        name = result.docx_path.name if result.docx_path else result.entry.name
        print(
            f"{name:<40} {result.status:<10} "
            f"必须改 {result.hard_count:>3} | 提醒 {result.reminder_count:>3} | "
            f"人工 {result.manual_count:>3} | 页数 {result.layout.page_count if result.layout else '-'}"
        )
    print(f"\n校准报告：{output}")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="dv-review",
        description="入团发展对象材料全量审查（可复用）",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_init = sub.add_parser("init", help="生成每轮批次配置")
    p_init.add_argument("--work-dir", default=".", help="工作文件夹（默认当前目录）")
    p_init.add_argument("--config", default="review_config.json", help="配置文件名")
    p_init.add_argument("--force", action="store_true", help="覆盖已有配置")
    p_init.set_defaults(func=cmd_init)

    p_inspect = sub.add_parser("inspect-template", help="检查模板结构/锚点/字段")
    p_inspect.add_argument("--template", required=True, help="模板 docx 路径")
    p_inspect.add_argument("--json", action="store_true", help="输出 JSON")
    p_inspect.set_defaults(func=cmd_inspect_template)

    p_map = sub.add_parser("map-template", help="从模板生成锚点地图 JSON")
    p_map.add_argument("--template", required=True, help="模板 docx 路径")
    p_map.add_argument("--output", default=None, help="输出 JSON（默认模板同目录 template_map.json）")
    p_map.set_defaults(func=cmd_map_template)

    p_manifest = sub.add_parser("manifest", help="生成验证集 manifest（hash/表格形状/重复文档）")
    p_manifest.add_argument("--path", action="append", default=[], help="文档或目录（可多次）")
    p_manifest.add_argument("--out", default=None, help="输出 manifest.json")
    p_manifest.set_defaults(func=cmd_manifest)

    p_ev = sub.add_parser("evidence", help="生成每份文档的 PDF/裁图/问题证据卡")
    p_ev.add_argument("--config", default="review_config.json", help="配置文件路径")
    p_ev.add_argument("--path", action="append", default=[], help="文档或目录（可多次）")
    p_ev.add_argument("--out", default=None, help="输出目录（默认审查输出/证据卡）")
    p_ev.add_argument("--context", default=None, help="manifest.json；用其中推断的 active_date 跑上下文检查")
    p_ev.add_argument("--no-pdf", action="store_true", help="不渲染 PDF/页面图（只出字段和问题表）")
    p_ev.set_defaults(func=cmd_evidence)

    p_eval = sub.add_parser("evaluate", help="按标签表计算 rule 级 precision/recall/F1")
    p_eval.add_argument("--labels", required=True, help="labels CSV/JSONL")
    p_eval.add_argument("--out", default=None, help="输出报告（默认 labels 同目录 evaluation.md）")
    p_eval.set_defaults(func=cmd_evaluate)

    p_run = sub.add_parser("run", help="执行全量审查")
    p_run.add_argument("--config", default="review_config.json", help="配置文件路径")
    p_run.add_argument("--output", default=None, help="输出根目录（默认用配置里的 output_dir）")
    p_run.add_argument("--renderer", choices=["auto", "word", "libreoffice"], default=None)
    p_run.add_argument("--limit", type=int, default=None, help="只审前 N 人（调试用）")
    p_run.set_defaults(func=cmd_run)

    p_cal = sub.add_parser("calibrate", help="用模板/范本/旧材料校准规则")
    p_cal.add_argument("--config", default="review_config.json", help="配置文件路径")
    p_cal.add_argument("--path", action="append", default=[], help="额外校准文件或目录（可多次）")
    p_cal.add_argument("--skip-layout", action="store_true", help="跳过 Word 四页渲染（快速校准）")
    p_cal.add_argument("--output", default=None, help="校准报告路径")
    p_cal.set_defaults(func=cmd_calibrate)
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
