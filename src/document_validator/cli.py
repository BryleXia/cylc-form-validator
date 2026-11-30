"""统一命令行入口。"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

# Windows 控制台可能使用 GBK 编码，导致 emoji 显示失败
# 强制将 stdout/stderr 设为 UTF-8，避免 UnicodeEncodeError
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
except Exception:  # noqa: BLE001
    pass

from document_validator.batch import discover_docx_files, scan_documents
from document_validator.core import safe_load_docx
from document_validator.reports import generate_json_report, generate_txt_report
from document_validator.validators import DocumentValidator, StrictValidator


def _sample_doc() -> Path:
    """返回示例文档路径，供默认参数使用。"""
    return Path("examples/sample.docx")


def cmd_validate(args: argparse.Namespace) -> int:
    """单文档验证。"""
    doc_path = Path(args.document)
    if args.strict:
        validator: StrictValidator | DocumentValidator = StrictValidator(args.rules)
    else:
        validator = DocumentValidator(args.rules)

    result = validator.validate(doc_path)
    validator.print_report(result)

    if args.output:
        suffix = "_严格验证报告.json" if args.strict else "_验证报告.json"
        report_path = doc_path.parent / f"{doc_path.stem}{suffix}"
        import json

        with open(report_path, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2)
        print(f"\n报告已保存到：{report_path}")
    return 0 if result.get("是否通过", False) else 1


def cmd_batch(args: argparse.Namespace) -> int:
    """批量验证。"""
    root_path = Path(args.directory)
    if not root_path.exists():
        print(f"错误：目录不存在 - {root_path}")
        return 1

    validator = StrictValidator(args.rules)
    all_results, skipped = scan_documents(root_path, validator.validate)

    if not all_results and not skipped:
        print("未找到任何 Word 文档！")
        return 1

    if skipped:
        print(f"⚠️  跳过 {len(skipped)} 个不支持的文件（仅支持 .docx）")

    if args.format == "txt":
        from datetime import datetime

        output = root_path / f"验证报告_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        generate_txt_report(all_results, output)
    else:
        from datetime import datetime

        output = root_path / f"批量严格验证报告_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
        generate_json_report(all_results, output)

    print(f"报告已保存到：{output}")
    return 0


def cmd_analyze(args: argparse.Namespace) -> int:
    """分析文档表格结构。"""
    doc_path = Path(args.document)
    doc = safe_load_docx(doc_path)
    if doc is None:
        return 1

    print(f"\n{'='*80}")
    print(f"文档：{doc_path}")
    print(f"{'='*80}\n")

    if not doc.tables:
        print("❌ 文档中没有表格！")
        return 1

    for table_idx, table in enumerate(doc.tables):
        print(f"表格 {table_idx}：{len(table.rows)} 行 x {len(table.columns)} 列")
        for row_idx, row in enumerate(table.rows):
            cells = [cell.text.strip() for cell in row.cells]
            if any(cells):
                print(f"  行 {row_idx}: {cells}")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="document-validator",
        description="入团积极分子考察表格式验证工具",
    )
    parser.add_argument(
        "--rules",
        "-r",
        default=None,
        help="自定义规则文件路径（默认使用内置规则）",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    # validate
    validate_parser = subparsers.add_parser("validate", help="验证单个文档")
    validate_parser.add_argument("document", nargs="?", default=str(_sample_doc()), help="要验证的 .docx 文件")
    validate_parser.add_argument("--strict", "-s", action="store_true", help="使用严格验证器")
    validate_parser.add_argument("--output", "-o", action="store_true", help="保存 JSON 报告")
    validate_parser.set_defaults(func=cmd_validate)

    # batch
    batch_parser = subparsers.add_parser("batch", help="批量验证目录")
    batch_parser.add_argument("directory", help="包含 .docx 的目录")
    batch_parser.add_argument("--format", "-f", choices=["txt", "json"], default="txt", help="报告格式")
    batch_parser.set_defaults(func=cmd_batch)

    # analyze
    analyze_parser = subparsers.add_parser("analyze", help="分析文档表格结构")
    analyze_parser.add_argument("document", nargs="?", default=str(_sample_doc()), help="要分析的 .docx 文件")
    analyze_parser.set_defaults(func=cmd_analyze)

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
