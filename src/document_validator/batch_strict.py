"""批量严格验证工具 - 生成 JSON 报告（开发者使用）。

可通过以下方式运行：
    python -m document_validator.batch_strict <目录路径>
"""

from __future__ import annotations

import sys
from datetime import datetime
from pathlib import Path

# Windows 控制台 GBK 编码兼容
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
except Exception:  # noqa: BLE001
    pass

from document_validator.batch import discover_docx_files, validate_single_doc
from document_validator.reports import generate_json_report
from document_validator.validators import StrictValidator


def main(argv: list[str] | None = None) -> int:
    argv = argv if argv is not None else sys.argv[1:]
    if not argv:
        print("用法：python -m document_validator.batch_strict <目录路径>")
        print("示例：python -m document_validator.batch_strict tests/test-data")
        return 1

    root_dir = argv[0]
    root_path = Path(root_dir)
    if not root_path.exists():
        print(f"错误：目录不存在 - {root_dir}")
        return 1

    validator = StrictValidator()
    doc_files = discover_docx_files(root_path)

    if not doc_files:
        print(f"在目录 {root_dir} 中未找到 .docx 文件")
        return 1

    print(f"找到 {len(doc_files)} 个 Word 文档，开始批量严格验证...\n")
    print("=" * 80)

    results = []
    for idx, doc_file in enumerate(doc_files, 1):
        print(f"\n[{idx}/{len(doc_files)}] 正在验证：{doc_file.name}")
        print("-" * 80)
        result = validate_single_doc(validator.validate, doc_file)
        results.append(result)

        hard_errors = result["hard_errors"]
        warnings = result["warnings"]
        if hard_errors == 0 and warnings == 0:
            print("✅ 通过 - 所有检查项均符合要求")
        elif hard_errors == 0:
            print(f"⚠️  通过（有{warnings}个警告）")
        else:
            print(f"❌ 未通过 - {hard_errors}个硬性要求错误，{warnings}个警告")

        for error in result["hard_error_list"]:
            print(f"  ⚠️  {error}")
        for warning in result["warning_list"]:
            print(f"  ⚠️  {warning}")

    total = len(results)
    passed = sum(1 for r in results if r["passed"])
    failed = total - passed

    print("\n" + "=" * 80)
    print("批量验证汇总报告")
    print("=" * 80)
    print(f"\n总计：{total} 个文档")
    print(f"✅ 通过：{passed} 个")
    print(f"❌ 未通过：{failed} 个")

    summary_file = root_path / f"批量严格验证报告_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
    generate_json_report(
        [
            {
                "folder_name": root_path.name,
                "folder_path": str(root_path),
                "total": total,
                "passed": passed,
                "failed": failed,
                "results": results,
            }
        ],
        summary_file,
    )
    print(f"\n汇总报告已保存到：{summary_file}")
    print("=" * 80)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
