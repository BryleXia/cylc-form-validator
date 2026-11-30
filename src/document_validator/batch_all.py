"""批量验证工具 - 适合院团委使用（生成 TXT 报告）。

可通过以下方式运行：
    python -m document_validator.batch_all <目录路径>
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

from document_validator.batch import print_summary, scan_documents
from document_validator.reports import generate_txt_report
from document_validator.validators import StrictValidator


def main(argv: list[str] | None = None) -> int:
    argv = argv if argv is not None else sys.argv[1:]
    if not argv:
        print("用法：python -m document_validator.batch_all <目录路径>")
        print("示例：python -m document_validator.batch_all tests/test-data")
        return 1

    root_dir = argv[0]
    root_path = Path(root_dir)
    if not root_path.exists():
        print(f"错误：目录不存在 - {root_dir}")
        return 1

    print("=" * 80)
    print("入团积极分子考察表 - 批量验证工具")
    print("=" * 80)
    print(f"扫描目录：{root_dir}\n")

    validator = StrictValidator()
    all_results, skipped = scan_documents(root_path, validator.validate)

    if not all_results and not skipped:
        print("未找到任何 Word 文档！")
        return 1

    for folder_result in all_results:
        print(
            f"正在验证：{folder_result['folder_name']} ... "
            f"完成：{folder_result['passed']}/{folder_result['total']} 通过\n"
        )

    if skipped:
        print(f"⚠️  跳过 {len(skipped)} 个不支持的文件（仅支持 .docx）：")
        for p in skipped:
            print(f"  - {p.name}")
        print()

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    txt_report = root_path / f"验证报告_{timestamp}.txt"
    generate_txt_report(all_results, txt_report)

    print_summary(all_results)
    print(f"\n详细报告已保存到：{txt_report}")
    print("=" * 80)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
