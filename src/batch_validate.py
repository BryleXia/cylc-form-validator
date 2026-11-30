"""批量验证多个 Word 文档（旧版入口兼容封装）。

新用法推荐：
    python -m document_validator.batch_all <目录路径>
"""

import sys
from pathlib import Path

from document_validator.batch import discover_docx_files, validate_single_doc
from document_validator.validators import DocumentValidator


def main() -> int:
    target_dir = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(".")
    validator = DocumentValidator()
    doc_files = discover_docx_files(target_dir)

    if not doc_files:
        print(f"在目录 {target_dir} 中未找到 .docx 文件")
        return 1

    print(f"找到 {len(doc_files)} 个 Word 文档，开始批量验证...\n")
    results = []
    for doc_file in doc_files:
        print(f"正在验证：{doc_file.name}")
        result = validator.validate(doc_file)
        results.append(result)
        status = "✅ 通过" if result["是否通过"] else f"❌ 失败({result['错误数量']}个错误)"
        print(f"  结果：{status}\n")

    total = len(results)
    passed = sum(1 for r in results if r["是否通过"])
    failed = total - passed
    total_errors = sum(r["错误数量"] for r in results)

    from datetime import datetime

    summary = {
        "生成时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "总计": total,
        "通过": passed,
        "失败": failed,
        "总错误数": total_errors,
        "详细结果": results,
    }

    summary_file = target_dir / f"批量验证报告_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
    import json

    with open(summary_file, "w", encoding="utf-8") as f:
        json.dump(summary, f, ensure_ascii=False, indent=2)

    print("=" * 60)
    print("批量验证汇总")
    print("=" * 60)
    print(f"总计：{total} 个文档")
    print(f"通过：{passed} 个")
    print(f"失败：{failed} 个")
    print(f"总错误数：{total_errors} 个")
    print(f"\n汇总报告已保存到：{summary_file}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
