"""基于模板要求的增强验证工具（旧版入口兼容封装）。

当前已合并到 StrictValidator，保留此入口用于兼容旧习惯。
新用法推荐：
    python -m document_validator.cli validate --strict examples/sample.docx
"""

import sys
from pathlib import Path

# Windows 控制台 GBK 编码兼容
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
except Exception:  # noqa: BLE001
    pass

from document_validator.validators import StrictValidator


def main() -> int:
    default_doc = Path("examples/sample.docx")
    doc_path = Path(sys.argv[1]) if len(sys.argv) > 1 else default_doc

    validator = StrictValidator()
    result = validator.validate(doc_path)
    validator.print_report(result)

    import json

    report_file = doc_path.parent / f"{doc_path.stem}_增强验证报告.json"
    with open(report_file, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(f"\n增强验证报告已保存到：{report_file}")
    return 0 if result["是否通过"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
