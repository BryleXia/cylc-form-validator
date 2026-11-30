"""批量验证公共逻辑。"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Callable


# ---------------------------------------------------------------------------
# 文档发现
# ---------------------------------------------------------------------------

def discover_docx_files(root_dir: str | Path) -> list[Path]:
    """递归发现所有 .docx 文件，跳过临时文件和模板文件。"""
    root = Path(root_dir)
    if not root.exists():
        return []
    if root.is_file() and root.suffix.lower() == ".docx":
        return [root]

    files: list[Path] = []
    for path in root.rglob("*.docx"):
        name = path.name
        if name.startswith("~$"):
            continue
        if name.startswith("填写模板"):
            continue
        files.append(path)
    return sorted(files)


def unsupported_files(root_dir: str | Path) -> list[Path]:
    """发现不支持的文件（如 .pdf），用于提示用户。"""
    root = Path(root_dir)
    if not root.exists() or root.is_file():
        return []
    return sorted(p for p in root.rglob("*") if p.is_file() and p.suffix.lower() in (".pdf",))


# ---------------------------------------------------------------------------
# 单文档验证
# ---------------------------------------------------------------------------

def validate_single_doc(
    validator: Callable[[str], dict[str, Any]],
    doc_file: Path,
) -> dict[str, Any]:
    """验证单个文档并返回标准化结果。"""
    try:
        result = validator(str(doc_file))
        hard_errors = result.get("硬性要求错误", 0)
        warnings = result.get("考察期警告", 0)
        hard_error_list = [e for e in result.get("错误列表", []) if "硬性要求" in e]
        if hard_errors and not hard_error_list:
            # 兜底：有些失败（如文档无法读取）可能没有带“硬性要求”标记
            hard_error_list = list(result.get("错误列表", [])) or ["验证失败（未提供具体错误信息）"]

        return {
            "name": doc_file.name,
            "path": str(doc_file),
            "hard_errors": hard_errors,
            "warnings": warnings,
            "hard_error_list": hard_error_list,
            "warning_list": result.get("警告列表", []),
            "passed": hard_errors == 0,
            "raw": result,
        }
    except Exception as exc:  # noqa: BLE001
        return {
            "name": doc_file.name,
            "path": str(doc_file),
            "hard_errors": 1,
            "warnings": 0,
            "hard_error_list": [f"验证失败：{exc}"],
            "warning_list": [],
            "passed": False,
            "raw": {"文档路径": str(doc_file), "错误": str(exc)},
        }


# ---------------------------------------------------------------------------
# 按文件夹分组验证
# ---------------------------------------------------------------------------

def scan_documents(
    root_dir: str | Path,
    validator: Callable[[str], dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[Path]]:
    """扫描目录并按直接父文件夹分组验证。

    返回：
        (all_results, skipped_files)
        all_results: 每个文件夹的验证汇总
        skipped_files: 被跳过的不支持文件（如 .pdf）
    """
    root = Path(root_dir)
    doc_files = discover_docx_files(root)
    pdf_files = unsupported_files(root)

    if not doc_files and not pdf_files:
        return [], []

    # 按直接父目录分组
    groups: dict[Path, list[Path]] = {}
    for doc in doc_files:
        parent = doc.parent
        groups.setdefault(parent, []).append(doc)

    all_results: list[dict[str, Any]] = []
    for folder in sorted(groups):
        results = [validate_single_doc(validator, doc) for doc in sorted(groups[folder])]
        all_results.append(
            {
                "folder_name": folder.name,
                "folder_path": str(folder),
                "total": len(results),
                "passed": sum(1 for r in results if r["passed"]),
                "failed": sum(1 for r in results if not r["passed"]),
                "results": results,
            }
        )

    return all_results, pdf_files


def print_summary(all_results: list[dict[str, Any]]) -> None:
    """在终端打印批量验证摘要。"""
    total_docs = sum(r.get("total", 0) for r in all_results)
    total_passed = sum(r.get("passed", 0) for r in all_results)
    total_failed = sum(r.get("failed", 0) for r in all_results)

    print("=" * 80)
    print("验证完成！")
    print("=" * 80)
    print(f"\n总计：{total_docs} 个文档")
    print(f"通过：{total_passed} 个")
    print(f"未通过：{total_failed} 个")
    if total_docs:
        print(f"通过率：{total_passed / total_docs * 100:.1f}%\n")

    failed_folders = [r for r in all_results if r.get("failed", 0) > 0]
    if failed_folders:
        print("需要修改的文件夹：")
        for folder in failed_folders:
            print(f"  - {folder.get('folder_name', '未知')}：{folder.get('failed', 0)} 个文档需要修改")
    print("=" * 80)
