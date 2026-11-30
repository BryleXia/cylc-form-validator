"""验证报告生成（TXT / JSON）。"""

from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path
from typing import Any


# ---------------------------------------------------------------------------
# 数据归一化
# ---------------------------------------------------------------------------

def _simplify_error(error: str) -> str:
    """去除错误信息中的标记前缀，方便阅读。"""
    for marker in (
        "【硬性要求】",
        "【硬性要求①】",
        "【硬性要求②】",
        "【硬性要求③】",
        "【硬性要求④】",
    ):
        error = error.replace(marker, "")
    return error.strip()


# ---------------------------------------------------------------------------
# TXT 报告
# ---------------------------------------------------------------------------

def generate_txt_report(all_results: list[dict[str, Any]], output_file: str | Path) -> None:
    """生成院团委使用的 TXT 批量验证报告。"""
    output_file = Path(output_file)
    total_docs = sum(r.get("total", 0) for r in all_results)
    total_passed = sum(r.get("passed", 0) for r in all_results)
    total_failed = sum(r.get("failed", 0) for r in all_results)
    pass_rate = (total_passed / total_docs * 100) if total_docs else 0.0

    with open(output_file, "w", encoding="utf-8") as f:
        f.write("=" * 80 + "\n")
        f.write("入团积极分子考察表 - 批量验证报告\n")
        f.write("=" * 80 + "\n")
        f.write(f"生成时间：{datetime.now().strftime('%Y年%m月%d日 %H:%M:%S')}\n")
        f.write(f"验证班级数：{len(all_results)}\n\n")

        f.write("【总体统计】\n")
        f.write(f"  文档总数：{total_docs} 个\n")
        f.write(f"  ✅ 通过：{total_passed} 个\n")
        f.write(f"  ❌ 未通过：{total_failed} 个\n")
        f.write(f"  通过率：{pass_rate:.1f}%\n\n")

        f.write("=" * 80 + "\n")
        f.write("【各班级验证详情】\n")
        f.write("=" * 80 + "\n\n")

        for idx, folder_result in enumerate(all_results, 1):
            f.write(f"{idx}. {folder_result.get('folder_name', '未知班级')}\n")
            f.write("-" * 80 + "\n")
            f.write(f"   文档总数：{folder_result.get('total', 0)} 个\n")
            f.write(f"   ✅ 通过：{folder_result.get('passed', 0)} 个\n")
            f.write(f"   ❌ 未通过：{folder_result.get('failed', 0)} 个\n\n")

            for doc in folder_result.get("results", []):
                if doc.get("passed", False):
                    f.write(f"   ✅ {doc.get('name', '未知文档')}\n")
                else:
                    f.write(f"   ❌ {doc.get('name', '未知文档')}\n")
                    for error in doc.get("hard_error_list", []):
                        f.write(f"      • {_simplify_error(error)}\n")
            f.write("\n")

        if total_failed > 0:
            f.write("=" * 80 + "\n")
            f.write("【需要修改的文档汇总】\n")
            f.write("=" * 80 + "\n\n")

            for folder_result in all_results:
                failed_docs = [d for d in folder_result.get("results", []) if not d.get("passed", False)]
                if not failed_docs:
                    continue
                f.write(f"【{folder_result.get('folder_name', '未知班级')}】\n")
                for doc in failed_docs:
                    f.write(f"\n  文档：{doc.get('name', '未知文档')}\n")
                    f.write(f"  错误数：{doc.get('hard_errors', 0)} 个\n")
                    f.write(f"  需要修改的内容：\n")
                    for error in doc.get("hard_error_list", []):
                        f.write(f"    • {_simplify_error(error)}\n")
                f.write("\n")

        f.write("=" * 80 + "\n")
        f.write("【硬性要求说明】\n")
        f.write("=" * 80 + "\n\n")
        f.write("• 年龄：年满14周岁、不满28周岁（团章）\n")
        f.write("• 培养联系人：1-2名团员或党员\n")
        f.write("• 民族：必须以'族'结尾（例如：汉族、回族，不能只写'汉'）\n\n")
        f.write("① 出生年月：只需填写到xx年xx月，不需要具体到日\n")
        f.write("   正确示例：2006年9月\n")
        f.write("   错误示例：2006年9月28日 ❌\n\n")
        f.write("② 入团申请日期：需要具体到日\n")
        f.write("   正确示例：2025年11月9日 或 2025.11.9\n\n")
        f.write("③ 谈话日期：应在提交入团申请书后的一个月内，谈话人只写人名即可\n")
        f.write("   正确示例：谈话人：王五\n\n")
        f.write("④ 支部决议：日期应在谈话后、不能是谈话当天（30天上限待院团委确认）\n\n")
        f.write("=" * 80 + "\n")
        f.write("如有问题，请联系相关负责人\n")
        f.write("=" * 80 + "\n")


# ---------------------------------------------------------------------------
# JSON 报告
# ---------------------------------------------------------------------------

def generate_json_report(
    all_results: list[dict[str, Any]],
    output_file: str | Path,
    include_details: bool = True,
) -> None:
    """生成 JSON 格式的批量验证报告。"""
    output_file = Path(output_file)
    total_docs = sum(r.get("total", 0) for r in all_results)
    total_passed = sum(r.get("passed", 0) for r in all_results)
    total_failed = sum(r.get("failed", 0) for r in all_results)

    summary = {
        "生成时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "文档总数": total_docs,
        "通过": total_passed,
        "未通过": total_failed,
        "通过率": f"{(total_passed / total_docs * 100):.1f}%" if total_docs else "N/A",
    }
    if include_details:
        summary["班级详情"] = all_results

    with open(output_file, "w", encoding="utf-8") as f:
        json.dump(summary, f, ensure_ascii=False, indent=2)
