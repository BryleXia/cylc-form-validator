"""pytest 共享 fixture（使用合成脱敏样例，不含任何真实个人数据）。"""

from __future__ import annotations

from pathlib import Path

import pytest
from docx import Document

from document_validator.validators import StrictValidator


@pytest.fixture
def project_root() -> Path:
    return Path(__file__).resolve().parent.parent


@pytest.fixture
def template_doc(project_root: Path) -> Path:
    return project_root / "examples" / "blank_template.docx"


@pytest.fixture
def sample_doc(template_doc: Path, tmp_path: Path) -> Path:
    """基于空白脱敏模板现场生成虚拟测试样本（用于基础/严格校验测试）。"""
    doc = Document(str(template_doc))
    t = doc.tables[0]
    t.rows[2].cells[2].text = "张三"
    t.rows[2].cells[5].text = "女"
    # 故意写到日，兼容 CLI/严格校验返回 1 的预期断言
    t.rows[2].cells[8].text = "2006年9月28日"
    t.rows[3].cells[2].text = "无"
    t.rows[3].cells[5].text = "汉族"
    t.rows[3].cells[8].text = "XX学院2025级"
    t.rows[4].cells[2].text = "1班团支部"
    t.rows[4].cells[8].text = "2025年10月20日"
    t.rows[5].cells[2].text = "无"
    t.rows[6].cells[2].text = "谈话人：李四"
    t.rows[6].cells[8].text = "谈话时间：2025年11月10日"
    t.rows[7].cells[2].text = (
        "受团支部委派，2025年11月10日，我与入团申请人张三同志进行了谈话。"
        "该同志对团的认识明确，入团动机端正，符合申请入团基本条件。\n"
        "谈话人签字：\n2025年11月10日"
    )
    t.rows[9].cells[2].text = "同意张三同志为入团积极分子。\n支部书记签名：  2025年11月15日"
    t.rows[10].cells[2].text = "姓名：李四 联系方式：13800138000 职务：团支书"
    t.rows[11].cells[2].text = "姓名：王五 联系方式：13900139000 职务：辅导员"
    out = tmp_path / "虚拟样本_张三.docx"
    doc.save(str(out))
    return out


@pytest.fixture
def rules_file(project_root: Path) -> Path:
    return project_root / "src" / "document_validator" / "data" / "validation_rules.json"


@pytest.fixture
def strict_validator(rules_file: Path) -> StrictValidator:
    return StrictValidator(rules_file)
