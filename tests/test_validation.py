"""验证集 manifest 测试。"""

from __future__ import annotations

from pathlib import Path

from document_validator.full_review.validation import build_manifest


def test_manifest_hashes_and_shape(project_root: Path, tmp_path: Path):
    docx = project_root / "examples" / "blank_template.docx"
    out = tmp_path / "manifest.json"
    payload = build_manifest([docx], out)

    assert out.exists()
    assert len(payload["docs"]) == 1
    doc = payload["docs"][0]
    assert len(doc["sha256"]) == 64
    assert doc["rows"] == 31
    assert doc["cols"] == 11
    assert doc["excluded"] is False
