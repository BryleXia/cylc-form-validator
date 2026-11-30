"""标签评测测试。"""

from __future__ import annotations

from pathlib import Path

from document_validator.full_review.evaluate import (
    evaluate_labels,
    load_labels,
    write_evaluation_report,
)


def test_evaluate_counts():
    labels = [
        {"rule_id": "FR-A", "label": "TP", "severity": "hard"},
        {"rule_id": "FR-A", "label": "TP", "severity": "hard"},
        {"rule_id": "FR-A", "label": "FP", "severity": "hard"},
        {"rule_id": "FR-A", "label": "FN", "severity": "hard"},
        {"rule_id": "FR-B", "label": "N/A", "severity": "reminder"},
        {"rule_id": "FR-B", "label": "UNSURE", "severity": "reminder"},
    ]
    result = evaluate_labels(labels)
    assert (result["tp"], result["fp"], result["fn"]) == (2, 1, 1)
    assert abs(result["precision"] - 2 / 3) < 1e-9
    assert abs(result["recall"] - 2 / 3) < 1e-9
    rules = {row["rule_id"]: row for row in result["rules"]}
    assert rules["FR-A"]["tp"] == 2
    assert rules["FR-B"]["n_a"] == 1
    assert rules["FR-B"]["unsure"] == 1


def test_load_csv_and_write_report(tmp_path: Path):
    path = tmp_path / "labels.csv"
    path.write_text(
        "doc_id,rule_id,label,severity\n"
        "d1,FR-A,TP,hard\n"
        "d1,FR-A,FP,hard\n",
        encoding="utf-8-sig",
    )
    labels = load_labels(path)
    assert len(labels) == 2
    result = evaluate_labels(labels)
    out = write_evaluation_report(result, tmp_path / "evaluation.md")
    text = out.read_text(encoding="utf-8")
    assert "FR-A" in text
    assert "Precision" in text
