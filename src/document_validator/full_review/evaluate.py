"""标签评测：按 rule_id 计算 TP/FP/FN、precision/recall/F1。

当前版本先支持 CSV/JSONL 标签表；predictions/manifest 匹配后续再加。
"""

from __future__ import annotations

import csv
import json
import math
from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable


@dataclass
class RuleMetric:
    rule_id: str
    tp: int = 0
    fp: int = 0
    fn: int = 0
    n_a: int = 0
    unsure: int = 0

    @property
    def precision(self) -> float | None:
        denom = self.tp + self.fp
        return self.tp / denom if denom else None

    @property
    def recall(self) -> float | None:
        denom = self.tp + self.fn
        return self.tp / denom if denom else None

    @property
    def f1(self) -> float | None:
        p, r = self.precision, self.recall
        if p is None or r is None or (p + r) == 0:
            return None
        return 2 * p * r / (p + r)


def wilson_lower(successes: int, total: int, z: float = 1.96) -> float | None:
    """Wilson 95% 下限；total=0 返回 None。"""
    if total <= 0:
        return None
    phat = successes / total
    denom = 1 + z * z / total
    centre = phat + z * z / (2 * total)
    margin = z * math.sqrt((phat * (1 - phat) + z * z / (4 * total)) / total)
    return max(0.0, (centre - margin) / denom)


def load_labels(path: str | Path) -> list[dict[str, Any]]:
    path = Path(path)
    if path.suffix.lower() == ".jsonl":
        return [
            json.loads(line)
            for line in path.read_text(encoding="utf-8-sig").splitlines()
            if line.strip()
        ]
    with open(path, encoding="utf-8-sig", newline="") as handle:
        return list(csv.DictReader(handle))


def evaluate_labels(labels: Iterable[dict[str, Any]]) -> dict[str, Any]:
    metrics: dict[str, RuleMetric] = defaultdict(lambda: RuleMetric(""))
    by_severity: Counter[tuple[str, str]] = Counter()
    total = 0
    for row in labels:
        rule_id = str(row.get("rule_id") or "FR-UNCLASSIFIED")
        metric = metrics[rule_id]
        metric.rule_id = rule_id
        label = str(row.get("label") or "").strip().upper()
        total += 1
        if label == "TP":
            metric.tp += 1
        elif label == "FP":
            metric.fp += 1
        elif label == "FN":
            metric.fn += 1
        elif label in ("N/A", "NA"):
            metric.n_a += 1
        else:
            metric.unsure += 1
        if label in ("TP", "FP", "FN"):
            by_severity[(str(row.get("severity") or ""), label)] += 1

    rows = []
    tp = fp = fn = 0
    for metric in sorted(metrics.values(), key=lambda m: m.rule_id):
        tp += metric.tp
        fp += metric.fp
        fn += metric.fn
        rows.append(metric)
    precision = tp / (tp + fp) if tp + fp else None
    recall = tp / (tp + fn) if tp + fn else None
    return {
        "total_labels": total,
        "tp": tp,
        "fp": fp,
        "fn": fn,
        "precision": precision,
        "precision_ci_low": wilson_lower(tp, tp + fp),
        "recall": recall,
        "recall_ci_low": wilson_lower(tp, tp + fn),
        "f1": (2 * precision * recall / (precision + recall))
        if precision is not None and recall is not None and (precision + recall)
        else None,
        "rules": [m.__dict__ for m in rows],
        "by_severity": [{"severity": s, "label": l, "count": c} for (s, l), c in sorted(by_severity.items())],
    }


def write_evaluation_report(result: dict[str, Any], path: str | Path) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    lines = [
        "# 标签评测报告",
        "",
        f"- 标签总数：{result['total_labels']}",
        f"- TP / FP / FN：{result['tp']} / {result['fp']} / {result['fn']}",
        f"- Precision：{_fmt(result['precision'])}（Wilson 下限 {_fmt(result['precision_ci_low'])}）",
        f"- Recall：{_fmt(result['recall'])}（Wilson 下限 {_fmt(result['recall_ci_low'])}）",
        f"- F1：{_fmt(result['f1'])}",
        "",
        "> 只统计 TP/FP/FN；N/A/UNSURE 不计入。Recall 只代表已标注集合，不代表全量漏检。",
        "",
        "## 按规则",
        "",
        "| rule_id | TP | FP | FN | N/A | UNSURE | Precision | Recall | F1 |",
        "|---|---:|---:|---:|---:|---:|---:|---:|---:|",
    ]
    for row in result["rules"]:
        p = row["tp"] / (row["tp"] + row["fp"]) if row["tp"] + row["fp"] else None
        r = row["tp"] / (row["tp"] + row["fn"]) if row["tp"] + row["fn"] else None
        f1 = (2 * p * r / (p + r)) if p is not None and r is not None and (p + r) else None
        lines.append(
            f"| {row['rule_id']} | {row['tp']} | {row['fp']} | {row['fn']} | "
            f"{row['n_a']} | {row['unsure']} | {_fmt(p)} | {_fmt(r)} | {_fmt(f1)} |"
        )
    lines += ["", "## 按严重度/标签", "", "| severity | label | count |", "|---|---|---:|"]
    for row in result["by_severity"]:
        lines.append(f"| {row['severity']} | {row['label']} | {row['count']} |")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return path


def _fmt(value: float | None) -> str:
    return "—" if value is None else f"{value:.3f}"
