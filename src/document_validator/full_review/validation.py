"""验证集清单：hash、表格形状、重复文档、可推断的 active_date。"""

from __future__ import annotations

import hashlib
from datetime import date
from pathlib import Path
from typing import Any, Iterable

from docx import Document

from document_validator.core import parse_date_full
from document_validator.full_review.anchor_map import default_template_map
from document_validator.full_review.sections import locate_sections, parse_signature_info
from document_validator.full_review.tablegrid import select_form_table


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _safe_id(name: str, used: set[str]) -> str:
    base = "".join(ch if ch.isalnum() or ch in "-_" else "-" for ch in name).strip("-") or "doc"
    candidate = base
    idx = 2
    while candidate in used:
        candidate = f"{base}-{idx}"
        idx += 1
    used.add(candidate)
    return candidate


def _infer_branch_date(path: Path) -> tuple[date | None, str]:
    try:
        doc = Document(str(path))
        layout = locate_sections(doc)
        text = layout.branch_resolution_text
        if not text:
            return None, "unknown"
        sig = parse_signature_info(text, "支部书记签名")
        if sig.date:
            return sig.date, "branch_resolution_inferred"
        parsed = parse_date_full(text)
        if parsed:
            return parsed.date(), "branch_resolution_inferred"
    except Exception:  # noqa: BLE001
        pass
    return None, "unknown"


def build_manifest(
    paths: Iterable[str | Path],
    output: str | Path,
) -> dict[str, Any]:
    expanded: list[Path] = []
    for raw in paths:
        path = Path(raw)
        if path.is_dir():
            expanded.extend(
                p for p in sorted(path.rglob("*.docx")) if not p.name.startswith("~$")
            )
        elif path.exists() and path.suffix.lower() == ".docx":
            expanded.append(path)

    used_ids: set[str] = set()
    by_hash: dict[str, str] = {}
    docs: list[dict[str, Any]] = []
    template = default_template_map()
    headers = [alias for spec in template.sections.values() for alias in spec.aliases]

    for path in expanded:
        digest = sha256_file(path)
        doc_id = _safe_id(path.stem, used_ids)
        excluded = path.stat().st_size < 500
        duplicate_of = by_hash.get(digest)
        if duplicate_of:
            excluded = True
        else:
            by_hash[digest] = doc_id

        rows = cols = None
        score = None
        try:
            doc = Document(str(path))
            selection = select_form_table(doc, headers)
            if selection is not None:
                rows = selection.grid.rows
                cols = selection.grid.cols
                score = selection.score
        except Exception:  # noqa: BLE001
            pass

        active_date, active_source = _infer_branch_date(path)
        docs.append(
            {
                "doc_id": doc_id,
                "path": str(path.resolve()),
                "sha256": digest,
                "role": "real",
                "excluded": excluded,
                "source": "manual",
                "pages": None,
                "rows": rows,
                "cols": cols,
                "table_score": score,
                "active_date": active_date.isoformat() if active_date else None,
                "active_date_source": active_source,
                "active_date_confidence": "medium" if active_date else "low",
                "duplicate_of": duplicate_of,
                "notes": "",
            }
        )

    payload = {
        "version": "v1",
        "created_at": date.today().isoformat(),
        "docs": docs,
    }
    target = Path(output)
    target.parent.mkdir(parents=True, exist_ok=True)
    import json

    target.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return payload
