"""发展对象材料全量审查（可复用）。

用法：
    dv-review init --work-dir "C:\\path\\to\\work_dir"
    dv-review inspect-template --template "..."
    dv-review map-template --template "..." --output "..."
    dv-review run --config "C:\\path\\to\\work_dir\\review_config.json"
    dv-review calibrate --config "..."
"""

from document_validator.full_review.checks import (
    BatchResult,
    Issue,
    PersonResult,
    Reviewer,
)
from document_validator.full_review.config import (
    LocalRules,
    ReviewConfig,
    default_config,
    init_config,
)
from document_validator.full_review.roster import RosterEntry, load_roster

__all__ = [
    "BatchResult",
    "Issue",
    "LocalRules",
    "PersonResult",
    "ReviewConfig",
    "Reviewer",
    "RosterEntry",
    "default_config",
    "init_config",
    "load_roster",
]
