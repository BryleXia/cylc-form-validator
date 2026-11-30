"""入团积极分子考察表批量验证工具。"""

from document_validator.validators import DocumentValidator, StrictValidator
from document_validator.rules import load_rules, RuleSet, FieldRule

__all__ = [
    "DocumentValidator",
    "StrictValidator",
    "load_rules",
    "RuleSet",
    "FieldRule",
]

__version__ = "2.3.0"
