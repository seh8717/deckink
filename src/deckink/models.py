"""Core data models and stable check identifiers for deckink."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any
from itertools import islice

VALID_SEVERITIES: tuple[str, ...] = ("FAIL", "WARN", "INFO")
SEVERITY_ORDER: dict[str, int] = {"FAIL": 0, "WARN": 1, "INFO": 2}
VALID_MODES: tuple[str, ...] = ("xml", "com", "auto")

ALL_STATIC_CHECKS: tuple[str, ...] = (
    "canvas-bounds",
    "safe-margins",
    "keepout-zones",
    "shape-overlap",
    "image-aspect",
    "image-dpi",
    "image-border",
    "font-size",
    "font-family",
    "text-patterns",
    "comments-notes",
    "table-style",
)

ALL_RENDERED_CHECKS: tuple[str, ...] = (
    "rendered-bounds",
    "rendered-overflow",
    "rendered-text-overlap",
    "orphan-wrap",
    "unit-split",
    "table-bottom-align",
)

ALL_CHECKS: tuple[str, ...] = ALL_STATIC_CHECKS + ALL_RENDERED_CHECKS
STATIC_CHECK_SET: frozenset[str] = frozenset(ALL_STATIC_CHECKS)
RENDERED_CHECK_SET: frozenset[str] = frozenset(ALL_RENDERED_CHECKS)
ALL_CHECK_SET: frozenset[str] = frozenset(ALL_CHECKS)


def display(text: str, size: int = 96) -> str:
    return text if len(text) <= size else text[:size - 3] + "..."


def _detail(value: Any) -> Any:
    if isinstance(value, str):
        return display(value)
    if isinstance(value, list):
        return [_detail(v) for v in value[:31 if len(value) > 32 else 32]] + (["..."] if len(value) > 32 else [])
    if isinstance(value, dict):
        return {display(k): _detail(v) for k, v in islice(value.items(), 32)}
    return value


@dataclass(frozen=True)
class Finding:
    """Single deterministic lint finding."""

    check_id: str
    severity: str
    slide: int
    shape: str
    message: str
    shape_id: str | None = None
    details: dict[str, Any] = field(default_factory=dict)

    def __post_init__(self) -> None:
        object.__setattr__(self, "shape", display(self.shape, 200))
        object.__setattr__(self, "message", display(self.message, 384))
        if self.shape_id:
            object.__setattr__(self, "shape_id", display(self.shape_id))
        if self.details:
            object.__setattr__(self, "details", _detail(self.details))

    def sort_key(self) -> tuple[int, int, str, str, str, str]:
        return (
            self.slide,
            SEVERITY_ORDER.get(self.severity, 99),
            self.check_id,
            self.shape,
            self.shape_id or "",
            self.message,
        )

    def to_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {
            "check_id": self.check_id,
            "severity": self.severity,
            "slide": self.slide,
            "shape": self.shape,
            "shape_id": self.shape_id,
            "message": self.message,
        }
        if self.details:
            payload["details"] = self.details
        return payload


@dataclass
class LintResult:
    """Complete result of a deckink lint run."""

    deck_path: str
    mode: str
    com_available: bool
    slides_total: int
    slides_scanned: list[int]
    active_checks: list[str]
    skipped_com_checks: list[str]
    fail_on_warn: bool
    findings: list[Finding]

    @property
    def fail_count(self) -> int:
        return sum(1 for f in self.findings if f.severity == "FAIL")

    @property
    def warn_count(self) -> int:
        return sum(1 for f in self.findings if f.severity == "WARN")

    @property
    def info_count(self) -> int:
        return sum(1 for f in self.findings if f.severity == "INFO")

    @property
    def exit_code(self) -> int:
        if self.fail_count > 0:
            return 1
        if self.fail_on_warn and self.warn_count > 0:
            return 1
        return 0

    @property
    def status(self) -> str:
        return "fail" if self.exit_code == 1 else "pass"
