"""deckink: zero-dependency PowerPoint (.pptx) layout, image, and typography linter."""

from __future__ import annotations

__version__ = "0.1.0"

from deckink.errors import CliError, ComError, ConfigError, DeckinkError, PackageError
from deckink.models import (
    ALL_CHECKS,
    ALL_RENDERED_CHECKS,
    ALL_STATIC_CHECKS,
    Finding,
    LintResult,
)

__all__ = [
    "__version__",
    "ALL_CHECKS",
    "ALL_RENDERED_CHECKS",
    "ALL_STATIC_CHECKS",
    "CliError",
    "ComError",
    "ConfigError",
    "DeckinkError",
    "Finding",
    "LintResult",
    "PackageError",
]
