"""Exception hierarchy for deckink operational and input errors."""

from __future__ import annotations


class DeckinkError(Exception):
    """Base error for operational/input failures that map to exit code 2."""


class CliError(DeckinkError):
    """Invalid CLI arguments, check IDs, or slide selection."""


class ConfigError(DeckinkError):
    """Invalid JSON configuration, unknown keys, or wrong field types."""


class PackageError(DeckinkError):
    """Missing, corrupt, unsafe, or malformed PPTX/OpenXML package."""


class ComError(DeckinkError):
    """PowerPoint COM backend unavailable, failed, timed out, or malformed."""
