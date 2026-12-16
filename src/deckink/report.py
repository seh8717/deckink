"""Deterministic text, JSON, and Markdown report formatters for deckink."""

from __future__ import annotations

import json
from itertools import chain
from typing import Iterable
from typing import Any

from deckink import __version__
from deckink.errors import CliError
from deckink.models import Finding, LintResult


MAX_REPORT_BYTES = 4 * 1024 * 1024


def _bounded(chunks: Iterable[str]) -> str:
    size = 0
    parts = []
    for chunk in chunks:
        size += len(chunk.encode("utf-8"))
        if size > MAX_REPORT_BYTES:
            raise CliError(f"Report byte limit exceeded ({MAX_REPORT_BYTES})")
        parts.append(chunk)
    return "".join(parts)


def format_text(result: LintResult) -> str:
    """Format lint result as concise human-readable text."""
    skipped_str = ", ".join(result.skipped_com_checks) if result.skipped_com_checks else "none"
    lines = [
        (
            f"deckink {__version__} | mode={result.mode} | "
            f"slides={len(result.slides_scanned)}/{result.slides_total} | "
            f"fail={result.fail_count} warn={result.warn_count} info={result.info_count} | "
            f"status={result.status.upper()}"
        ),
        f"skipped_com_checks: {skipped_str}",
    ]
    for f in result.findings:
        lines.append(f"{f.slide}:{f.shape}: [{f.severity}] ({f.check_id}) {f.message}")
    return _bounded(line + "\n" for line in lines)


def build_json_payload(result: LintResult) -> dict[str, Any]:
    """Build deterministic JSON-serializable report structure."""
    return {
        "command": "lint",
        "version": __version__,
        "mode": result.mode,
        "com_available": result.com_available,
        "status": result.status,
        "exit_code": result.exit_code,
        "summary": {
            "deck": result.deck_path,
            "slides_total": result.slides_total,
            "slides_scanned": result.slides_scanned,
            "slides_scanned_count": len(result.slides_scanned),
            "fail_count": result.fail_count,
            "warn_count": result.warn_count,
            "info_count": result.info_count,
            "fail_on_warn": result.fail_on_warn,
            "active_checks": result.active_checks,
            "skipped_com_checks": result.skipped_com_checks,
        },
        "findings": [f.to_dict() for f in result.findings],
    }


def format_json(result: LintResult) -> str:
    """Format lint result as deterministic pretty-printed JSON."""
    encoder = json.JSONEncoder(indent=2, ensure_ascii=True, allow_nan=False)
    return _bounded(chain(encoder.iterencode(build_json_payload(result)), ["\n"]))


def _md_escape(text: str) -> str:
    return text.replace("|", "\\|").replace("\n", " ")


def format_markdown(result: LintResult) -> str:
    """Format lint result as a Markdown summary table and grouped findings."""
    skipped = ", ".join(result.skipped_com_checks) if result.skipped_com_checks else "none"
    lines = [
        "# deckink Lint Report",
        "",
        "| Field | Value |",
        "| --- | --- |",
        f"| Version | `{__version__}` |",
        f"| Mode | `{result.mode}` |",
        f"| COM Available | `{str(result.com_available).lower()}` |",
        f"| Slides Scanned | `{len(result.slides_scanned)} / {result.slides_total}` |",
        f"| Findings | `FAIL: {result.fail_count}, WARN: {result.warn_count}, INFO: {result.info_count}` |",
        f"| Status | **{result.status.upper()}** (exit `{result.exit_code}`) |",
        f"| Skipped COM Checks | `{skipped}` |",
        "",
    ]

    if not result.findings:
        lines.append("## Findings")
        lines.append("")
        lines.append("No findings.")
        return _bounded(line + "\n" for line in lines)

    lines.append("## Findings")
    lines.append("")

    grouped: dict[int, list[Finding]] = {}
    for f in result.findings:
        grouped.setdefault(f.slide, []).append(f)

    for slide_num in sorted(grouped):
        lines.append(f"### Slide {slide_num}")
        lines.append("")
        lines.append("| Severity | Check | Shape | Message |")
        lines.append("| --- | --- | --- | --- |")
        for f in grouped[slide_num]:
            lines.append(
                f"| `{f.severity}` | `{f.check_id}` | {_md_escape(f.shape)} | {_md_escape(f.message)} |"
            )
        lines.append("")

    return _bounded(line + "\n" for line in lines[:-1])


def render_report(result: LintResult, fmt: str) -> str:
    if fmt == "text":
        return format_text(result)
    if fmt == "json":
        return format_json(result)
    if fmt == "markdown":
        return format_markdown(result)
    raise ValueError(f"Unsupported report format: {fmt!r}")
