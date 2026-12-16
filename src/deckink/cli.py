"""Command-line interface and lint runner for deckink."""

from __future__ import annotations

import argparse
import math
import os
import tempfile
from pathlib import Path
import sys
from typing import Sequence

from deckink import __version__
from deckink.checks_static import run_static_checks
from deckink.config import LintConfig, load_config_file
from deckink.errors import CliError, ComError, DeckinkError
from deckink.geometry import PlaceholderIndex, load_slide_data
from deckink.limits import Budget, Findings
from deckink.models import (
    ALL_CHECKS,
    ALL_CHECK_SET,
    ALL_RENDERED_CHECKS,
    ALL_STATIC_CHECKS,
    LintResult,
)
from deckink.opc import PptxPackage, file_digest
from deckink.report import render_report


class _DeckinkArgumentParser(argparse.ArgumentParser):
    """ArgumentParser that raises CliError instead of printing raw argparse errors."""

    def error(self, message: str) -> None:  # type: ignore[override]
        raise CliError(message)


def _split_csv_flags(values: list[str] | None) -> list[str]:
    if not values:
        return []
    out: list[str] = []
    for raw in values:
        for item in raw.split(","):
            tok = item.strip()
            if tok:
                out.append(tok)
    return out


def _validate_cli_check_ids(items: list[str], flag_name: str) -> list[str]:
    bad = [c for c in items if c not in ALL_CHECK_SET]
    if bad:
        raise CliError(
            f"Unknown check ID(s) in {flag_name}: {', '.join(sorted(set(bad)))}. "
            f"Valid IDs: {', '.join(ALL_CHECKS)}"
        )
    return list(dict.fromkeys(items))


def parse_slide_selection(spec: str | None, total_slides: int) -> list[int]:
    """Parse a slide selection string like '1,3-5' against total_slides."""
    if total_slides <= 0:
        raise CliError("Deck contains zero slides")
    if spec is None:
        return list(range(1, total_slides + 1))

    tokens = [t.strip() for t in spec.split(",") if t.strip()]
    if not tokens:
        raise CliError("Slide selection '--slides' cannot be empty")

    def bounded_number(digits: str) -> int:
        # Do not feed arbitrary-length decimal strings to int().
        digits = digits.lstrip("0") or "0"
        return total_slides + 1 if len(digits) > len(str(total_slides)) else int(digits)

    selected: set[int] = set()
    for tok in tokens:
        if "-" in tok:
            parts = tok.split("-", 1)
            if not tok.isascii() or not parts[0].isdigit() or not parts[1].isdigit():
                raise CliError(f"Invalid slide range '{tok}' in --slides")
            low, high = (s.lstrip("0") or "0" for s in parts)
            if (len(low), low) > (len(high), high):
                raise CliError(f"Invalid slide range '{tok}' in --slides")
            start = bounded_number(parts[0])
            end = bounded_number(parts[1])
            if start < 1 or end < start:
                raise CliError(f"Invalid slide range '{tok}' in --slides")
            selected.update(range(start, min(end, total_slides) + 1))
        else:
            if not tok.isascii() or not tok.isdigit():
                raise CliError(f"Invalid slide number '{tok}' in --slides")
            n = bounded_number(tok)
            if n < 1:
                raise CliError(f"Invalid slide number '{tok}' in --slides (must be >= 1)")
            if n <= total_slides:
                selected.add(n)

    ordered = sorted(selected)
    if not ordered:
        raise CliError(
            f"Zero slides selected for '--slides {spec}' (deck has {total_slides} slide(s))"
        )
    return ordered


def run_lint(
    deck_path: Path,
    cfg: LintConfig,
    *,
    slides_spec: str | None = None,
) -> LintResult:
    """Execute static XML checks and (when enabled) PowerPoint COM checks."""
    with PptxPackage(deck_path) as pkg:
        digest = file_digest(deck_path) if cfg.mode in ("com", "auto") else None
        slide_w, slide_h, slide_parts, pres_root = pkg.get_presentation_info()
        slides_total = len(slide_parts)
        slides_scanned = parse_slide_selection(slides_spec, slides_total)

        def applicable(check: str) -> bool:
            return cfg.is_check_active(check) and any(
                not cfg.is_slide_exempt(check, n) for n in slides_scanned
            )

        active_static = [c for c in ALL_STATIC_CHECKS if applicable(c)]
        active_rendered = [c for c in ALL_RENDERED_CHECKS if applicable(c)]

        layout_cache: dict[str, PlaceholderIndex] = {}
        master_cache: dict = {}
        budget = Budget()
        slide_models = (
            load_slide_data(pkg, snum, slide_parts[snum - 1], slide_w, slide_h,
                            pres_root, layout_cache, master_cache, budget)
            for snum in slides_scanned
        )
        findings = Findings()
        findings.extend(run_static_checks(slide_models, pkg, cfg, set(active_static), budget))
        if cfg.mode in ("auto", "com"):
            pkg.validate_for_com()

    # Group B (COM) execution - lazy import of Windows COM adapter
    com_available = False
    skipped_com_checks: list[str] = []
    executed_checks: list[str] = list(active_static)

    if cfg.mode == "xml":
        skipped_com_checks = list(active_rendered)
    elif cfg.mode in ("com", "auto"):
        from deckink.checks_rendered import evaluate_rendered_checks
        from deckink.com_adapter import is_com_available, measure_deck_com

        com_available = is_com_available()
        if not com_available:
            if cfg.mode == "com":
                raise ComError("PowerPoint COM mode is unavailable on this platform or PowerPoint is not installed")
            skipped_com_checks = list(active_rendered)
        elif active_rendered:
            rendered = measure_deck_com(deck_path, slides_scanned, timeout_sec=cfg.com.timeout_sec, expected_digest=digest)
            findings.extend(evaluate_rendered_checks(rendered, cfg, set(active_rendered), budget))
            executed_checks.extend(active_rendered)
    else:
        raise CliError(f"Unsupported mode: {cfg.mode!r}")

    if not executed_checks:
        raise CliError("No checks would run. Check --only, --skip, mode and enabled rules.")
    findings.sort(key=lambda f: f.sort_key())
    return LintResult(
        deck_path=str(deck_path),
        mode=cfg.mode,
        com_available=com_available,
        slides_total=slides_total,
        slides_scanned=slides_scanned,
        active_checks=executed_checks,
        skipped_com_checks=skipped_com_checks,
        fail_on_warn=cfg.fail_on_warn,
        findings=findings,
    )


def _build_parser() -> _DeckinkArgumentParser:
    parser = _DeckinkArgumentParser(
        prog="deckink",
        description="Lint .pptx files. COM mode requires Windows and desktop PowerPoint.",
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"deckink {__version__}",
    )

    subparsers = parser.add_subparsers(dest="command")
    lint_p = subparsers.add_parser(
        "lint",
        help="Lint a .pptx deck without modifying it.",
        description=(
            "Lint a .pptx deck. CLI flags --mode, --only, --skip, --fail-on-warn / "
            "--no-fail-on-warn, and --com-timeout replace the corresponding config fields "
            "when explicitly provided."
        ),
    )
    lint_p.add_argument("deck", help="Path to the input .pptx file.")
    lint_p.add_argument(
        "--config",
        dest="config_path",
        default=None,
        help="Path to strict JSON configuration file.",
    )
    lint_p.add_argument(
        "--mode",
        choices=("xml", "com", "auto"),
        default=None,
        help="Execution mode (default: xml). Replaces config.mode when set.",
    )
    lint_p.add_argument(
        "--only",
        action="append",
        default=None,
        help=(
            "Comma-separated or repeated check IDs to run. "
            "Replaces config.only when provided."
        ),
    )
    lint_p.add_argument(
        "--skip",
        action="append",
        default=None,
        help=(
            "Comma-separated or repeated check IDs to skip. "
            "Replaces config.skip when provided."
        ),
    )
    lint_p.add_argument(
        "--slides",
        default=None,
        help="1-based slide selection (e.g. '1,3-5').",
    )
    warn_grp = lint_p.add_mutually_exclusive_group()
    warn_grp.add_argument(
        "--fail-on-warn",
        dest="fail_on_warn",
        action="store_true",
        default=None,
        help="Promote WARN findings to exit code 1 (overrides config.fail_on_warn).",
    )
    warn_grp.add_argument(
        "--no-fail-on-warn",
        dest="fail_on_warn",
        action="store_false",
        default=None,
        help="Do not promote WARN findings to exit code 1 (overrides config.fail_on_warn).",
    )
    lint_p.add_argument(
        "--com-timeout",
        type=float,
        default=None,
        help="PowerPoint COM subprocess timeout in seconds (default: 60). Replaces config.com.timeout_sec.",
    )
    lint_p.add_argument(
        "--format",
        choices=("text", "json", "markdown"),
        default="text",
        help="Output report format (default: text).",
    )
    lint_p.add_argument(
        "--out",
        dest="out_path",
        default=None,
        help="Write report to a UTF-8 file instead of stdout.",
    )
    return parser


def _apply_cli_overrides(cfg: LintConfig, ns: argparse.Namespace) -> LintConfig:
    if ns.mode is not None:
        cfg.mode = ns.mode
    if ns.only is not None:
        items = _split_csv_flags(ns.only)
        if not items:
            raise CliError("--only requires at least one check ID")
        cfg.only = _validate_cli_check_ids(items, "--only")
    if ns.skip is not None:
        items = _split_csv_flags(ns.skip)
        if not items:
            raise CliError("--skip requires at least one check ID")
        cfg.skip = _validate_cli_check_ids(items, "--skip")
    if ns.fail_on_warn is not None:
        cfg.fail_on_warn = ns.fail_on_warn
    if ns.com_timeout is not None:
        if not math.isfinite(ns.com_timeout) or ns.com_timeout <= 0:
            raise CliError("--com-timeout must be a finite number > 0")
        cfg.com.timeout_sec = float(ns.com_timeout)
    return cfg


def _validate_output(inputs: list[Path], out_p: Path) -> None:
    if ":" in str(out_p)[len(out_p.drive):]:
        raise CliError("Output paths cannot contain alternate data streams")
    if not out_p.parent.is_dir():
        raise CliError(f"Output directory does not exist: {out_p.parent}")
    for source in inputs:
        if out_p.resolve() == source.resolve() or (out_p.exists() and source.exists() and out_p.samefile(source)):
            raise CliError("Output path must not refer to an input file")


def _write_report(inputs: list[Path], out_p: Path, rendered: str) -> None:
    # Never truncate an existing path. A late link is replaced, not followed.
    temporary = tempfile.NamedTemporaryFile(dir=out_p.parent, delete=False)
    path = Path(temporary.name)
    try:
        with temporary:
            temporary.write(rendered.encode("utf-8"))
        _validate_output(inputs, out_p)
        os.replace(path, out_p)
    finally:
        path.unlink(missing_ok=True)


def main(argv: Sequence[str] | None = None) -> int:
    """CLI entry point returning exit code 0, 1, or 2."""
    parser = _build_parser()
    try:
        try:
            ns = parser.parse_args(argv)
        except SystemExit as exc:
            code = exc.code if isinstance(exc.code, int) else 0
            return code

        if ns.command is None:
            raise CliError("Missing subcommand. Use 'deckink lint <deck.pptx>' or '--help'.")

        if ns.command != "lint":
            raise CliError(f"Unknown command: {ns.command!r}")

        deck = Path(ns.deck)
        out_p = Path(ns.out_path) if ns.out_path is not None else None
        inputs = [deck]
        cfg = LintConfig()
        if ns.config_path:
            inputs.append(Path(ns.config_path))
            cfg = load_config_file(inputs[-1])
            if cfg.text_patterns.source_file:
                inputs.append(cfg.text_patterns.source_file)
        if out_p is not None:
            _validate_output(inputs, out_p)
        cfg = _apply_cli_overrides(cfg, ns)
        result = run_lint(deck, cfg, slides_spec=ns.slides)
        rendered = render_report(result, ns.format)

        if out_p is not None:
            try:
                _write_report(inputs, out_p, rendered)
            except OSError as exc:
                raise CliError(f"Cannot write output file '{out_p}': {exc}") from exc
        else:
            sys.stdout.write(rendered)

        return result.exit_code
    except DeckinkError as exc:
        sys.stderr.write(f"ERROR: {exc}\n")
        return 2
    except Exception as exc:  # pragma: no cover - safety net against unhandled tracebacks
        sys.stderr.write(f"ERROR: Unexpected internal error: {exc}\n")
        return 2
