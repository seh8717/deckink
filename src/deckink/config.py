"""Strict JSON configuration schema, validation, and CLI override handling."""

from __future__ import annotations

from dataclasses import dataclass, field
import json
import math
from pathlib import Path
import re
from typing import Any

from deckink.errors import ConfigError
from deckink.models import ALL_CHECK_SET, VALID_MODES, VALID_SEVERITIES

DEFAULT_UNITS: tuple[str, ...] = (
    "s",
    "ms",
    "us",
    "ns",
    "V",
    "A",
    "W",
    "Hz",
    "kHz",
    "MHz",
    "%",
    "deg",
    "pt",
    "B",
    "KB",
    "MB",
    "GB",
    "rpm",
    "rad",
)

TOP_LEVEL_KEYS: frozenset[str] = frozenset(
    {
        "mode",
        "only",
        "skip",
        "fail_on_warn",
        "slide_exemptions",
        "canvas",
        "margins",
        "keepout_zones",
        "overlap",
        "images",
        "typography",
        "text_patterns",
        "comments_notes",
        "tables",
        "com",
    }
)

_HEX_COLOR_RE = re.compile(r"^#?[0-9A-Fa-f]{6}$")


def _check_unknown_keys(obj: dict[str, Any], allowed: frozenset[str], ctx: str) -> None:
    unknown = sorted(set(obj.keys()) - allowed)
    if unknown:
        raise ConfigError(f"Unknown key(s) in {ctx}: {', '.join(unknown)}")


def _as_dict(val: Any, ctx: str) -> dict[str, Any]:
    if not isinstance(val, dict):
        raise ConfigError(f"'{ctx}' must be a JSON object")
    return val


def _as_bool(val: Any, ctx: str) -> bool:
    if not isinstance(val, bool):
        raise ConfigError(f"'{ctx}' must be a boolean")
    return val


def _as_number(
    val: Any, ctx: str, *, min_val: float | None = None, strictly_positive: bool = False
) -> float:
    if isinstance(val, bool) or not isinstance(val, (int, float)):
        raise ConfigError(f"'{ctx}' must be a number")
    num = float(val)
    if not math.isfinite(num):
        raise ConfigError(f"'{ctx}' must be a finite number")
    if strictly_positive and num <= 0:
        raise ConfigError(f"'{ctx}' must be > 0")
    if min_val is not None and num < min_val:
        raise ConfigError(f"'{ctx}' must be >= {min_val}")
    return num


def _as_int(val: Any, ctx: str, *, min_val: int | None = None) -> int:
    if isinstance(val, bool) or not isinstance(val, int):
        raise ConfigError(f"'{ctx}' must be an integer")
    if min_val is not None and val < min_val:
        raise ConfigError(f"'{ctx}' must be >= {min_val}")
    return val


def _as_str(val: Any, ctx: str, *, non_empty: bool = False) -> str:
    if not isinstance(val, str):
        raise ConfigError(f"'{ctx}' must be a string")
    if non_empty and not val.strip():
        raise ConfigError(f"'{ctx}' must be a non-empty string")
    return val


def _as_str_list(val: Any, ctx: str, *, non_empty_items: bool = False) -> list[str]:
    if not isinstance(val, list):
        raise ConfigError(f"'{ctx}' must be a list of strings")
    out: list[str] = []
    for idx, item in enumerate(val):
        out.append(_as_str(item, f"{ctx}[{idx}]", non_empty=non_empty_items))
    return out


def _as_pos_int_list(val: Any, ctx: str) -> list[int]:
    if not isinstance(val, list):
        raise ConfigError(f"'{ctx}' must be a list of positive integers")
    out: list[int] = []
    for idx, item in enumerate(val):
        out.append(_as_int(item, f"{ctx}[{idx}]", min_val=1))
    return out


def _as_severity(val: Any, ctx: str) -> str:
    s = _as_str(val, ctx)
    if s not in VALID_SEVERITIES:
        raise ConfigError(f"'{ctx}' must be one of {', '.join(VALID_SEVERITIES)}, got {s!r}")
    return s


def _validate_check_ids(items: list[str], ctx: str) -> list[str]:
    bad = [c for c in items if c not in ALL_CHECK_SET]
    if bad:
        raise ConfigError(
            f"Unknown check ID(s) in '{ctx}': {', '.join(sorted(set(bad)))}"
        )
    return list(dict.fromkeys(items))


@dataclass
class CanvasConfig:
    enabled: bool = True
    severity: str = "FAIL"
    tolerance_pt: float = 1.0
    ignore_shapes: list[str] = field(default_factory=list)
    off_slide_as_info: bool = True


@dataclass
class MarginsConfig:
    enabled: bool = False
    severity: str = "FAIL"
    left: float | None = None
    top: float | None = None
    right: float | None = None
    bottom: float | None = None
    tolerance_pt: float = 1.0
    ignore_shapes: list[str] = field(default_factory=list)
    ignore_placeholders: list[str] = field(default_factory=list)


@dataclass(frozen=True)
class KeepoutZone:
    name: str
    left: float
    top: float
    right: float
    bottom: float
    ignore_shapes: tuple[str, ...] = ()
    ignore_roles: tuple[str, ...] = ()


@dataclass
class KeepoutZonesConfig:
    enabled: bool = False
    severity: str = "FAIL"
    tolerance_pt: float = 0.0
    ignore_shapes: list[str] = field(default_factory=list)
    ignore_roles: list[str] = field(default_factory=list)
    zones: list[KeepoutZone] = field(default_factory=list)


@dataclass
class OverlapConfig:
    enabled: bool = True
    severity: str = "WARN"
    mode: str = "text_partial"  # "text_partial" | "all"
    min_overlap_pt: float = 2.0
    ignore_shapes: list[str] = field(default_factory=list)
    exclude_background_frames: bool = True
    background_area_ratio: float = 0.70
    exclude_image_overlays: bool = True


@dataclass
class ImagesConfig:
    aspect_enabled: bool = True
    aspect_severity: str = "FAIL"
    max_distortion: float = 0.02
    dpi_enabled: bool = True
    dpi_severity: str = "WARN"
    min_dpi: float = 110.0
    border_enabled: bool = False
    border_severity: str = "WARN"
    border_mode: str = "require"  # "require" | "forbid"
    min_border_pt: float | None = None
    max_border_pt: float | None = None
    ignore_shapes: list[str] = field(default_factory=list)


@dataclass
class TypographyConfig:
    size_enabled: bool = True
    size_severity: str = "FAIL"
    min_font_pt: float = 8.0
    family_enabled: bool = False
    family_severity: str = "FAIL"
    allowed_fonts: list[str] = field(default_factory=list)
    monospace_fonts: list[str] = field(default_factory=list)
    math_fonts: list[str] = field(default_factory=list)
    ignore_shapes: list[str] = field(default_factory=list)
    ignore_placeholders: list[str] = field(default_factory=list)


@dataclass(frozen=True)
class PatternRule:
    pattern: str
    is_regex: bool = False
    case_sensitive: bool = True
    message: str | None = None
    compiled: re.Pattern[str] | None = None


@dataclass
class TextPatternsConfig:
    source_file: Path | None = None
    enabled: bool = False
    severity: str = "FAIL"
    deny_patterns: list[PatternRule] = field(default_factory=list)
    exempt_titles: bool = False
    exempt_slides: list[int] = field(default_factory=list)
    ignore_shapes: list[str] = field(default_factory=list)


@dataclass
class CommentsNotesConfig:
    comments_enabled: bool = True
    comments_severity: str = "WARN"
    notes_enabled: bool = False
    notes_severity: str = "WARN"


@dataclass
class TablesConfig:
    style_enabled: bool = False
    style_severity: str = "WARN"
    header_fill: str | None = None
    require_consistent_header_fill: bool = True
    bottom_align_enabled: bool = False
    bottom_align_severity: str = "WARN"
    bottom_align_tolerance_pt: float = 3.0
    bottom_align_target_pt: float | None = None


@dataclass
class ComConfig:
    timeout_sec: float = 60.0
    rendered_bounds_enabled: bool = True
    rendered_bounds_severity: str = "FAIL"
    rendered_bounds_tolerance_pt: float = 1.0
    rendered_overflow_enabled: bool = True
    rendered_overflow_severity: str = "FAIL"
    rendered_overflow_tolerance_pt: float = 1.0
    rendered_text_overlap_enabled: bool = True
    rendered_text_overlap_severity: str = "FAIL"
    rendered_text_overlap_min_pt: float = 2.0
    orphan_wrap_enabled: bool = True
    orphan_wrap_severity: str = "WARN"
    orphan_max_tail_chars: int = 12
    orphan_ignore_phrases: list[str] = field(default_factory=list)
    unit_split_enabled: bool = True
    unit_split_severity: str = "WARN"
    units: list[str] = field(default_factory=lambda: list(DEFAULT_UNITS))


@dataclass
class LintConfig:
    mode: str = "xml"
    only: list[str] = field(default_factory=list)
    skip: list[str] = field(default_factory=list)
    fail_on_warn: bool = False
    slide_exemptions: dict[str, set[int]] = field(default_factory=dict)
    canvas: CanvasConfig = field(default_factory=CanvasConfig)
    margins: MarginsConfig = field(default_factory=MarginsConfig)
    keepout_zones: KeepoutZonesConfig = field(default_factory=KeepoutZonesConfig)
    overlap: OverlapConfig = field(default_factory=OverlapConfig)
    images: ImagesConfig = field(default_factory=ImagesConfig)
    typography: TypographyConfig = field(default_factory=TypographyConfig)
    text_patterns: TextPatternsConfig = field(default_factory=TextPatternsConfig)
    comments_notes: CommentsNotesConfig = field(default_factory=CommentsNotesConfig)
    tables: TablesConfig = field(default_factory=TablesConfig)
    com: ComConfig = field(default_factory=ComConfig)
    config_dir: Path | None = None

    def is_slide_exempt(self, check_id: str, slide_num: int) -> bool:
        if slide_num in self.slide_exemptions.get("*", set()):
            return True
        if check_id == "text-patterns" and slide_num in self.text_patterns.exempt_slides:
            return True
        return slide_num in self.slide_exemptions.get(check_id, set())

    def is_check_active(self, check_id: str) -> bool:
        if self.only and check_id not in self.only:
            return False
        if check_id in self.skip:
            return False
        return self._check_default_enabled(check_id)

    def _check_default_enabled(self, check_id: str) -> bool:
        mapping = {
            "canvas-bounds": self.canvas.enabled,
            "safe-margins": self.margins.enabled,
            "keepout-zones": self.keepout_zones.enabled,
            "shape-overlap": self.overlap.enabled,
            "image-aspect": self.images.aspect_enabled,
            "image-dpi": self.images.dpi_enabled,
            "image-border": self.images.border_enabled,
            "font-size": self.typography.size_enabled,
            "font-family": self.typography.family_enabled,
            "text-patterns": self.text_patterns.enabled,
            "comments-notes": self.comments_notes.comments_enabled or self.comments_notes.notes_enabled,
            "table-style": self.tables.style_enabled,
            "rendered-bounds": self.com.rendered_bounds_enabled,
            "rendered-overflow": self.com.rendered_overflow_enabled,
            "rendered-text-overlap": self.com.rendered_text_overlap_enabled,
            "orphan-wrap": self.com.orphan_wrap_enabled,
            "unit-split": self.com.unit_split_enabled,
            "table-bottom-align": self.tables.bottom_align_enabled,
        }
        return mapping.get(check_id, False)


def _compile_pattern_rule(
    raw: Any, ctx: str, *, default_regex: bool = False, default_case_sensitive: bool = True
) -> PatternRule:
    if isinstance(raw, str):
        if not raw:
            raise ConfigError(f"'{ctx}' must be a non-empty pattern string")
        pat = raw
        is_regex = default_regex
        case_sensitive = default_case_sensitive
        message = None
    elif isinstance(raw, dict):
        _check_unknown_keys(
            raw, frozenset({"pattern", "regex", "case_sensitive", "message"}), ctx
        )
        if "pattern" not in raw:
            raise ConfigError(f"'{ctx}' is missing required key 'pattern'")
        pat = _as_str(raw["pattern"], f"{ctx}.pattern", non_empty=True)
        is_regex = _as_bool(raw["regex"], f"{ctx}.regex") if "regex" in raw else default_regex
        case_sensitive = (
            _as_bool(raw["case_sensitive"], f"{ctx}.case_sensitive")
            if "case_sensitive" in raw
            else default_case_sensitive
        )
        message = _as_str(raw["message"], f"{ctx}.message", non_empty=True) if "message" in raw else None
    else:
        raise ConfigError(f"'{ctx}' must be a string or pattern object")

    compiled: re.Pattern[str] | None = None
    if is_regex:
        flags = 0 if case_sensitive else re.IGNORECASE
        try:
            compiled = re.compile(pat, flags)
        except re.error as exc:
            raise ConfigError(f"Invalid regex in '{ctx}': {exc}") from exc
    return PatternRule(
        pattern=pat,
        is_regex=is_regex,
        case_sensitive=case_sensitive,
        message=message,
        compiled=compiled,
    )


def _parse_canvas(raw: dict[str, Any]) -> CanvasConfig:
    _check_unknown_keys(
        raw,
        frozenset({"enabled", "severity", "tolerance_pt", "ignore_shapes", "off_slide_as_info"}),
        "canvas",
    )
    cfg = CanvasConfig()
    if "enabled" in raw:
        cfg.enabled = _as_bool(raw["enabled"], "canvas.enabled")
    if "severity" in raw:
        cfg.severity = _as_severity(raw["severity"], "canvas.severity")
    if "tolerance_pt" in raw:
        cfg.tolerance_pt = _as_number(raw["tolerance_pt"], "canvas.tolerance_pt", min_val=0.0)
    if "ignore_shapes" in raw:
        cfg.ignore_shapes = _as_str_list(raw["ignore_shapes"], "canvas.ignore_shapes", non_empty_items=True)
    if "off_slide_as_info" in raw:
        cfg.off_slide_as_info = _as_bool(raw["off_slide_as_info"], "canvas.off_slide_as_info")
    return cfg


def _parse_margins(raw: dict[str, Any]) -> MarginsConfig:
    _check_unknown_keys(
        raw,
        frozenset(
            {
                "enabled",
                "severity",
                "left",
                "top",
                "right",
                "bottom",
                "tolerance_pt",
                "ignore_shapes",
                "ignore_placeholders",
            }
        ),
        "margins",
    )
    cfg = MarginsConfig()
    any_margin = False
    for side in ("left", "top", "right", "bottom"):
        if side in raw and raw[side] is not None:
            setattr(cfg, side, _as_number(raw[side], f"margins.{side}", min_val=0.0))
            any_margin = True
    if "enabled" in raw:
        cfg.enabled = _as_bool(raw["enabled"], "margins.enabled")
    else:
        cfg.enabled = any_margin
    if "severity" in raw:
        cfg.severity = _as_severity(raw["severity"], "margins.severity")
    if "tolerance_pt" in raw:
        cfg.tolerance_pt = _as_number(raw["tolerance_pt"], "margins.tolerance_pt", min_val=0.0)
    if "ignore_shapes" in raw:
        cfg.ignore_shapes = _as_str_list(raw["ignore_shapes"], "margins.ignore_shapes", non_empty_items=True)
    if "ignore_placeholders" in raw:
        cfg.ignore_placeholders = _as_str_list(
            raw["ignore_placeholders"], "margins.ignore_placeholders", non_empty_items=True
        )
    return cfg


def _parse_keepout_zones(raw: dict[str, Any]) -> KeepoutZonesConfig:
    _check_unknown_keys(
        raw,
        frozenset({"enabled", "severity", "tolerance_pt", "ignore_shapes", "ignore_roles", "zones"}),
        "keepout_zones",
    )
    cfg = KeepoutZonesConfig()
    if "severity" in raw:
        cfg.severity = _as_severity(raw["severity"], "keepout_zones.severity")
    if "tolerance_pt" in raw:
        cfg.tolerance_pt = _as_number(raw["tolerance_pt"], "keepout_zones.tolerance_pt", min_val=0.0)
    if "ignore_shapes" in raw:
        cfg.ignore_shapes = _as_str_list(
            raw["ignore_shapes"], "keepout_zones.ignore_shapes", non_empty_items=True
        )
    if "ignore_roles" in raw:
        cfg.ignore_roles = _as_str_list(
            raw["ignore_roles"], "keepout_zones.ignore_roles", non_empty_items=True
        )
    if "zones" in raw:
        if not isinstance(raw["zones"], list):
            raise ConfigError("'keepout_zones.zones' must be a list")
        for idx, z in enumerate(raw["zones"]):
            zctx = f"keepout_zones.zones[{idx}]"
            zobj = _as_dict(z, zctx)
            _check_unknown_keys(
                zobj,
                frozenset({"name", "left", "top", "right", "bottom", "ignore_shapes", "ignore_roles"}),
                zctx,
            )
            for req in ("name", "left", "top", "right", "bottom"):
                if req not in zobj:
                    raise ConfigError(f"'{zctx}' is missing required key '{req}'")
            name = _as_str(zobj["name"], f"{zctx}.name", non_empty=True)
            left = _as_number(zobj["left"], f"{zctx}.left")
            top = _as_number(zobj["top"], f"{zctx}.top")
            right = _as_number(zobj["right"], f"{zctx}.right")
            bottom = _as_number(zobj["bottom"], f"{zctx}.bottom")
            if right <= left or bottom <= top:
                raise ConfigError(f"'{zctx}' must satisfy left < right and top < bottom")
            z_ignore_shapes = (
                tuple(_as_str_list(zobj["ignore_shapes"], f"{zctx}.ignore_shapes", non_empty_items=True))
                if "ignore_shapes" in zobj
                else ()
            )
            z_ignore_roles = (
                tuple(_as_str_list(zobj["ignore_roles"], f"{zctx}.ignore_roles", non_empty_items=True))
                if "ignore_roles" in zobj
                else ()
            )
            cfg.zones.append(
                KeepoutZone(
                    name=name,
                    left=left,
                    top=top,
                    right=right,
                    bottom=bottom,
                    ignore_shapes=z_ignore_shapes,
                    ignore_roles=z_ignore_roles,
                )
            )
    if "enabled" in raw:
        cfg.enabled = _as_bool(raw["enabled"], "keepout_zones.enabled")
    else:
        cfg.enabled = len(cfg.zones) > 0
    return cfg


def _parse_overlap(raw: dict[str, Any]) -> OverlapConfig:
    _check_unknown_keys(
        raw,
        frozenset(
            {
                "enabled",
                "severity",
                "mode",
                "min_overlap_pt",
                "ignore_shapes",
                "exclude_background_frames",
                "background_area_ratio",
                "exclude_image_overlays",
            }
        ),
        "overlap",
    )
    cfg = OverlapConfig()
    if "enabled" in raw:
        cfg.enabled = _as_bool(raw["enabled"], "overlap.enabled")
    if "severity" in raw:
        cfg.severity = _as_severity(raw["severity"], "overlap.severity")
    if "mode" in raw:
        mode = _as_str(raw["mode"], "overlap.mode")
        if mode not in ("text_partial", "all"):
            raise ConfigError("'overlap.mode' must be 'text_partial' or 'all'")
        cfg.mode = mode
    if "min_overlap_pt" in raw:
        cfg.min_overlap_pt = _as_number(raw["min_overlap_pt"], "overlap.min_overlap_pt", min_val=0.0)
    if "ignore_shapes" in raw:
        cfg.ignore_shapes = _as_str_list(raw["ignore_shapes"], "overlap.ignore_shapes", non_empty_items=True)
    if "exclude_background_frames" in raw:
        cfg.exclude_background_frames = _as_bool(
            raw["exclude_background_frames"], "overlap.exclude_background_frames"
        )
    if "background_area_ratio" in raw:
        val = _as_number(raw["background_area_ratio"], "overlap.background_area_ratio", strictly_positive=True)
        if val > 1.0:
            raise ConfigError("'overlap.background_area_ratio' must be <= 1.0")
        cfg.background_area_ratio = val
    if "exclude_image_overlays" in raw:
        cfg.exclude_image_overlays = _as_bool(
            raw["exclude_image_overlays"], "overlap.exclude_image_overlays"
        )
    return cfg


def _parse_images(raw: dict[str, Any]) -> ImagesConfig:
    _check_unknown_keys(
        raw,
        frozenset(
            {
                "aspect_enabled",
                "aspect_severity",
                "max_distortion",
                "dpi_enabled",
                "dpi_severity",
                "min_dpi",
                "border_enabled",
                "border_severity",
                "border_mode",
                "min_border_pt",
                "max_border_pt",
                "ignore_shapes",
            }
        ),
        "images",
    )
    cfg = ImagesConfig()
    if "aspect_enabled" in raw:
        cfg.aspect_enabled = _as_bool(raw["aspect_enabled"], "images.aspect_enabled")
    if "aspect_severity" in raw:
        cfg.aspect_severity = _as_severity(raw["aspect_severity"], "images.aspect_severity")
    if "max_distortion" in raw:
        cfg.max_distortion = _as_number(raw["max_distortion"], "images.max_distortion", min_val=0.0)
    if "dpi_enabled" in raw:
        cfg.dpi_enabled = _as_bool(raw["dpi_enabled"], "images.dpi_enabled")
    if "dpi_severity" in raw:
        cfg.dpi_severity = _as_severity(raw["dpi_severity"], "images.dpi_severity")
    if "min_dpi" in raw:
        cfg.min_dpi = _as_number(raw["min_dpi"], "images.min_dpi", strictly_positive=True)

    border_touched = False
    if "border_mode" in raw:
        mode = _as_str(raw["border_mode"], "images.border_mode")
        if mode not in ("require", "forbid"):
            raise ConfigError("'images.border_mode' must be 'require' or 'forbid'")
        cfg.border_mode = mode
        border_touched = True
    if "min_border_pt" in raw and raw["min_border_pt"] is not None:
        cfg.min_border_pt = _as_number(raw["min_border_pt"], "images.min_border_pt", min_val=0.0)
        border_touched = True
    if "max_border_pt" in raw and raw["max_border_pt"] is not None:
        cfg.max_border_pt = _as_number(raw["max_border_pt"], "images.max_border_pt", min_val=0.0)
        border_touched = True
    if (
        cfg.min_border_pt is not None
        and cfg.max_border_pt is not None
        and cfg.min_border_pt > cfg.max_border_pt
    ):
        raise ConfigError("'images.min_border_pt' must be <= 'images.max_border_pt'")
    if "border_severity" in raw:
        cfg.border_severity = _as_severity(raw["border_severity"], "images.border_severity")
    if "border_enabled" in raw:
        cfg.border_enabled = _as_bool(raw["border_enabled"], "images.border_enabled")
    elif border_touched:
        cfg.border_enabled = True
    if "ignore_shapes" in raw:
        cfg.ignore_shapes = _as_str_list(raw["ignore_shapes"], "images.ignore_shapes", non_empty_items=True)
    return cfg


def _parse_typography(raw: dict[str, Any]) -> TypographyConfig:
    _check_unknown_keys(
        raw,
        frozenset(
            {
                "size_enabled",
                "size_severity",
                "min_font_pt",
                "family_enabled",
                "family_severity",
                "allowed_fonts",
                "monospace_fonts",
                "math_fonts",
                "ignore_shapes",
                "ignore_placeholders",
            }
        ),
        "typography",
    )
    cfg = TypographyConfig()
    if "size_enabled" in raw:
        cfg.size_enabled = _as_bool(raw["size_enabled"], "typography.size_enabled")
    if "size_severity" in raw:
        cfg.size_severity = _as_severity(raw["size_severity"], "typography.size_severity")
    if "min_font_pt" in raw:
        cfg.min_font_pt = _as_number(raw["min_font_pt"], "typography.min_font_pt", strictly_positive=True)
    if "family_severity" in raw:
        cfg.family_severity = _as_severity(raw["family_severity"], "typography.family_severity")
    if "allowed_fonts" in raw:
        cfg.allowed_fonts = _as_str_list(raw["allowed_fonts"], "typography.allowed_fonts", non_empty_items=True)
    if "monospace_fonts" in raw:
        cfg.monospace_fonts = _as_str_list(
            raw["monospace_fonts"], "typography.monospace_fonts", non_empty_items=True
        )
    if "math_fonts" in raw:
        cfg.math_fonts = _as_str_list(raw["math_fonts"], "typography.math_fonts", non_empty_items=True)
    if "family_enabled" in raw:
        cfg.family_enabled = _as_bool(raw["family_enabled"], "typography.family_enabled")
    else:
        cfg.family_enabled = len(cfg.allowed_fonts) > 0
    if "ignore_shapes" in raw:
        cfg.ignore_shapes = _as_str_list(
            raw["ignore_shapes"], "typography.ignore_shapes", non_empty_items=True
        )
    if "ignore_placeholders" in raw:
        cfg.ignore_placeholders = _as_str_list(
            raw["ignore_placeholders"], "typography.ignore_placeholders", non_empty_items=True
        )
    return cfg


def _parse_text_patterns(raw: dict[str, Any], config_dir: Path | None) -> TextPatternsConfig:
    _check_unknown_keys(
        raw,
        frozenset(
            {
                "enabled",
                "severity",
                "deny_patterns",
                "deny_patterns_file",
                "regex",
                "case_sensitive",
                "exempt_titles",
                "exempt_slides",
                "ignore_shapes",
            }
        ),
        "text_patterns",
    )
    cfg = TextPatternsConfig()
    default_regex = _as_bool(raw["regex"], "text_patterns.regex") if "regex" in raw else False
    default_cs = (
        _as_bool(raw["case_sensitive"], "text_patterns.case_sensitive")
        if "case_sensitive" in raw
        else True
    )
    if "severity" in raw:
        cfg.severity = _as_severity(raw["severity"], "text_patterns.severity")
    if "exempt_titles" in raw:
        cfg.exempt_titles = _as_bool(raw["exempt_titles"], "text_patterns.exempt_titles")
    if "exempt_slides" in raw:
        cfg.exempt_slides = _as_pos_int_list(raw["exempt_slides"], "text_patterns.exempt_slides")
    if "ignore_shapes" in raw:
        cfg.ignore_shapes = _as_str_list(
            raw["ignore_shapes"], "text_patterns.ignore_shapes", non_empty_items=True
        )
    if "deny_patterns" in raw:
        if not isinstance(raw["deny_patterns"], list):
            raise ConfigError("'text_patterns.deny_patterns' must be a list")
        for idx, item in enumerate(raw["deny_patterns"]):
            cfg.deny_patterns.append(
                _compile_pattern_rule(
                    item,
                    f"text_patterns.deny_patterns[{idx}]",
                    default_regex=default_regex,
                    default_case_sensitive=default_cs,
                )
            )
    if "deny_patterns_file" in raw and raw["deny_patterns_file"] is not None:
        rel_path = _as_str(raw["deny_patterns_file"], "text_patterns.deny_patterns_file", non_empty=True)
        p = Path(rel_path)
        if not p.is_absolute() and config_dir is not None:
            p = (config_dir / p).resolve()
        cfg.source_file = p.resolve()
        if not p.is_file():
            raise ConfigError(f"Pattern file not found: {p}")
        try:
            content = p.read_text(encoding="utf-8")
        except (OSError, UnicodeDecodeError) as exc:
            raise ConfigError(f"Cannot read UTF-8 pattern file '{p}': {exc}") from exc
        for lineno, line in enumerate(content.splitlines(), start=1):
            stripped = line.strip()
            if not stripped or stripped.startswith("#"):
                continue
            cfg.deny_patterns.append(
                _compile_pattern_rule(
                    stripped,
                    f"text_patterns.deny_patterns_file:{lineno}",
                    default_regex=default_regex,
                    default_case_sensitive=default_cs,
                )
            )
    if "enabled" in raw:
        cfg.enabled = _as_bool(raw["enabled"], "text_patterns.enabled")
    else:
        cfg.enabled = len(cfg.deny_patterns) > 0
    return cfg


def _parse_comments_notes(raw: dict[str, Any]) -> CommentsNotesConfig:
    _check_unknown_keys(
        raw,
        frozenset({"comments_enabled", "comments_severity", "notes_enabled", "notes_severity"}),
        "comments_notes",
    )
    cfg = CommentsNotesConfig()
    if "comments_enabled" in raw:
        cfg.comments_enabled = _as_bool(raw["comments_enabled"], "comments_notes.comments_enabled")
    if "comments_severity" in raw:
        cfg.comments_severity = _as_severity(raw["comments_severity"], "comments_notes.comments_severity")
    if "notes_enabled" in raw:
        cfg.notes_enabled = _as_bool(raw["notes_enabled"], "comments_notes.notes_enabled")
    if "notes_severity" in raw:
        cfg.notes_severity = _as_severity(raw["notes_severity"], "comments_notes.notes_severity")
    return cfg


def _parse_tables(raw: dict[str, Any]) -> TablesConfig:
    _check_unknown_keys(
        raw,
        frozenset(
            {
                "style_enabled",
                "style_severity",
                "header_fill",
                "require_consistent_header_fill",
                "bottom_align_enabled",
                "bottom_align_severity",
                "bottom_align_tolerance_pt",
                "bottom_align_target_pt",
            }
        ),
        "tables",
    )
    cfg = TablesConfig()
    style_touched = False
    if "header_fill" in raw and raw["header_fill"] is not None:
        color = _as_str(raw["header_fill"], "tables.header_fill", non_empty=True).strip()
        if not _HEX_COLOR_RE.match(color):
            raise ConfigError(
                f"'tables.header_fill' must be a 6-digit hex RGB color (e.g. '#1F4E79'), got {color!r}"
            )
        cfg.header_fill = color.lstrip("#").upper()
        style_touched = True
    if "require_consistent_header_fill" in raw:
        cfg.require_consistent_header_fill = _as_bool(
            raw["require_consistent_header_fill"], "tables.require_consistent_header_fill"
        )
        style_touched = True
    if "style_severity" in raw:
        cfg.style_severity = _as_severity(raw["style_severity"], "tables.style_severity")
    if "style_enabled" in raw:
        cfg.style_enabled = _as_bool(raw["style_enabled"], "tables.style_enabled")
    elif style_touched:
        cfg.style_enabled = True

    if "bottom_align_enabled" in raw:
        cfg.bottom_align_enabled = _as_bool(raw["bottom_align_enabled"], "tables.bottom_align_enabled")
    if "bottom_align_severity" in raw:
        cfg.bottom_align_severity = _as_severity(raw["bottom_align_severity"], "tables.bottom_align_severity")
    if "bottom_align_tolerance_pt" in raw:
        cfg.bottom_align_tolerance_pt = _as_number(
            raw["bottom_align_tolerance_pt"], "tables.bottom_align_tolerance_pt", min_val=0.0
        )
    if "bottom_align_target_pt" in raw and raw["bottom_align_target_pt"] is not None:
        cfg.bottom_align_target_pt = _as_number(
            raw["bottom_align_target_pt"], "tables.bottom_align_target_pt", min_val=0.0
        )
        if "bottom_align_enabled" not in raw:
            cfg.bottom_align_enabled = True
    return cfg


def _parse_com(raw: dict[str, Any]) -> ComConfig:
    _check_unknown_keys(
        raw,
        frozenset(
            {
                "timeout_sec",
                "rendered_bounds_enabled",
                "rendered_bounds_severity",
                "rendered_bounds_tolerance_pt",
                "rendered_overflow_enabled",
                "rendered_overflow_severity",
                "rendered_overflow_tolerance_pt",
                "rendered_text_overlap_enabled",
                "rendered_text_overlap_severity",
                "rendered_text_overlap_min_pt",
                "orphan_wrap_enabled",
                "orphan_wrap_severity",
                "orphan_max_tail_chars",
                "orphan_ignore_phrases",
                "unit_split_enabled",
                "unit_split_severity",
                "units",
            }
        ),
        "com",
    )
    cfg = ComConfig()
    if "timeout_sec" in raw:
        cfg.timeout_sec = _as_number(raw["timeout_sec"], "com.timeout_sec", strictly_positive=True)
    if "rendered_bounds_enabled" in raw:
        cfg.rendered_bounds_enabled = _as_bool(raw["rendered_bounds_enabled"], "com.rendered_bounds_enabled")
    if "rendered_bounds_severity" in raw:
        cfg.rendered_bounds_severity = _as_severity(
            raw["rendered_bounds_severity"], "com.rendered_bounds_severity"
        )
    if "rendered_bounds_tolerance_pt" in raw:
        cfg.rendered_bounds_tolerance_pt = _as_number(
            raw["rendered_bounds_tolerance_pt"], "com.rendered_bounds_tolerance_pt", min_val=0.0
        )
    if "rendered_overflow_enabled" in raw:
        cfg.rendered_overflow_enabled = _as_bool(
            raw["rendered_overflow_enabled"], "com.rendered_overflow_enabled"
        )
    if "rendered_overflow_severity" in raw:
        cfg.rendered_overflow_severity = _as_severity(
            raw["rendered_overflow_severity"], "com.rendered_overflow_severity"
        )
    if "rendered_overflow_tolerance_pt" in raw:
        cfg.rendered_overflow_tolerance_pt = _as_number(
            raw["rendered_overflow_tolerance_pt"], "com.rendered_overflow_tolerance_pt", min_val=0.0
        )
    if "rendered_text_overlap_enabled" in raw:
        cfg.rendered_text_overlap_enabled = _as_bool(
            raw["rendered_text_overlap_enabled"], "com.rendered_text_overlap_enabled"
        )
    if "rendered_text_overlap_severity" in raw:
        cfg.rendered_text_overlap_severity = _as_severity(
            raw["rendered_text_overlap_severity"], "com.rendered_text_overlap_severity"
        )
    if "rendered_text_overlap_min_pt" in raw:
        cfg.rendered_text_overlap_min_pt = _as_number(
            raw["rendered_text_overlap_min_pt"], "com.rendered_text_overlap_min_pt", min_val=0.0
        )
    if "orphan_wrap_enabled" in raw:
        cfg.orphan_wrap_enabled = _as_bool(raw["orphan_wrap_enabled"], "com.orphan_wrap_enabled")
    if "orphan_wrap_severity" in raw:
        cfg.orphan_wrap_severity = _as_severity(raw["orphan_wrap_severity"], "com.orphan_wrap_severity")
    if "orphan_max_tail_chars" in raw:
        cfg.orphan_max_tail_chars = _as_int(raw["orphan_max_tail_chars"], "com.orphan_max_tail_chars", min_val=0)
    if "orphan_ignore_phrases" in raw:
        cfg.orphan_ignore_phrases = _as_str_list(
            raw["orphan_ignore_phrases"], "com.orphan_ignore_phrases", non_empty_items=True
        )
    if "unit_split_enabled" in raw:
        cfg.unit_split_enabled = _as_bool(raw["unit_split_enabled"], "com.unit_split_enabled")
    if "unit_split_severity" in raw:
        cfg.unit_split_severity = _as_severity(raw["unit_split_severity"], "com.unit_split_severity")
    if "units" in raw:
        cfg.units = _as_str_list(raw["units"], "com.units", non_empty_items=True)
    return cfg


def _parse_slide_exemptions(raw: Any) -> dict[str, set[int]]:
    if isinstance(raw, list):
        return {"*": set(_as_pos_int_list(raw, "slide_exemptions"))}
    if isinstance(raw, dict):
        out: dict[str, set[int]] = {}
        for k, v in raw.items():
            if not isinstance(k, str):
                raise ConfigError("'slide_exemptions' keys must be strings")
            if k != "*" and k not in ALL_CHECK_SET:
                raise ConfigError(f"Unknown check ID in 'slide_exemptions': {k!r}")
            out[k] = set(_as_pos_int_list(v, f"slide_exemptions.{k}"))
        return out
    raise ConfigError("'slide_exemptions' must be a list of slide numbers or an object mapping check IDs to slide numbers")


def parse_config_dict(raw: Any, *, config_dir: Path | None = None) -> LintConfig:
    """Validate and parse a raw JSON config dictionary into LintConfig."""
    obj = _as_dict(raw, "config")
    _check_unknown_keys(obj, TOP_LEVEL_KEYS, "config")
    cfg = LintConfig(config_dir=config_dir)

    if "mode" in obj:
        mode = _as_str(obj["mode"], "mode")
        if mode not in VALID_MODES:
            raise ConfigError(f"'mode' must be one of {', '.join(VALID_MODES)}, got {mode!r}")
        cfg.mode = mode
    if "only" in obj:
        cfg.only = _validate_check_ids(_as_str_list(obj["only"], "only", non_empty_items=True), "only")
    if "skip" in obj:
        cfg.skip = _validate_check_ids(_as_str_list(obj["skip"], "skip", non_empty_items=True), "skip")
    if "fail_on_warn" in obj:
        cfg.fail_on_warn = _as_bool(obj["fail_on_warn"], "fail_on_warn")
    if "slide_exemptions" in obj:
        cfg.slide_exemptions = _parse_slide_exemptions(obj["slide_exemptions"])
    if "canvas" in obj:
        cfg.canvas = _parse_canvas(_as_dict(obj["canvas"], "canvas"))
    if "margins" in obj:
        cfg.margins = _parse_margins(_as_dict(obj["margins"], "margins"))
    if "keepout_zones" in obj:
        cfg.keepout_zones = _parse_keepout_zones(_as_dict(obj["keepout_zones"], "keepout_zones"))
    if "overlap" in obj:
        cfg.overlap = _parse_overlap(_as_dict(obj["overlap"], "overlap"))
    if "images" in obj:
        cfg.images = _parse_images(_as_dict(obj["images"], "images"))
    if "typography" in obj:
        cfg.typography = _parse_typography(_as_dict(obj["typography"], "typography"))
    if "text_patterns" in obj:
        cfg.text_patterns = _parse_text_patterns(_as_dict(obj["text_patterns"], "text_patterns"), config_dir)
    if "comments_notes" in obj:
        cfg.comments_notes = _parse_comments_notes(_as_dict(obj["comments_notes"], "comments_notes"))
    if "tables" in obj:
        cfg.tables = _parse_tables(_as_dict(obj["tables"], "tables"))
    if "com" in obj:
        cfg.com = _parse_com(_as_dict(obj["com"], "com"))
    if cfg.typography.family_enabled and not (
        cfg.typography.allowed_fonts or cfg.typography.math_fonts or cfg.typography.monospace_fonts
    ):
        raise ConfigError("Enabled font-family requires a font allowlist")
    if cfg.margins.enabled and all(getattr(cfg.margins, k) is None for k in ("left", "right", "top", "bottom")):
        raise ConfigError("Enabled safe-margins requires a margin")
    if cfg.keepout_zones.enabled and not cfg.keepout_zones.zones:
        raise ConfigError("Enabled keepout-zones requires zones")
    if cfg.text_patterns.enabled and not cfg.text_patterns.deny_patterns:
        raise ConfigError("Enabled text-patterns requires deny patterns")
    return cfg


def unique_keys(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
    obj = {}
    for key, value in pairs:
        if key in obj:
            raise ValueError(f"Duplicate JSON key: {key!r}")
        obj[key] = value
    return obj


def load_config_file(path: Path) -> LintConfig:
    """Load and strictly validate a UTF-8 JSON configuration file."""
    if not path.exists():
        raise ConfigError(f"Config file not found: {path}")
    if not path.is_file():
        raise ConfigError(f"Config path is not a file: {path}")
    try:
        raw_text = path.read_text(encoding="utf-8")
    except (OSError, UnicodeDecodeError) as exc:
        raise ConfigError(f"Cannot read UTF-8 config file '{path}': {exc}") from exc
    try:
        parsed = json.loads(raw_text, object_pairs_hook=unique_keys)
    except ValueError as exc:
        raise ConfigError(f"Invalid JSON in config file '{path}': {exc}") from exc
    return parse_config_dict(parsed, config_dir=path.resolve().parent)
