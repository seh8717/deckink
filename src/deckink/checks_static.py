"""Group A static OpenXML lint checks (all OSes, zero PowerPoint dependency)."""

from __future__ import annotations

from fnmatch import fnmatchcase
from typing import Iterable

from deckink.limits import Budget, Findings, EPSILON_PT

from deckink.config import LintConfig, PatternRule
from deckink.fonts import ResolvedRun, StyleContext, extract_resolved_runs, parse_theme_fonts
from deckink.geometry import Rect, ShapeData, SlideData, _extract_plain_text
from deckink.images import ImageDimensions, parse_image_dimensions
from deckink.models import Finding, display
from deckink.opc import PptxPackage


def _matches_any_glob(name: str, patterns: list[str] | tuple[str, ...]) -> bool:
    for pat in patterns:
        if fnmatchcase(name, pat) or fnmatchcase(name.lower(), pat.lower()):
            return True
    return False


def _matches_role(shape: ShapeData, roles: list[str] | tuple[str, ...]) -> bool:
    if not roles:
        return False
    return _matches_any_glob(shape.kind, roles) or bool(
        shape.placeholder_type and _matches_any_glob(shape.placeholder_type, roles)
    )


def _crosses_zone(shape: ShapeData, zone: Rect, tol: float) -> bool:
    """Clip the straight connector centerline against the open inset zone."""
    assert shape.segment is not None
    (x, y), (end_x, end_y) = shape.segment
    start, stop = 0.0, 1.0
    for pos, delta, low, high in (
        (x, end_x - x, zone.left + tol, zone.right - tol),
        (y, end_y - y, zone.top + tol, zone.bottom - tol),
    ):
        if low >= high:
            return False
        if delta == 0:
            if not low < pos < high:
                return False
            continue
        t0, t1 = (low - pos) / delta, (high - pos) / delta
        start = max(start, min(t0, t1))
        stop = min(stop, max(t0, t1))
    return start < stop


def _is_completely_off_slide(bbox: Rect, slide_width_pt: float, slide_height_pt: float) -> bool:
    """Return True when the transformed AABB has no interior inside (0, sw) x (0, sh)."""
    return (
        bbox.right <= EPSILON_PT
        or bbox.left >= slide_width_pt - EPSILON_PT
        or bbox.bottom <= EPSILON_PT
        or bbox.top >= slide_height_pt - EPSILON_PT
    )


def _check_canvas_bounds(slide: SlideData, cfg: LintConfig) -> list[Finding]:
    c = cfg.canvas
    tol = c.tolerance_pt + EPSILON_PT
    sw = slide.slide_width_pt
    sh = slide.slide_height_pt
    findings = Findings()
    for shp in slide.shapes:
        if shp.bbox is None or _matches_any_glob(shp.name, c.ignore_shapes):
            continue
        b = shp.bbox
        edges: list[str] = []
        if b.left < -tol:
            edges.append(f"left by {-b.left:.1f} pt")
        if b.top < -tol:
            edges.append(f"top by {-b.top:.1f} pt")
        if b.right > sw + tol:
            edges.append(f"right by {b.right - sw:.1f} pt")
        if b.bottom > sh + tol:
            edges.append(f"bottom by {b.bottom - sh:.1f} pt")
        if edges:
            off_slide = c.off_slide_as_info and _is_completely_off_slide(b, sw, sh)
            severity = "INFO" if off_slide else c.severity
            message = (
                f"Shape is completely off the slide ({', '.join(edges)})"
                if off_slide
                else f"Shape exceeds slide canvas ({', '.join(edges)})"
            )
            details = {
                "bbox_pt": [round(b.left, 2), round(b.top, 2), round(b.right, 2), round(b.bottom, 2)],
                "slide_pt": [round(sw, 2), round(sh, 2)],
            }
            if off_slide:
                details["completely_off_slide"] = True
            findings.append(
                Finding(
                    check_id="canvas-bounds",
                    severity=severity,
                    slide=slide.slide_number,
                    shape=display(shp.name),
                    shape_id=shp.shape_id or None,
                    message=message,
                    details=details,
                )
            )
    return findings


def _check_safe_margins(slide: SlideData, cfg: LintConfig) -> list[Finding]:
    m = cfg.margins
    tol = m.tolerance_pt + EPSILON_PT
    sw = slide.slide_width_pt
    sh = slide.slide_height_pt
    findings = Findings()
    for shp in slide.shapes:
        if shp.bbox is None or _matches_any_glob(shp.name, m.ignore_shapes):
            continue
        if shp.placeholder_type and _matches_role(shp, m.ignore_placeholders):
            continue
        b = shp.bbox
        violations: list[str] = []
        if m.left is not None and b.left < m.left - tol:
            violations.append(f"left {b.left:.1f} < {m.left:.1f} pt")
        if m.top is not None and b.top < m.top - tol:
            violations.append(f"top {b.top:.1f} < {m.top:.1f} pt")
        if m.right is not None and b.right > (sw - m.right) + tol:
            violations.append(f"right {b.right:.1f} > {sw - m.right:.1f} pt")
        if m.bottom is not None and b.bottom > (sh - m.bottom) + tol:
            violations.append(f"bottom {b.bottom:.1f} > {sh - m.bottom:.1f} pt")
        if violations:
            findings.append(
                Finding(
                    check_id="safe-margins",
                    severity=m.severity,
                    slide=slide.slide_number,
                    shape=display(shp.name),
                    shape_id=shp.shape_id or None,
                    message=f"Shape violates safe margins ({', '.join(violations)})",
                )
            )
    return findings


def _check_keepout_zones(slide: SlideData, cfg: LintConfig) -> list[Finding]:
    kz = cfg.keepout_zones
    tol = kz.tolerance_pt + EPSILON_PT
    findings = Findings()
    for shp in slide.shapes:
        if shp.bbox is None:
            continue
        if _matches_any_glob(shp.name, kz.ignore_shapes) or _matches_role(shp, kz.ignore_roles):
            continue
        for zone in kz.zones:
            if _matches_any_glob(shp.name, zone.ignore_shapes) or _matches_role(shp, zone.ignore_roles):
                continue
            zrect = Rect(zone.left, zone.top, zone.right - zone.left, zone.bottom - zone.top)
            ox = shp.bbox.overlap_x(zrect)
            oy = shp.bbox.overlap_y(zrect)
            if (_crosses_zone(shp, zrect, tol) if shp.segment else ox > tol and oy > tol):
                findings.append(
                    Finding(
                        check_id="keepout-zones",
                        severity=kz.severity,
                        slide=slide.slide_number,
                        shape=display(shp.name),
                        shape_id=shp.shape_id or None,
                        message=(
                            f"Shape intrudes into keepout zone '{display(zone.name)}' "
                            f"(overlap {ox:.1f}x{oy:.1f} pt)"
                        ),
                        details={"zone": display(zone.name), "overlap_pt": [round(ox, 2), round(oy, 2)]},
                    )
                )
    return findings


def _check_shape_overlap(slide: SlideData, cfg: LintConfig, budget: Budget) -> list[Finding]:
    ov = cfg.overlap
    slide_area = slide.slide_width_pt * slide.slide_height_pt
    min_ov = ov.min_overlap_pt

    candidates: list[ShapeData] = []
    text_partial = ov.mode == "text_partial"
    for shp in slide.shapes:
        if shp.bbox is None or shp.kind == "connector":
            continue
        if text_partial and not shp.has_text:
            continue
        if shp.bbox.width <= min_ov or shp.bbox.height <= min_ov:
            continue
        if _matches_any_glob(shp.name, ov.ignore_shapes):
            continue
        if (
            ov.exclude_background_frames
            and slide_area > 0
            and (shp.bbox.area / slide_area) >= ov.background_area_ratio
        ):
            continue
        candidates.append(shp)

    findings = Findings()
    for i, j in budget.pairs(slide.slide_number, (s.bbox for s in candidates)):
        a, b = candidates[i], candidates[j]
        assert a.bbox is not None
        assert b.bbox is not None
        # Only compare sibling shapes within the same group container
        if a.group_path != b.group_path:
            continue
        ox = a.bbox.overlap_x(b.bbox)
        oy = a.bbox.overlap_y(b.bbox)
        if ox <= min_ov + EPSILON_PT or oy <= min_ov + EPSILON_PT:
            continue

        if text_partial:
            contain_tol = 0.5 + EPSILON_PT
            a_contains_b = a.bbox.contains(b.bbox, tol=contain_tol)
            b_contains_a = b.bbox.contains(a.bbox, tol=contain_tol)
            if a_contains_b != b_contains_a:
                continue

        # Exclude decorative container frames enclosing content shapes
        if ov.exclude_background_frames:
            if a.is_decorative_frame and a.z_order < b.z_order and a.bbox.contains(b.bbox):
                continue
            if b.is_decorative_frame and b.z_order < a.z_order and b.bbox.contains(a.bbox):
                continue

        # Exclude text/callout overlays placed on top of a background picture
        if ov.exclude_image_overlays:
            if a.kind == "picture" and b.kind == "shape" and a.z_order < b.z_order:
                continue
            if b.kind == "picture" and a.kind == "shape" and b.z_order < a.z_order:
                continue

        findings.append(
            Finding(
                check_id="shape-overlap",
                severity=ov.severity,
                slide=slide.slide_number,
                shape=f"{display(a.name)} / {display(b.name)}",
                shape_id=a.shape_id or None,
                message=(
                    f"Sibling shapes '{display(a.name)}' and '{display(b.name)}' overlap by "
                    f"{ox:.1f}x{oy:.1f} pt"
                ),
                details={
                    "shape_a": display(a.name),
                    "shape_b": display(b.name),
                    "overlap_pt": [round(ox, 2), round(oy, 2)],
                },
            )
        )
    return findings


def _check_images(
    slide: SlideData,
    pkg: PptxPackage,
    cfg: LintConfig,
    image_dim_cache: dict[str, ImageDimensions],
    *,
    run_aspect: bool,
    run_dpi: bool,
    run_border: bool,
) -> list[Finding]:
    ic = cfg.images
    findings = Findings()
    for shp in slide.shapes:
        if shp.kind != "picture" or shp.picture is None:
            continue
        if _matches_any_glob(shp.name, ic.ignore_shapes):
            continue
        pic = shp.picture

        if run_border:
            if ic.border_mode == "require":
                if not pic.has_border:
                    findings.append(
                        Finding(
                            check_id="image-border",
                            severity=ic.border_severity,
                            slide=slide.slide_number,
                            shape=display(shp.name),
                            shape_id=shp.shape_id or None,
                            message="Picture is missing a required border line",
                        )
                    )
                else:
                    bw = pic.border_width_pt or 0.0
                    if ic.min_border_pt is not None and bw < ic.min_border_pt - 1e-6:
                        findings.append(
                            Finding(
                                check_id="image-border",
                                severity=ic.border_severity,
                                slide=slide.slide_number,
                                shape=display(shp.name),
                                shape_id=shp.shape_id or None,
                                message=(
                                    f"Picture border width {bw:.2f} pt is below minimum "
                                    f"{ic.min_border_pt:.2f} pt"
                                ),
                            )
                        )
                    if ic.max_border_pt is not None and bw > ic.max_border_pt + 1e-6:
                        findings.append(
                            Finding(
                                check_id="image-border",
                                severity=ic.border_severity,
                                slide=slide.slide_number,
                                shape=display(shp.name),
                                shape_id=shp.shape_id or None,
                                message=(
                                    f"Picture border width {bw:.2f} pt exceeds maximum "
                                    f"{ic.max_border_pt:.2f} pt"
                                ),
                            )
                        )
            elif ic.border_mode == "forbid" and pic.has_border:
                findings.append(
                    Finding(
                        check_id="image-border",
                        severity=ic.border_severity,
                        slide=slide.slide_number,
                        shape=display(shp.name),
                        shape_id=shp.shape_id or None,
                        message="Picture has a forbidden border line",
                    )
                )

        if not (run_aspect or run_dpi):
            continue
        if shp.unrotated_size is None:
            continue
        ren_w, ren_h = shp.unrotated_size
        ren_w *= 1 - pic.fill.left - pic.fill.right
        ren_h *= 1 - pic.fill.top - pic.fill.bottom
        if ren_w <= 0 or ren_h <= 0:
            for active, check in ((run_aspect, "image-aspect"), (run_dpi, "image-dpi")):
                if active:
                    findings.append(Finding(check, "INFO", slide.slide_number, display(shp.name),
                                            f"{check} skipped: non-positive fillRect or image dimensions",
                                            shp.shape_id or None))
            continue

        if pic.target_part is None or not pkg.has_part(pic.target_part):
            reason = "missing or external image target"
            if run_aspect:
                findings.append(
                    Finding(
                        check_id="image-aspect",
                        severity="INFO",
                        slide=slide.slide_number,
                        shape=display(shp.name),
                        shape_id=shp.shape_id or None,
                        message=f"image-aspect skipped: {reason}",
                    )
                )
            if run_dpi:
                findings.append(
                    Finding(
                        check_id="image-dpi",
                        severity="INFO",
                        slide=slide.slide_number,
                        shape=display(shp.name),
                        shape_id=shp.shape_id or None,
                        message=f"image-dpi skipped: {reason}",
                    )
                )
            continue

        dims = image_dim_cache.get(pic.target_part)
        if dims is None:
            raw = pkg.read_bytes(pic.target_part)
            dims = parse_image_dimensions(raw, pic.target_part)
            image_dim_cache[pic.target_part] = dims

        if not dims.ok or dims.width is None or dims.height is None:
            reason = dims.skipped_reason or "unreadable image dimensions"
            if run_aspect:
                findings.append(
                    Finding(
                        check_id="image-aspect",
                        severity="INFO",
                        slide=slide.slide_number,
                        shape=display(shp.name),
                        shape_id=shp.shape_id or None,
                        message=f"image-aspect skipped: {reason}",
                    )
                )
            if run_dpi:
                findings.append(
                    Finding(
                        check_id="image-dpi",
                        severity="INFO",
                        slide=slide.slide_number,
                        shape=display(shp.name),
                        shape_id=shp.shape_id or None,
                        message=f"image-dpi skipped: {reason}",
                    )
                )
            continue

        crop = pic.crop
        eff_px_w = dims.width * (1.0 - (crop.left + crop.right))
        eff_px_h = dims.height * (1.0 - (crop.top + crop.bottom))
        if eff_px_w <= 0 or eff_px_h <= 0:
            reason = "invalid crop rectangle reduces visible pixels to <= 0"
            if run_aspect:
                findings.append(
                    Finding(
                        check_id="image-aspect",
                        severity="INFO",
                        slide=slide.slide_number,
                        shape=display(shp.name),
                        shape_id=shp.shape_id or None,
                        message=f"image-aspect skipped: {reason}",
                    )
                )
            if run_dpi:
                findings.append(
                    Finding(
                        check_id="image-dpi",
                        severity="INFO",
                        slide=slide.slide_number,
                        shape=display(shp.name),
                        shape_id=shp.shape_id or None,
                        message=f"image-dpi skipped: {reason}",
                    )
                )
            continue

        if run_aspect:
            natural_aspect = eff_px_w / eff_px_h
            rendered_aspect = ren_w / ren_h
            distortion = abs(rendered_aspect - natural_aspect) / natural_aspect
            if distortion > ic.max_distortion + 1e-9:
                findings.append(
                    Finding(
                        check_id="image-aspect",
                        severity=ic.aspect_severity,
                        slide=slide.slide_number,
                        shape=display(shp.name),
                        shape_id=shp.shape_id or None,
                        message=(
                            f"Image aspect ratio distorted by {distortion * 100:.1f}% "
                            f"(natural {natural_aspect:.3f} vs rendered {rendered_aspect:.3f}, "
                            f"max {ic.max_distortion * 100:.1f}%)"
                        ),
                        details={
                            "natural_aspect": round(natural_aspect, 4),
                            "rendered_aspect": round(rendered_aspect, 4),
                            "distortion": round(distortion, 4),
                        },
                    )
                )

        if run_dpi:
            dpi_x = eff_px_w / (ren_w / 72.0)
            dpi_y = eff_px_h / (ren_h / 72.0)
            eff_dpi = min(dpi_x, dpi_y)
            if eff_dpi < ic.min_dpi - 1e-6:
                findings.append(
                    Finding(
                        check_id="image-dpi",
                        severity=ic.dpi_severity,
                        slide=slide.slide_number,
                        shape=display(shp.name),
                        shape_id=shp.shape_id or None,
                        message=(
                            f"Image effective DPI {eff_dpi:.1f} is below minimum "
                            f"{ic.min_dpi:.1f} (x={dpi_x:.1f}, y={dpi_y:.1f})"
                        ),
                        details={
                            "effective_dpi": round(eff_dpi, 2),
                            "dpi_x": round(dpi_x, 2),
                            "dpi_y": round(dpi_y, 2),
                        },
                    )
                )

    return findings


def _collect_shape_runs(shp: ShapeData, style_ctx: StyleContext) -> list[ResolvedRun]:
    runs: list[ResolvedRun] = []
    if shp.tx_body is not None:
        runs.extend(
            extract_resolved_runs(
                shp.tx_body,
                is_placeholder=shp.is_placeholder,
                ph_type=shp.placeholder_type,
                ph_idx=shp.placeholder_idx,
                font_ref_idx=shp.font_ref_idx,
                ctx=style_ctx,
            )
        )
    if shp.table is not None:
        for row in shp.table.rows:
            for cell in row:
                if cell.tx_body is not None:
                    runs.extend(
                        extract_resolved_runs(
                            cell.tx_body,
                            is_placeholder=False,
                            ph_type=None,
                            ph_idx=None,
                            font_ref_idx=None,
                            ctx=style_ctx,
                        )
                    )
    return runs


def _check_typography(
    slide: SlideData,
    cfg: LintConfig,
    style_ctx: StyleContext,
    *,
    run_size: bool,
    run_family: bool,
) -> list[Finding]:
    tc = cfg.typography
    allowed_lower = {
        f.strip().lower()
        for f in (tc.allowed_fonts + tc.monospace_fonts + tc.math_fonts)
        if f.strip()
    }
    findings = Findings()

    for shp in slide.shapes:
        if shp.tx_body is None and shp.table is None:
            continue
        if _matches_any_glob(shp.name, tc.ignore_shapes):
            continue
        if shp.placeholder_type and _matches_role(shp, tc.ignore_placeholders):
            continue

        runs = [r for r in _collect_shape_runs(shp, style_ctx) if r.text.strip()]
        if not runs:
            continue

        if run_size:
            small_runs = [r for r in runs if r.font_size_pt < tc.min_font_pt - 1e-6]
            if small_runs:
                smallest = min(small_runs, key=lambda r: r.font_size_pt)
                sample = smallest.text.strip()[:40]
                findings.append(
                    Finding(
                        check_id="font-size",
                        severity=tc.size_severity,
                        slide=slide.slide_number,
                        shape=display(shp.name),
                        shape_id=shp.shape_id or None,
                        message=(
                            f"Minimum font size {smallest.font_size_pt:.1f} pt is below "
                            f"{tc.min_font_pt:.1f} pt ({len(small_runs)} run(s), "
                            f"source={smallest.size_source}, sample={sample!r})"
                        ),
                        details={
                            "min_font_pt": round(smallest.font_size_pt, 2),
                            "threshold_pt": tc.min_font_pt,
                            "violating_runs": len(small_runs),
                            "source": smallest.size_source,
                        },
                    )
                )

        if run_family and allowed_lower:
            bad_fonts: list[str] = []
            for r in runs:
                for value in (r.font_family, *r.additional_families):
                    fam = (value or "").strip()
                    if not fam:
                        fam = "(unresolved)"
                    if fam.lower() not in allowed_lower and fam not in bad_fonts:
                        bad_fonts.append(fam)
            if bad_fonts:
                findings.append(
                    Finding(
                        check_id="font-family",
                        severity=tc.family_severity,
                        slide=slide.slide_number,
                        shape=display(shp.name),
                        shape_id=shp.shape_id or None,
                        message=f"Disallowed font family: {', '.join(display(name) for name in bad_fonts[:32])}",
                        details={"disallowed_fonts": bad_fonts},
                    )
                )

    return findings


def _match_pattern(rule: PatternRule, text: str) -> str | None:
    if rule.is_regex and rule.compiled is not None:
        m = rule.compiled.search(text)
        return m.group(0) if m is not None else None
    if rule.case_sensitive:
        return rule.pattern if rule.pattern in text else None
    idx = text.lower().find(rule.pattern.lower())
    if idx < 0:
        return None
    return text[idx : idx + len(rule.pattern)]


def _check_text_patterns(slide: SlideData, cfg: LintConfig) -> list[Finding]:
    tp = cfg.text_patterns
    if slide.slide_number in tp.exempt_slides or not tp.deny_patterns:
        return []
    findings = Findings()

    for shp in slide.shapes:
        if shp.tx_body is None and shp.table is None:
            continue
        if _matches_any_glob(shp.name, tp.ignore_shapes):
            continue
        if tp.exempt_titles and shp.placeholder_type in ("title", "ctrTitle"):
            continue

        # Collect text per paragraph/cell so cross-run tokens match while paragraphs stay separated
        chunks: list[str] = []
        if shp.tx_body is not None:
            chunks.append(_extract_plain_text(shp.tx_body))
        elif shp.table is not None:
            for row in shp.table.rows:
                for cell in row:
                    if cell.tx_body is not None:
                        chunks.append(_extract_plain_text(cell.tx_body))
        combined = "\n".join(c for c in chunks if c)
        if not combined:
            continue

        for rule in tp.deny_patterns:
            matched = _match_pattern(rule, combined)
            if matched is not None:
                desc = rule.message or f"Denied text pattern matched: {display(rule.pattern)!r} (found {display(matched)!r})"
                findings.append(
                    Finding(
                        check_id="text-patterns",
                        severity=tp.severity,
                        slide=slide.slide_number,
                        shape=display(shp.name),
                        shape_id=shp.shape_id or None,
                        message=desc,
                        details={"pattern": display(rule.pattern), "match": display(matched)},
                    )
                )
    return findings


def _check_comments_notes(slide: SlideData, cfg: LintConfig) -> list[Finding]:
    cn = cfg.comments_notes
    findings = Findings()
    if cn.comments_enabled:
        unresolved = [c for c in slide.comments if not c.resolved]
        for idx, cm in enumerate(unresolved, start=1):
            kind = "modern comment" if cm.modern else "comment"
            snippet = cm.text[:60] if cm.text else "(empty)"
            findings.append(
                Finding(
                    check_id="comments-notes",
                    severity=cn.comments_severity,
                    slide=slide.slide_number,
                    shape=f"Slide {slide.slide_number} {kind} #{idx}",
                    shape_id=None,
                    message=f"Unresolved {kind}: {snippet!r}",
                    details={"kind": kind, "author_id": cm.author_id},
                )
            )
    if cn.notes_enabled and slide.notes_text.strip():
        snippet = " ".join(slide.notes_text.split())[:80]
        findings.append(
            Finding(
                check_id="comments-notes",
                severity=cn.notes_severity,
                slide=slide.slide_number,
                shape=f"Slide {slide.slide_number} notes",
                shape_id=None,
                message=f"Non-empty speaker notes present: {snippet!r}",
                details={"kind": "notes"},
            )
        )
    return findings


def _check_table_style(slide: SlideData, cfg: LintConfig) -> list[Finding]:
    tc = cfg.tables
    findings = Findings()
    for shp in slide.shapes:
        if shp.kind != "table" or shp.table is None or not shp.table.rows:
            continue
        header_row = shp.table.rows[0]
        visible_cells = [c for c in header_row if not c.h_merge and not c.v_merge]
        if not visible_cells:
            continue

        fills = [c.fill_key for c in visible_cells]
        if tc.require_consistent_header_fill:
            unique_fills = list(dict.fromkeys(fills))
            if len(unique_fills) > 1:
                findings.append(
                    Finding(
                        check_id="table-style",
                        severity=tc.style_severity,
                        slide=slide.slide_number,
                        shape=display(shp.name),
                        shape_id=shp.shape_id or None,
                        message=(
                            "Inconsistent header row cell fills: "
                            + ", ".join(str(f or "inherited") for f in unique_fills[:32])
                        ),
                        details={"header_fills": [f or "inherited" for f in fills]},
                    )
                )
        if tc.header_fill is not None:
            expected_key = f"srgb:{tc.header_fill}"
            mismatched = [
                f"col {c.col_index + 1}={c.fill_key or 'inherited'}"
                for c in visible_cells
                if c.fill_key != expected_key
            ]
            if mismatched:
                findings.append(
                    Finding(
                        check_id="table-style",
                        severity=tc.style_severity,
                        slide=slide.slide_number,
                        shape=display(shp.name),
                        shape_id=shp.shape_id or None,
                        message=(
                            f"Table header row fill does not match #{tc.header_fill} "
                            f"({', '.join(display(msg) for msg in mismatched[:32])})"
                        ),
                        details={"expected_fill": f"#{tc.header_fill}", "mismatched": mismatched},
                    )
                )
    return findings


def run_static_checks(
    slides: Iterable[SlideData],
    pkg: PptxPackage,
    cfg: LintConfig,
    active_static_checks: set[str],
    budget: Budget | None = None,
) -> list[Finding]:
    """Run all active Group A static OpenXML checks across selected slides."""
    findings = Findings()
    image_dim_cache: dict[str, ImageDimensions] = {}
    budget = budget or Budget()
    for slide in slides:
        snum = slide.slide_number
        style_ctx = StyleContext(
            theme_fonts=parse_theme_fonts(slide.theme_root),
            layout_placeholders=slide.layout_placeholders,
            master_placeholders=slide.master_placeholders,
            master_tx_styles=slide.master_tx_styles,
            pres_default_text_style=slide.pres_default_text_style,
        )

        if "canvas-bounds" in active_static_checks and not cfg.is_slide_exempt("canvas-bounds", snum):
            findings.extend(_check_canvas_bounds(slide, cfg))

        if "safe-margins" in active_static_checks and not cfg.is_slide_exempt("safe-margins", snum):
            findings.extend(_check_safe_margins(slide, cfg))

        if "keepout-zones" in active_static_checks and not cfg.is_slide_exempt("keepout-zones", snum):
            findings.extend(_check_keepout_zones(slide, cfg))

        if "shape-overlap" in active_static_checks and not cfg.is_slide_exempt("shape-overlap", snum):
            findings.extend(_check_shape_overlap(slide, cfg, budget))

        run_aspect = "image-aspect" in active_static_checks and not cfg.is_slide_exempt("image-aspect", snum)
        run_dpi = "image-dpi" in active_static_checks and not cfg.is_slide_exempt("image-dpi", snum)
        run_border = "image-border" in active_static_checks and not cfg.is_slide_exempt("image-border", snum)
        if run_aspect or run_dpi or run_border:
            findings.extend(
                _check_images(
                    slide,
                    pkg,
                    cfg,
                    image_dim_cache,
                    run_aspect=run_aspect,
                    run_dpi=run_dpi,
                    run_border=run_border,
                )
            )

        run_fsize = "font-size" in active_static_checks and not cfg.is_slide_exempt("font-size", snum)
        run_ffam = "font-family" in active_static_checks and not cfg.is_slide_exempt("font-family", snum)
        if run_fsize or run_ffam:
            findings.extend(
                _check_typography(slide, cfg, style_ctx, run_size=run_fsize, run_family=run_ffam)
            )

        if "text-patterns" in active_static_checks and not cfg.is_slide_exempt("text-patterns", snum):
            findings.extend(_check_text_patterns(slide, cfg))

        if "comments-notes" in active_static_checks and not cfg.is_slide_exempt("comments-notes", snum):
            findings.extend(_check_comments_notes(slide, cfg))

        if "table-style" in active_static_checks and not cfg.is_slide_exempt("table-style", snum):
            findings.extend(_check_table_style(slide, cfg))

    return findings
