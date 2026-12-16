"""Group B rendered-geometry lint checks (evaluated on RenderedDeck JSON models)."""

from __future__ import annotations

import re

from deckink.com_adapter import RenderedDeck, RenderedShape, RenderedSlide
from deckink.config import LintConfig
from deckink.models import Finding, display
from deckink.limits import Budget, Findings, EPSILON_PT

_TRAILING_NUMBER_RE = re.compile(
    r"(?:^|[\s(\[=:+/~\u2212-])([+\u2212-]?\d+(?:[.,]\d+)?(?:[eE][+\u2212-]?\d+)?)$"
)


def _build_unit_regex(units: list[str]) -> re.Pattern[str] | None:
    cleaned = sorted({u.strip() for u in units if u.strip()}, key=len, reverse=True)
    if not cleaned:
        return None
    branches: list[str] = []
    for u in cleaned:
        escaped = re.escape(u)
        if u[-1].isalnum() or u[-1] == "_":
            branches.append(f"{escaped}(?=$|[^A-Za-z0-9_])")
        else:
            branches.append(f"{escaped}(?=$|[^A-Za-z0-9_])")
    return re.compile(r"^(" + "|".join(branches) + r")")


def _check_rendered_bounds(
    slide: RenderedSlide, slide_w: float, slide_h: float, cfg: LintConfig
) -> list[Finding]:
    cc = cfg.com
    tol = cc.rendered_bounds_tolerance_pt + EPSILON_PT
    findings = Findings()
    for shp in slide.shapes:
        box = shp.text_bbox
        if box is None:
            continue
        edges: list[str] = []
        if box.left < -tol:
            edges.append(f"left by {-box.left:.1f} pt")
        if box.top < -tol:
            edges.append(f"top by {-box.top:.1f} pt")
        if box.right > slide_w + tol:
            edges.append(f"right by {box.right - slide_w:.1f} pt")
        if box.bottom > slide_h + tol:
            edges.append(f"bottom by {box.bottom - slide_h:.1f} pt")
        if edges:
            findings.append(
                Finding(
                    check_id="rendered-bounds",
                    severity=cc.rendered_bounds_severity,
                    slide=slide.slide_number,
                    shape=display(shp.name),
                    shape_id=shp.shape_id,
                    message=f"Rendered text exceeds slide canvas ({', '.join(edges)})",
                    details={
                        "text_bbox_pt": [
                            round(box.left, 2),
                            round(box.top, 2),
                            round(box.right, 2),
                            round(box.bottom, 2),
                        ]
                    },
                )
            )
    return findings


def _check_rendered_overflow(slide: RenderedSlide, cfg: LintConfig) -> list[Finding]:
    cc = cfg.com
    tol = cc.rendered_overflow_tolerance_pt + EPSILON_PT
    findings = Findings()
    for shp in slide.shapes:
        if shp.shape_bbox is None or shp.text_bbox is None:
            continue
        sb = shp.shape_bbox
        tb = shp.text_bbox
        edges: list[str] = []
        if sb.left - tb.left > tol:
            edges.append(f"left by {sb.left - tb.left:.1f} pt")
        if sb.top - tb.top > tol:
            edges.append(f"top by {sb.top - tb.top:.1f} pt")
        if tb.right - sb.right > tol:
            edges.append(f"right by {tb.right - sb.right:.1f} pt")
        if tb.bottom - sb.bottom > tol:
            edges.append(f"bottom by {tb.bottom - sb.bottom:.1f} pt")
        if edges:
            findings.append(
                Finding(
                    check_id="rendered-overflow",
                    severity=cc.rendered_overflow_severity,
                    slide=slide.slide_number,
                    shape=display(shp.name),
                    shape_id=shp.shape_id,
                    message=f"Rendered text overflows shape bounds ({', '.join(edges)})",
                    details={
                        "shape_bbox_pt": [
                            round(sb.left, 2),
                            round(sb.top, 2),
                            round(sb.right, 2),
                            round(sb.bottom, 2),
                        ],
                        "text_bbox_pt": [
                            round(tb.left, 2),
                            round(tb.top, 2),
                            round(tb.right, 2),
                            round(tb.bottom, 2),
                        ],
                    },
                )
            )
    return findings


def _check_rendered_text_overlap(slide: RenderedSlide, cfg: LintConfig, budget: Budget) -> list[Finding]:
    cc = cfg.com
    min_ov = cc.rendered_text_overlap_min_pt
    text_shapes = [s for s in slide.shapes if s.text_bbox is not None]
    findings = Findings()
    for i, j in budget.pairs(slide.slide_number, (s.text_bbox for s in text_shapes)):
        a, b = text_shapes[i], text_shapes[j]
        assert a.text_bbox is not None
        assert b.text_bbox is not None
        ox = a.text_bbox.overlap_x(b.text_bbox)
        oy = a.text_bbox.overlap_y(b.text_bbox)
        if ox > min_ov + EPSILON_PT and oy > min_ov + EPSILON_PT:
            findings.append(
                Finding(
                    check_id="rendered-text-overlap",
                    severity=cc.rendered_text_overlap_severity,
                    slide=slide.slide_number,
                    shape=f"{display(a.name)} / {display(b.name)}",
                    shape_id=a.shape_id,
                    message=(
                        f"Rendered text boxes '{display(a.name)}' and '{display(b.name)}' overlap by "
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


def _check_orphan_wrap(slide: RenderedSlide, cfg: LintConfig) -> list[Finding]:
    cc = cfg.com
    max_tail = cc.orphan_max_tail_chars
    ignore_lower = [p.strip().lower() for p in cc.orphan_ignore_phrases if p.strip()]
    findings = Findings()

    for shp in slide.shapes:
        for para in shp.paragraphs:
            non_empty_lines = [ln.text.strip() for ln in para.lines if ln.text.strip()]
            if len(non_empty_lines) < 2:
                continue
            tail = non_empty_lines[-1]
            if len(tail) > max_tail:
                continue
            tail_lower = tail.lower()
            if any(phrase == tail_lower or phrase in tail_lower for phrase in ignore_lower):
                continue
            findings.append(
                Finding(
                    check_id="orphan-wrap",
                    severity=cc.orphan_wrap_severity,
                    slide=slide.slide_number,
                    shape=display(shp.name),
                    shape_id=shp.shape_id,
                    message=(
                        f"Orphan wrapped tail line ({len(tail)} chars <= {max_tail}): {display(tail)!r}"
                    ),
                    details={"tail": display(tail), "tail_chars": len(tail), "line_count": len(non_empty_lines)},
                )
            )
    return findings


def _check_unit_split(slide: RenderedSlide, cfg: LintConfig) -> list[Finding]:
    cc = cfg.com
    unit_re = _build_unit_regex(cc.units)
    if unit_re is None:
        return []
    findings = Findings()

    for shp in slide.shapes:
        for para in shp.paragraphs:
            lines = para.lines
            if len(lines) < 2:
                continue
            for idx in range(len(lines) - 1):
                prev_txt = lines[idx].text.rstrip()
                next_txt = lines[idx + 1].text.lstrip()
                if not prev_txt or not next_txt:
                    continue
                m_num = _TRAILING_NUMBER_RE.search(prev_txt)
                if m_num is None:
                    continue
                m_unit = unit_re.match(next_txt)
                if m_unit is None:
                    continue
                num_tok = display(m_num.group(1))
                unit_tok = display(m_unit.group(1))
                findings.append(
                    Finding(
                        check_id="unit-split",
                        severity=cc.unit_split_severity,
                        slide=slide.slide_number,
                        shape=display(shp.name),
                        shape_id=shp.shape_id,
                        message=(
                            f"Value '{num_tok}' and unit '{unit_tok}' split across lines "
                            f"{idx + 1}-{idx + 2}"
                        ),
                        details={
                            "number": num_tok,
                            "unit": unit_tok,
                            "line_index": idx + 1,
                        },
                    )
                )
    return findings


def _check_table_bottom_align(slide: RenderedSlide, cfg: LintConfig, budget: Budget) -> list[Finding]:
    tc = cfg.tables
    tol = tc.bottom_align_tolerance_pt
    tables = [s for s in slide.shapes if s.is_table and s.shape_bbox is not None]
    if not tables:
        return []

    findings = Findings()
    if tc.bottom_align_target_pt is not None:
        target = tc.bottom_align_target_pt
        for tbl in tables:
            assert tbl.shape_bbox is not None
            delta = tbl.shape_bbox.bottom - target
            if abs(delta) > tol:
                findings.append(
                    Finding(
                        check_id="table-bottom-align",
                        severity=tc.bottom_align_severity,
                        slide=slide.slide_number,
                        shape=display(tbl.name),
                        shape_id=tbl.shape_id,
                        message=(
                            f"Table bottom {tbl.shape_bbox.bottom:.1f} pt deviates from "
                            f"target {target:.1f} pt by {delta:+.1f} pt (tol {tol:.1f} pt)"
                        ),
                        details={
                            "bottom_pt": round(tbl.shape_bbox.bottom, 2),
                            "target_pt": target,
                            "delta_pt": round(delta, 2),
                        },
                    )
                )
        return findings

    if len(tables) < 2:
        return []

    # Union side-by-side neighbors found by sweeping vertical spans.
    parents = list(range(len(tables)))

    def root(i: int) -> int:
        while parents[i] != i:
            parents[i] = parents[parents[i]]
            i = parents[i]
        return i

    for i, j in budget.pairs(slide.slide_number, (t.shape_bbox for t in tables), vertical=True):
        a, b = tables[i].shape_bbox, tables[j].shape_bbox
        assert a is not None and b is not None
        if a.overlap_x(b) <= EPSILON_PT and a.overlap_y(b) > EPSILON_PT:
            parents[root(i)] = root(j)

    groups: dict[int, list[int]] = {}
    for i in range(len(tables)):
        groups.setdefault(root(i), []).append(i)
    for group_indices in groups.values():
        if len(group_indices) < 2:
            continue
        group: list[RenderedShape] = [tables[k] for k in sorted(group_indices)]
        bottoms = [t.shape_bbox.bottom for t in group if t.shape_bbox is not None]
        spread = max(bottoms) - min(bottoms)
        if spread > tol:
            names = " / ".join(display(t.name) for t in group[:32])
            details_map = {t.name: round(t.shape_bbox.bottom, 2) for t in group[:32] if t.shape_bbox}
            findings.append(
                Finding(
                    check_id="table-bottom-align",
                    severity=tc.bottom_align_severity,
                    slide=slide.slide_number,
                    shape=names,
                    shape_id=group[0].shape_id,
                    message=(
                        f"Side-by-side tables bottom edges differ by {spread:.1f} pt "
                        f"(tolerance {tol:.1f} pt)"
                    ),
                    details={"table_bottoms_pt": details_map, "spread_pt": round(spread, 2)},
                )
            )
    return findings


def evaluate_rendered_checks(
    deck: RenderedDeck,
    cfg: LintConfig,
    active_rendered_checks: set[str],
    budget: Budget | None = None,
) -> list[Finding]:
    """Evaluate all active Group B checks against a RenderedDeck payload."""
    findings = Findings()
    budget = budget or Budget()
    rendered_count = Budget()
    for slide in deck.slides:
        rendered_count.count_shapes(len(slide.shapes))
        snum = slide.slide_number
        if "rendered-bounds" in active_rendered_checks and not cfg.is_slide_exempt(
            "rendered-bounds", snum
        ):
            findings.extend(
                _check_rendered_bounds(slide, deck.slide_width_pt, deck.slide_height_pt, cfg)
            )
        if "rendered-overflow" in active_rendered_checks and not cfg.is_slide_exempt(
            "rendered-overflow", snum
        ):
            findings.extend(_check_rendered_overflow(slide, cfg))
        if "rendered-text-overlap" in active_rendered_checks and not cfg.is_slide_exempt(
            "rendered-text-overlap", snum
        ):
            findings.extend(_check_rendered_text_overlap(slide, cfg, budget))
        if "orphan-wrap" in active_rendered_checks and not cfg.is_slide_exempt(
            "orphan-wrap", snum
        ):
            findings.extend(_check_orphan_wrap(slide, cfg))
        if "unit-split" in active_rendered_checks and not cfg.is_slide_exempt("unit-split", snum):
            findings.extend(_check_unit_split(slide, cfg))
        if "table-bottom-align" in active_rendered_checks and not cfg.is_slide_exempt(
            "table-bottom-align", snum
        ):
            findings.extend(_check_table_bottom_align(slide, cfg, budget))
    return findings
