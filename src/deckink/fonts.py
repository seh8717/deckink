"""OpenXML typography resolution: theme fonts and inherited font sizes/families."""

from __future__ import annotations

from dataclasses import dataclass
import xml.etree.ElementTree as ET

from deckink.geometry import PlaceholderIndex, percentage
from deckink.opc import NS_A, NS_P, local_name, qn

DEFAULT_FALLBACK_FONT_PT = 18.0


@dataclass(frozen=True)
class ThemeFonts:
    """Resolved major/minor font scheme from a slide theme."""

    major_latin: str | None = None
    major_ea: str | None = None
    major_cs: str | None = None
    minor_latin: str | None = None
    minor_ea: str | None = None
    minor_cs: str | None = None

    supplemental: tuple[tuple[str, str, str], ...] = ()

    def resolve_token(self, typeface: str | None, language: str = "") -> str | None:
        if not typeface:
            return None
        lang = language.lower().replace("_", "-")
        script = {"ko": "Hang", "ja": "Jpan", "ar": "Arab", "he": "Hebr",
                  "hi": "Deva", "th": "Thai"}.get(lang.split("-")[0])
        if lang.startswith("zh"):
            script = "Hant" if lang in ("zh-tw", "zh-hk", "zh-mo", "zh-hant") else "Hans"
        extra = next((face for prefix, key, face in self.supplemental
                      if key == script and typeface.startswith(prefix)), None)
        mapping = {
            "+mj-lt": self.major_latin,
            "+mj-ea": self.major_ea or extra,
            "+mj-cs": self.major_cs or extra,
            "+mn-lt": self.minor_latin,
            "+mn-ea": self.minor_ea or extra,
            "+mn-cs": self.minor_cs or extra,
        }
        if typeface in mapping:
            return mapping[typeface]
        return typeface


def parse_theme_fonts(theme_root: ET.Element | None) -> ThemeFonts:
    """Parse a:fontScheme from ppt/theme/themeN.xml."""
    if theme_root is None:
        return ThemeFonts()
    font_scheme = theme_root.find(f".//{qn(NS_A, 'fontScheme')}")
    if font_scheme is None:
        return ThemeFonts()

    def _get(group_tag: str, script_tag: str) -> str | None:
        grp = font_scheme.find(qn(NS_A, group_tag))
        if grp is None:
            return None
        el = grp.find(qn(NS_A, script_tag))
        if el is None:
            return None
        val = (el.attrib.get("typeface") or "").strip()
        return val or None

    return ThemeFonts(
        supplemental=tuple(
            (prefix, node.get("script", ""), node.get("typeface", "").strip())
            for group, prefix in (("majorFont", "+mj-"), ("minorFont", "+mn-"))
            for node in font_scheme.findall(f"{qn(NS_A, group)}/{qn(NS_A, 'font')}")
        ),
        major_latin=_get("majorFont", "latin"),
        major_ea=_get("majorFont", "ea"),
        major_cs=_get("majorFont", "cs"),
        minor_latin=_get("minorFont", "latin"),
        minor_ea=_get("minorFont", "ea"),
        minor_cs=_get("minorFont", "cs"),
    )


@dataclass(frozen=True)
class ResolvedRun:
    """Single text run with resolved font size (pt) and font family."""

    text: str
    font_size_pt: float
    size_source: str
    font_family: str | None
    family_source: str
    autofit_scale: float = 1.0
    additional_families: tuple[str | None, ...] = ()


@dataclass(frozen=True)
class StyleContext:
    """Inheritance context for resolving text runs on a slide."""

    theme_fonts: ThemeFonts
    layout_placeholders: PlaceholderIndex
    master_placeholders: PlaceholderIndex
    master_tx_styles: ET.Element | None
    pres_default_text_style: ET.Element | None


def _rpr_size_pt(rpr: ET.Element | None) -> float | None:
    if rpr is None:
        return None
    raw = rpr.attrib.get("sz")
    if raw is None:
        return None
    try:
        val = float(raw) / 100.0
    except ValueError:
        return None
    return val if val > 0 else None


def _scripts(text: str) -> list[str]:
    """Select the DrawingML font slots used by the text, preserving order."""
    slots = []
    for char in text:
        if char.isspace():
            continue
        code = ord(char)
        if (0x1100 <= code <= 0x11FF or 0x2E80 <= code <= 0xA4CF
                or 0xAC00 <= code <= 0xD7AF or 0xF900 <= code <= 0xFAFF
                or 0xFF00 <= code <= 0xFFEF or 0x20000 <= code <= 0x323AF):
            slot = "ea"
        elif 0x590 <= code <= 0xEFF or 0xFB1D <= code <= 0xFEFC:
            slot = "cs"
        else:
            slot = "latin"
        if slot not in slots:
            slots.append(slot)
    return slots or ["latin"]


def _resolve_family(slot, chain, font_ref, theme):
    lang = next((node.get("lang") for _, node in chain if node.get("lang")), "")
    for source, rpr in chain:
        node = rpr.find(qn(NS_A, slot))
        if node is not None and node.get("typeface", "").strip():
            return theme.resolve_token(node.get("typeface").strip(), lang), source
    suffix = "lt" if slot == "latin" else slot
    if font_ref in ("major", "minor"):
        prefix = "+mj-" if font_ref == "major" else "+mn-"
        return theme.resolve_token(prefix + suffix, lang), "shape_fontRef"
    if theme.minor_latin:
        return theme.resolve_token("+mn-" + suffix, lang), "theme_default"
    return None, "unresolved"


def _list_style_rpr(style_container: ET.Element | None, level: int) -> ET.Element | None:
    """Return a:defRPr for a 0-based paragraph level from an a:lstStyle or txStyle container."""
    if style_container is None:
        return None
    lvl_tag = qn(NS_A, f"lvl{min(max(level, 0), 8) + 1}pPr")
    lvl_ppr = style_container.find(lvl_tag)
    if lvl_ppr is not None:
        def_rpr = lvl_ppr.find(qn(NS_A, "defRPr"))
        if def_rpr is not None:
            # A level overrides only the properties it specifies.
            base = style_container.find(f"{qn(NS_A, 'defPPr')}/{qn(NS_A, 'defRPr')}")
            if base is None:
                return def_rpr
            merged = ET.Element(def_rpr.tag, {**base.attrib, **def_rpr.attrib})
            merged.extend(def_rpr)
            merged.extend(child for child in base if def_rpr.find(child.tag) is None)
            return merged
    def_ppr = style_container.find(qn(NS_A, "defPPr"))
    if def_ppr is not None:
        return def_ppr.find(qn(NS_A, "defRPr"))
    return None


def _placeholder_rpr(ph_tx_body: ET.Element | None, level: int) -> list[ET.Element]:
    """Return candidate rPr elements from a layout/master placeholder txBody."""
    candidates: list[ET.Element] = []
    if ph_tx_body is None:
        return candidates
    lst_style = ph_tx_body.find(qn(NS_A, "lstStyle"))
    rpr = _list_style_rpr(lst_style, level)
    if rpr is not None:
        candidates.append(rpr)
    # Some templates place default formatting on the placeholder's first paragraph
    first_p = ph_tx_body.find(qn(NS_A, "p"))
    if first_p is not None:
        ppr = first_p.find(qn(NS_A, "pPr"))
        if ppr is not None:
            def_rpr = ppr.find(qn(NS_A, "defRPr"))
            if def_rpr is not None:
                candidates.append(def_rpr)
        end_rpr = first_p.find(qn(NS_A, "endParaRPr"))
        if end_rpr is not None:
            candidates.append(end_rpr)
    return candidates


def _master_tx_style_container(
    master_tx_styles: ET.Element | None,
    ph_type: str | None,
    is_placeholder: bool,
) -> ET.Element | None:
    if master_tx_styles is None:
        return None
    if is_placeholder:
        if ph_type in ("title", "ctrTitle"):
            return master_tx_styles.find(qn(NS_P, "titleStyle"))
        if ph_type in ("body", "subTitle", "obj", None):
            return master_tx_styles.find(qn(NS_P, "bodyStyle"))
    return master_tx_styles.find(qn(NS_P, "otherStyle"))


def _get_autofit_font_scale(tx_body: ET.Element) -> float:
    body_pr = tx_body.find(qn(NS_A, "bodyPr"))
    if body_pr is None:
        return 1.0
    norm = body_pr.find(qn(NS_A, "normAutofit"))
    if norm is None:
        return 1.0
    raw = norm.attrib.get("fontScale")
    if raw is None:
        return 1.0
    scale = percentage(raw)
    return scale if scale > 0 else 1.0


def extract_resolved_runs(
    tx_body: ET.Element | None,
    *,
    is_placeholder: bool,
    ph_type: str | None,
    ph_idx: str | None,
    font_ref_idx: str | None,
    ctx: StyleContext,
) -> list[ResolvedRun]:
    """Extract all text runs from tx_body with inherited font sizes and families."""
    if tx_body is None:
        return []

    autofit_scale = _get_autofit_font_scale(tx_body)
    shape_lst_style = tx_body.find(qn(NS_A, "lstStyle"))

    layout_entry = ctx.layout_placeholders.find(ph_type, ph_idx) if is_placeholder else None
    role = layout_entry.ph_type if layout_entry else ph_type
    master_entry = ctx.master_placeholders.master_for(role) if is_placeholder else None
    master_style_el = _master_tx_style_container(ctx.master_tx_styles, role, is_placeholder)

    results: list[ResolvedRun] = []
    for p_el in tx_body.findall(qn(NS_A, "p")):
        ppr = p_el.find(qn(NS_A, "pPr"))
        level = 0
        para_def_rpr: ET.Element | None = None
        if ppr is not None:
            raw_lvl = ppr.attrib.get("lvl")
            if raw_lvl is not None:
                try:
                    level = int(raw_lvl)
                except ValueError:
                    level = 0
            para_def_rpr = ppr.find(qn(NS_A, "defRPr"))

        # Build ordered inheritance chain of (source_label, rPr element)
        inherited_chain: list[tuple[str, ET.Element]] = []
        if para_def_rpr is not None:
            inherited_chain.append(("paragraph", para_def_rpr))

        shape_rpr = _list_style_rpr(shape_lst_style, level)
        if shape_rpr is not None:
            inherited_chain.append(("shape_lstStyle", shape_rpr))

        if layout_entry is not None:
            for rpr in _placeholder_rpr(layout_entry.tx_body, level):
                inherited_chain.append(("layout_placeholder", rpr))

        if master_entry is not None:
            for rpr in _placeholder_rpr(master_entry.tx_body, level):
                inherited_chain.append(("master_placeholder", rpr))

        master_tx_rpr = _list_style_rpr(master_style_el, level)
        if master_tx_rpr is not None:
            inherited_chain.append(("master_txStyles", master_tx_rpr))

        pres_rpr = _list_style_rpr(ctx.pres_default_text_style, level)
        if pres_rpr is not None:
            inherited_chain.append(("presentation_default", pres_rpr))

        for child in p_el:
            cname = local_name(child.tag)
            if cname not in ("r", "fld"):
                continue
            t_el = child.find(qn(NS_A, "t"))
            text = (t_el.text or "") if t_el is not None else ""
            if not text:
                continue

            run_rpr = child.find(qn(NS_A, "rPr"))
            full_chain: list[tuple[str, ET.Element]] = []
            if run_rpr is not None:
                full_chain.append(("run", run_rpr))
            full_chain.extend(inherited_chain)

            # Resolve font size
            resolved_size: float | None = None
            size_source = "ooxml_fallback"
            for src, rpr in full_chain:
                sz = _rpr_size_pt(rpr)
                if sz is not None:
                    resolved_size = sz
                    size_source = src
                    break
            if resolved_size is None:
                resolved_size = DEFAULT_FALLBACK_FONT_PT
            effective_size = resolved_size * autofit_scale

            # Resolve font family
            families = [_resolve_family(slot, full_chain, font_ref_idx, ctx.theme_fonts)
                        for slot in _scripts(text)]
            resolved_family, family_source = families[0]
            results.append(
                ResolvedRun(
                    text=text,
                    font_size_pt=effective_size,
                    size_source=size_source,
                    font_family=resolved_family,
                    family_source=family_source,
                    additional_families=tuple(value for value, _ in families[1:]),
                    autofit_scale=autofit_scale,
                )
            )

    return results
