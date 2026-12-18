"""OpenXML geometry, transforms, placeholder inheritance, and slide model extraction."""

from __future__ import annotations

from dataclasses import dataclass, field
import math
import xml.etree.ElementTree as ET

from deckink.errors import PackageError
from deckink.limits import Budget
from deckink.opc import (
    NS_A,
    NS_P,
    NS_R,
    PptxPackage,
    REL_COMMENTS,
    REL_IMAGE,
    REL_MODERN_COMMENTS,
    REL_NOTES_SLIDE,
    REL_SLIDE_LAYOUT,
    REL_SLIDE_MASTER,
    REL_THEME,
    local_name,
    qn,
)

EMU_PER_PT = 12700.0


@dataclass(frozen=True)
class Rect:
    """Axis-aligned rectangle in points (origin at top-left of slide)."""

    left: float
    top: float
    width: float
    height: float

    @property
    def right(self) -> float:
        return self.left + self.width

    @property
    def bottom(self) -> float:
        return self.top + self.height

    @property
    def area(self) -> float:
        return max(0.0, self.width) * max(0.0, self.height)

    def overlap_x(self, other: Rect) -> float:
        return min(self.right, other.right) - max(self.left, other.left)

    def overlap_y(self, other: Rect) -> float:
        return min(self.bottom, other.bottom) - max(self.top, other.top)

    def contains(self, other: Rect, tol: float = 0.5) -> bool:
        return (
            self.left <= other.left + tol
            and self.top <= other.top + tol
            and self.right >= other.right - tol
            and self.bottom >= other.bottom - tol
        )


@dataclass(frozen=True)
class AffineTransform:
    """Map local EMU coordinates to slide points with a 2x3 matrix."""

    a: float = 1 / EMU_PER_PT
    b: float = 0
    c: float = 0
    d: float = 1 / EMU_PER_PT
    tx: float = 0
    ty: float = 0

    def point(self, x: float, y: float) -> tuple[float, float]:
        px = self.a * x + self.c * y + self.tx
        py = self.b * x + self.d * y + self.ty
        if not math.isfinite(px) or not math.isfinite(py):
            raise PackageError("Invalid transformed coordinates")
        return px, py

    def compose(self, xf: RawXfrm, *, group: bool = False) -> AffineTransform:
        """Scale the child space, flip and rotate about the parent box center."""
        sx = sy = 1.0
        if group:
            if xf.ch_cx:
                sx = xf.cx / xf.ch_cx
            if xf.ch_cy:
                sy = xf.cy / xf.ch_cy
        if xf.flip_h:
            sx = -sx
        if xf.flip_v:
            sy = -sy
        angle = math.radians(xf.rot_deg % 360)
        cos, sin = math.cos(angle), math.sin(angle)
        a = sx * (self.a * cos + self.c * sin)
        b = sx * (self.b * cos + self.d * sin)
        c = sy * (self.c * cos - self.a * sin)
        d = sy * (self.d * cos - self.b * sin)
        x, y = self.point(xf.x + xf.cx / 2, xf.y + xf.cy / 2)
        ox = (xf.ch_x or 0) if group else 0
        oy = (xf.ch_y or 0) if group else 0
        mx = ox + ((xf.ch_cx or xf.cx) if group else xf.cx) / 2
        my = oy + ((xf.ch_cy or xf.cy) if group else xf.cy) / 2
        return AffineTransform(a, b, c, d, x - a * mx - c * my, y - b * mx - d * my)


@dataclass(frozen=True)
class RawXfrm:
    """Raw DrawingML transform attributes in EMU and degrees."""

    x: float
    y: float
    cx: float
    cy: float
    rot_deg: float = 0.0
    ch_x: float | None = None
    ch_y: float | None = None
    ch_cx: float | None = None
    ch_cy: float | None = None
    flip_h: bool = False
    flip_v: bool = False


def percentage(raw: str) -> float:
    """DrawingML stores either thousandths of a percent or a percent string."""
    try:
        value = float(raw[:-1]) / 100 if raw.endswith("%") else float(raw) / 100000
    except ValueError as exc:
        raise PackageError(f"Invalid percentage: {raw!r}") from exc
    if not math.isfinite(value):
        raise PackageError("Non-finite percentage")
    return value


def parse_xfrm(xfrm_el: ET.Element | None) -> RawXfrm | None:
    """Parse an a:xfrm element into EMU coordinates and rotation degrees."""
    if xfrm_el is None:
        return None
    off = xfrm_el.find(qn(NS_A, "off"))
    ext = xfrm_el.find(qn(NS_A, "ext"))
    if off is None or ext is None:
        raise PackageError("Missing transform offset or extent")
    ch_off = xfrm_el.find(qn(NS_A, "chOff"))
    ch_ext = xfrm_el.find(qn(NS_A, "chExt"))
    if (ch_off is None) != (ch_ext is None):
        raise PackageError("Incomplete child transform")
    try:
        x, y = int(off.attrib["x"]), int(off.attrib["y"])
        cx, cy = int(ext.attrib["cx"]), int(ext.attrib["cy"])
        rot_deg = int(xfrm_el.get("rot", "0")) / 60000
        ch_x = ch_y = ch_cx = ch_cy = None
        if ch_off is not None and ch_ext is not None:
            ch_x, ch_y = int(ch_off.attrib["x"]), int(ch_off.attrib["y"])
            ch_cx, ch_cy = int(ch_ext.attrib["cx"]), int(ch_ext.attrib["cy"])
        if min(cx, cy, ch_cx or 0, ch_cy or 0) < 0:
            raise PackageError("Negative shape extent")
        if any(abs(v) > 2**63 for v in [x, y, cx, cy, ch_x or 0, ch_y or 0, ch_cx or 0, ch_cy or 0]):
            raise PackageError("Coordinate out of range")
    except (KeyError, ValueError, OverflowError) as exc:
        raise PackageError("Invalid shape transform") from exc

    return RawXfrm(
        x=x,
        y=y,
        cx=cx,
        cy=cy,
        rot_deg=rot_deg,
        flip_h=xfrm_el.get("flipH") in ("1", "true"),
        flip_v=xfrm_el.get("flipV") in ("1", "true"),
        ch_x=ch_x,
        ch_y=ch_y,
        ch_cx=ch_cx,
        ch_cy=ch_cy,
    )


def _extract_ph_info(elem: ET.Element) -> tuple[str | None, str | None, bool]:
    """Extract (placeholder_type, placeholder_idx, is_placeholder) from a shape element."""
    for nv_tag in ("nvSpPr", "nvPicPr", "nvGraphicFramePr", "nvCxnSpPr"):
        nv = elem.find(qn(NS_P, nv_tag))
        if nv is not None:
            nv_pr = nv.find(qn(NS_P, "nvPr"))
            if nv_pr is not None:
                ph = nv_pr.find(qn(NS_P, "ph"))
                if ph is not None:
                    idx = ph.get("idx", "0")
                    if not idx.isascii() or not idx.isdigit() or len(idx) > 32 or int(idx) > 0xFFFFFFFF:
                        raise PackageError("Invalid placeholder index")
                    return ph.get("type", "obj"), str(int(idx)), True
    return None, None, False


def _extract_cnvpr(elem: ET.Element) -> tuple[str, str]:
    """Return (shape_id, shape_name) from cNvPr."""
    for nv_tag in ("nvSpPr", "nvPicPr", "nvGraphicFramePr", "nvCxnSpPr", "nvGrpSpPr"):
        nv = elem.find(qn(NS_P, nv_tag))
        if nv is not None:
            cnv = nv.find(qn(NS_P, "cNvPr"))
            if cnv is not None:
                return cnv.attrib.get("id", ""), cnv.attrib.get("name", "")
    return "", ""


def _extract_shape_xfrm(elem: ET.Element) -> RawXfrm | None:
    tag = local_name(elem.tag)
    if tag == "graphicFrame":
        return parse_xfrm(elem.find(qn(NS_P, "xfrm")))
    sp_pr = elem.find(qn(NS_P, "spPr"))
    if sp_pr is not None:
        return parse_xfrm(sp_pr.find(qn(NS_A, "xfrm")))
    return None


@dataclass
class PlaceholderEntry:
    """Placeholder shape entry from a slide layout or slide master."""

    ph_type: str | None
    ph_idx: str | None
    xfrm: RawXfrm | None
    tx_body: ET.Element | None


class PlaceholderIndex:
    """Lookup table for placeholder geometry and text styles in a layout/master."""

    def __init__(self, entries: list[PlaceholderEntry] | None = None) -> None:
        self.entries: list[PlaceholderEntry] = entries or []

    @classmethod
    def from_part(cls, root: ET.Element, role: str) -> PlaceholderIndex:
        sp_tree = root.find(f"{qn(NS_P, 'cSld')}/{qn(NS_P, 'spTree')}")
        if root.tag != qn(NS_P, role) or sp_tree is None:
            raise PackageError(f"Invalid {role} root or shape tree")

        entries: list[PlaceholderEntry] = []
        for child in sp_tree:
            tag = local_name(child.tag)
            if tag not in ("sp", "pic", "graphicFrame"):
                continue
            ph_type, ph_idx, is_ph = _extract_ph_info(child)
            if not is_ph:
                continue
            xfrm = _extract_shape_xfrm(child)
            tx_body = child.find(qn(NS_P, "txBody"))
            entries.append(
                PlaceholderEntry(ph_type=ph_type, ph_idx=ph_idx, xfrm=xfrm, tx_body=tx_body)
            )
        return cls(entries)

    def find(self, ph_type: str | None, ph_idx: str | None) -> PlaceholderEntry | None:
        """Slide placeholders inherit by index (default zero)."""
        candidates = [e for e in self.entries if (e.ph_idx or "0") == (ph_idx or "0")]
        return next((e for e in candidates if e.ph_type == ph_type),
                    candidates[0] if candidates and (ph_idx not in (None, "0") or ph_type == "obj") else None)

    def master_for(self, ph_type: str | None) -> PlaceholderEntry | None:
        """Layout placeholders match master roles, regardless of layout index."""
        alias = {"ctrTitle": "title", "subTitle": "body", "obj": "body", None: "body",
                 "chart": "body", "tbl": "body", "pic": "body", "media": "body"}
        role = alias.get(ph_type, ph_type)
        return next((e for e in self.entries if e.ph_type == role), None)


@dataclass(frozen=True)
class CropRect:
    """DrawingML a:srcRect crop fractions (0.0 to 1.0; negative values indicate outset)."""

    left: float = 0.0
    top: float = 0.0
    right: float = 0.0
    bottom: float = 0.0


@dataclass(frozen=True)
class PictureData:
    """Metadata for a p:pic shape."""

    rel_id: str | None
    target_part: str | None
    crop: CropRect
    fill: CropRect
    has_border: bool
    border_width_pt: float | None


@dataclass(frozen=True)
class TableCellData:
    """Single cell inside a DrawingML table."""

    row_index: int
    col_index: int
    fill_key: str | None
    h_merge: bool
    v_merge: bool
    tx_body: ET.Element | None


@dataclass(frozen=True)
class TableData:
    """Extracted DrawingML table structure."""

    row_count: int
    col_count: int
    rows: list[list[TableCellData]]


@dataclass
class ShapeData:
    """Normalized representation of a shape on a slide."""

    shape_id: str
    name: str
    kind: str  # "shape", "picture", "table", "connector", "graphic_frame"
    z_order: int
    bbox: Rect | None
    unrotated_size: tuple[float, float] | None
    rotation_deg: float
    group_path: tuple[str, ...]
    is_placeholder: bool
    placeholder_type: str | None
    placeholder_idx: str | None
    font_ref_idx: str | None
    tx_body: ET.Element | None
    picture: PictureData | None = None
    table: TableData | None = None
    has_fill: bool = False
    has_text: bool = False
    is_decorative_frame: bool = False
    segment: tuple[tuple[float, float], tuple[float, float]] | None = None


@dataclass(frozen=True)
class CommentData:
    """Comment attached to a slide (legacy or modern)."""

    author_id: str | None
    text: str
    resolved: bool
    modern: bool


@dataclass
class SlideData:
    """Extracted static data for one slide."""

    slide_number: int
    part_path: str
    slide_width_pt: float
    slide_height_pt: float
    shapes: list[ShapeData]
    comments: list[CommentData]
    notes_text: str
    layout_placeholders: PlaceholderIndex
    master_placeholders: PlaceholderIndex
    master_tx_styles: ET.Element | None
    theme_root: ET.Element | None
    pres_default_text_style: ET.Element | None


def _parse_border(sp_pr: ET.Element | None) -> tuple[bool, float | None]:
    if sp_pr is None:
        return False, None
    ln = sp_pr.find(qn(NS_A, "ln"))
    if ln is None:
        return False, None
    if ln.find(qn(NS_A, "noFill")) is not None:
        return False, None
    has_paint = (
        ln.find(qn(NS_A, "solidFill")) is not None
        or ln.find(qn(NS_A, "gradFill")) is not None
        or ln.find(qn(NS_A, "pattFill")) is not None
    )
    raw_w = ln.attrib.get("w")
    if not has_paint and raw_w is None:
        return False, None
    width_emu = 9525.0  # 0.75 pt default line width
    if raw_w is not None:
        try:
            width_emu = float(raw_w)
        except ValueError:
            width_emu = 9525.0
    if width_emu <= 0:
        return False, 0.0
    if not has_paint:
        # Line width specified without explicit fill or noFill (may inherit theme line)
        return True, width_emu / EMU_PER_PT
    return True, width_emu / EMU_PER_PT


def _shape_has_fill(sp_pr: ET.Element | None) -> bool:
    if sp_pr is None:
        return False
    if sp_pr.find(qn(NS_A, "noFill")) is not None:
        return False
    return (
        sp_pr.find(qn(NS_A, "solidFill")) is not None
        or sp_pr.find(qn(NS_A, "gradFill")) is not None
        or sp_pr.find(qn(NS_A, "pattFill")) is not None
        or sp_pr.find(qn(NS_A, "blipFill")) is not None
    )


def _extract_font_ref_idx(elem: ET.Element) -> str | None:
    style = elem.find(qn(NS_P, "style"))
    if style is None:
        return None
    font_ref = style.find(qn(NS_A, "fontRef"))
    if font_ref is None:
        return None
    return font_ref.attrib.get("idx")


def _extract_cell_fill(tc: ET.Element) -> str | None:
    tc_pr = tc.find(qn(NS_A, "tcPr"))
    if tc_pr is None:
        return None
    if tc_pr.find(qn(NS_A, "noFill")) is not None:
        return "none"
    solid = tc_pr.find(qn(NS_A, "solidFill"))
    if solid is not None:
        srgb = solid.find(qn(NS_A, "srgbClr"))
        if srgb is not None and "val" in srgb.attrib:
            return f"srgb:{srgb.attrib['val'].upper()}"
        scheme = solid.find(qn(NS_A, "schemeClr"))
        if scheme is not None and "val" in scheme.attrib:
            return f"scheme:{scheme.attrib['val']}"
        prst = solid.find(qn(NS_A, "prstClr"))
        if prst is not None and "val" in prst.attrib:
            return f"prst:{prst.attrib['val']}"
        return "solid:other"
    if tc_pr.find(qn(NS_A, "gradFill")) is not None:
        return "grad"
    if tc_pr.find(qn(NS_A, "pattFill")) is not None:
        return "patt"
    return None


def _parse_table(tbl_el: ET.Element) -> TableData:
    rows: list[list[TableCellData]] = []
    max_cols = 0
    for r_idx, tr in enumerate(tbl_el.findall(qn(NS_A, "tr"))):
        row_cells: list[TableCellData] = []
        for c_idx, tc in enumerate(tr.findall(qn(NS_A, "tc"))):
            h_merge = tc.attrib.get("hMerge") in ("1", "true")
            v_merge = tc.attrib.get("vMerge") in ("1", "true")
            fill_key = _extract_cell_fill(tc)
            tx_body = tc.find(qn(NS_A, "txBody"))
            row_cells.append(
                TableCellData(
                    row_index=r_idx,
                    col_index=c_idx,
                    fill_key=fill_key,
                    h_merge=h_merge,
                    v_merge=v_merge,
                    tx_body=tx_body,
                )
            )
        max_cols = max(max_cols, len(row_cells))
        rows.append(row_cells)
    return TableData(row_count=len(rows), col_count=max_cols, rows=rows)


def _extract_plain_text(tx_body: ET.Element | None) -> str:
    if tx_body is None:
        return ""
    paras: list[str] = []
    for p_el in tx_body.findall(qn(NS_A, "p")):
        parts: list[str] = []
        for child in p_el:
            cname = local_name(child.tag)
            if cname in ("r", "fld"):
                t_el = child.find(qn(NS_A, "t"))
                if t_el is not None and t_el.text:
                    parts.append(t_el.text)
            elif cname == "br":
                parts.append("\n")
        paras.append("".join(parts))
    return "\n".join(paras)


def _extract_comments(pkg: PptxPackage, slide_rels: dict) -> list[CommentData]:
    comments: list[CommentData] = []
    seen_parts: set[str] = set()
    for rel in slide_rels.values():
        if rel.external:
            continue
        is_legacy = rel.rel_type == REL_COMMENTS
        is_modern = rel.rel_type == REL_MODERN_COMMENTS or (
            "comments" in rel.rel_type.lower() and not is_legacy
        )
        if not is_legacy and not is_modern:
            continue
        if rel.target in seen_parts or not pkg.has_part(rel.target):
            continue
        seen_parts.add(rel.target)
        root = pkg.read_xml(rel.target)
        for el in root.iter():
            if local_name(el.tag) != "cm":
                continue
            status = (el.attrib.get("status") or "").strip().lower()
            resolved = status in ("resolved", "closed")
            author_id = el.attrib.get("authorId")
            # Legacy comment text sits in p:text; modern comment text sits in txBody/a:p/a:r/a:t
            text_parts: list[str] = []
            for child in el:
                cname = local_name(child.tag)
                if cname == "text" and child.text:
                    text_parts.append(child.text)
                elif cname == "txBody":
                    body_txt = _extract_plain_text(child)
                    if body_txt:
                        text_parts.append(body_txt)
            comments.append(
                CommentData(
                    author_id=author_id,
                    text=" ".join(" ".join(text_parts).split()),
                    resolved=resolved,
                    modern=is_modern or ("2018" in el.tag),
                )
            )
    return comments


def _extract_notes_text(pkg: PptxPackage, slide_rels: dict) -> str:
    for rel in slide_rels.values():
        if rel.external or rel.rel_type != REL_NOTES_SLIDE:
            continue
        if not pkg.has_part(rel.target):
            continue
        root = pkg.read_xml(rel.target)
        c_sld = root.find(qn(NS_P, "cSld"))
        if c_sld is None:
            continue
        sp_tree = c_sld.find(qn(NS_P, "spTree"))
        if sp_tree is None:
            continue
        chunks: list[str] = []
        for sp in sp_tree.iter(qn(NS_P, "sp")):
            ph_type, _, is_ph = _extract_ph_info(sp)
            if is_ph and ph_type in ("sldImg", "sldNum", "dt", "ftr", "hdr"):
                continue
            txt = _extract_plain_text(sp.find(qn(NS_P, "txBody"))).strip()
            if txt:
                chunks.append(txt)
        for cell in sp_tree.iter(qn(NS_A, "tc")):
            text = _extract_plain_text(cell.find(qn(NS_A, "txBody"))).strip()
            if text:
                chunks.append(text)
        return "\n".join(chunks)
    return ""


def _resolve_xfrm_with_placeholders(
    elem: ET.Element,
    ph_type: str | None,
    ph_idx: str | None,
    is_ph: bool,
    layout_ph: PlaceholderIndex,
    master_ph: PlaceholderIndex,
) -> RawXfrm | None:
    xfrm = _extract_shape_xfrm(elem)
    if xfrm is not None:
        return xfrm
    if not is_ph:
        return None
    layout_entry = layout_ph.find(ph_type, ph_idx)
    if layout_entry is not None and layout_entry.xfrm is not None:
        return layout_entry.xfrm
    master_entry = master_ph.master_for(layout_entry.ph_type if layout_entry else ph_type)
    if master_entry is not None and master_entry.xfrm is not None:
        return master_entry.xfrm
    return None


def _parse_picture_data(elem: ET.Element, slide_rels: dict) -> PictureData:
    blip_fill = elem.find(qn(NS_P, "blipFill"))
    rel_id: str | None = None
    target_part: str | None = None
    def rect(el: ET.Element | None) -> CropRect:
        if el is None:
            return CropRect()
        return CropRect(*(percentage(el.get(k, "0")) for k in ("l", "t", "r", "b")))

    crop = fill = CropRect()

    if blip_fill is not None:
        blip = blip_fill.find(qn(NS_A, "blip"))
        if blip is not None:
            rel_id = blip.attrib.get(qn(NS_R, "embed"))
            if rel_id and rel_id in slide_rels and not slide_rels[rel_id].external:
                target_part = slide_rels[rel_id].target
        crop = rect(blip_fill.find(qn(NS_A, "srcRect")))
        fill = rect(blip_fill.find(f"{qn(NS_A, 'stretch')}/{qn(NS_A, 'fillRect')}"))

    has_border, border_width_pt = _parse_border(elem.find(qn(NS_P, "spPr")))
    return PictureData(
        rel_id=rel_id,
        target_part=target_part,
        crop=crop,
        fill=fill,
        has_border=has_border,
        border_width_pt=border_width_pt,
    )


def _walk_shape_tree(
    container: ET.Element,
    transform: AffineTransform,
    group_path: tuple[str, ...],
    slide_rels: dict,
    layout_ph: PlaceholderIndex,
    master_ph: PlaceholderIndex,
    out_shapes: list[ShapeData],
    budget: Budget,
) -> None:
    for child in container:
        tag = local_name(child.tag)
        if tag == "grpSp":
            if len(group_path) >= 64:
                raise PackageError("Group nesting depth limit exceeded (64)")
            grp_id, _ = _extract_cnvpr(child)
            grp_pr = child.find(qn(NS_P, "grpSpPr"))
            xfrm = parse_xfrm(grp_pr.find(qn(NS_A, "xfrm")) if grp_pr is not None else None)
            budget.count_shapes()
            child_tx = transform.compose(xfrm, group=True) if xfrm else transform
            _walk_shape_tree(
                child,
                child_tx,
                group_path + (grp_id or f"grp_{len(group_path)}",),
                slide_rels,
                layout_ph,
                master_ph,
                out_shapes,
                budget,
            )
            continue

        if tag not in ("sp", "pic", "graphicFrame", "cxnSp"):
            continue

        budget.count_shapes()
        shape_id, shape_name = _extract_cnvpr(child)
        ph_type, ph_idx, is_ph = _extract_ph_info(child)
        xfrm = _resolve_xfrm_with_placeholders(
            child, ph_type, ph_idx, is_ph, layout_ph, master_ph
        )

        bbox: Rect | None = None
        unrotated_size: tuple[float, float] | None = None
        rot_deg = 0.0
        if xfrm is not None:
            tx = transform.compose(xfrm)
            corners = [tx.point(u, v) for u in (0, xfrm.cx) for v in (0, xfrm.cy)]
            xs, ys = zip(*corners)
            bbox = Rect(min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys))
            unrotated_size = (math.dist(corners[0], corners[2]), math.dist(corners[0], corners[1]))
            rot_deg = xfrm.rot_deg

        z_order = len(out_shapes)
        if tag == "sp":
            tx_body = child.find(qn(NS_P, "txBody"))
            sp_pr = child.find(qn(NS_P, "spPr"))
            geom = sp_pr.find(qn(NS_A, "prstGeom")) if sp_pr is not None else None
            is_line = geom is not None and geom.get("prst") in ("line", "lineInv")
            has_fill = _shape_has_fill(sp_pr)
            plain_txt = _extract_plain_text(tx_body).strip()
            out_shapes.append(
                ShapeData(
                    shape_id=shape_id,
                    name=shape_name or f"Shape {shape_id}",
                    kind="shape",
                    segment=((corners[1], corners[2]) if geom.get("prst") == "lineInv"
                             else (corners[0], corners[3])) if is_line and xfrm is not None else None,
                    z_order=z_order,
                    bbox=bbox,
                    unrotated_size=unrotated_size,
                    rotation_deg=rot_deg,
                    group_path=group_path,
                    is_placeholder=is_ph,
                    placeholder_type=ph_type,
                    placeholder_idx=ph_idx,
                    font_ref_idx=_extract_font_ref_idx(child),
                    tx_body=tx_body,
                    has_fill=has_fill,
                    has_text=bool(plain_txt),
                    is_decorative_frame=(not plain_txt and (has_fill or _parse_border(sp_pr)[0])),
                )
            )
        elif tag == "pic":
            pic_data = _parse_picture_data(child, slide_rels)
            out_shapes.append(
                ShapeData(
                    shape_id=shape_id,
                    name=shape_name or f"Picture {shape_id}",
                    kind="picture",
                    z_order=z_order,
                    bbox=bbox,
                    unrotated_size=unrotated_size,
                    rotation_deg=rot_deg,
                    group_path=group_path,
                    is_placeholder=is_ph,
                    placeholder_type=ph_type,
                    placeholder_idx=ph_idx,
                    font_ref_idx=None,
                    tx_body=None,
                    picture=pic_data,
                )
            )
        elif tag == "cxnSp":
            out_shapes.append(
                ShapeData(
                    shape_id=shape_id,
                    name=shape_name or f"Connector {shape_id}",
                    kind="connector",
                    segment=(corners[0], corners[3]) if xfrm is not None else None,
                    z_order=z_order,
                    bbox=bbox,
                    unrotated_size=unrotated_size,
                    rotation_deg=rot_deg,
                    group_path=group_path,
                    is_placeholder=is_ph,
                    placeholder_type=ph_type,
                    placeholder_idx=ph_idx,
                    font_ref_idx=None,
                    tx_body=None,
                )
            )
        elif tag == "graphicFrame":
            tbl_el = child.find(f".//{qn(NS_A, 'tbl')}")
            if tbl_el is not None:
                tbl_data = _parse_table(tbl_el)
                table_has_text = any(
                    bool(_extract_plain_text(cell.tx_body).strip())
                    for row in tbl_data.rows
                    for cell in row
                )
                out_shapes.append(
                    ShapeData(
                        shape_id=shape_id,
                        name=shape_name or f"Table {shape_id}",
                        kind="table",
                        z_order=z_order,
                        bbox=bbox,
                        unrotated_size=unrotated_size,
                        rotation_deg=rot_deg,
                        group_path=group_path,
                        is_placeholder=is_ph,
                        placeholder_type=ph_type,
                        placeholder_idx=ph_idx,
                        font_ref_idx=None,
                        tx_body=None,
                        table=tbl_data,
                        has_text=table_has_text,
                    )
                )
            else:
                out_shapes.append(
                    ShapeData(
                        shape_id=shape_id,
                        name=shape_name or f"Graphic {shape_id}",
                        kind="graphic_frame",
                        z_order=z_order,
                        bbox=bbox,
                        unrotated_size=unrotated_size,
                        rotation_deg=rot_deg,
                        group_path=group_path,
                        is_placeholder=is_ph,
                        placeholder_type=ph_type,
                        placeholder_idx=ph_idx,
                        font_ref_idx=None,
                        tx_body=None,
                    )
                )


def load_slide_data(
    pkg: PptxPackage,
    slide_number: int,
    slide_part: str,
    slide_width_pt: float,
    slide_height_pt: float,
    pres_root: ET.Element,
    layout_cache: dict[str, PlaceholderIndex],
    master_cache: dict[str, tuple[PlaceholderIndex, ET.Element | None, ET.Element | None]],
    budget: Budget | None = None,
) -> SlideData:
    """Parse one slide and its inherited layout, master, theme, comments, and notes."""
    slide_root = pkg.read_xml(slide_part)
    sp_tree = slide_root.find(f"{qn(NS_P, 'cSld')}/{qn(NS_P, 'spTree')}")
    if slide_root.tag != qn(NS_P, "sld") or sp_tree is None:
        raise PackageError(f"Invalid slide root or shape tree in {slide_part}")
    slide_rels = pkg.read_rels(slide_part)

    layout_part: str | None = None
    for rel in slide_rels.values():
        if not rel.external and rel.rel_type == REL_SLIDE_LAYOUT and pkg.has_part(rel.target):
            layout_part = rel.target
            break

    layout_ph = PlaceholderIndex([])
    master_ph = PlaceholderIndex([])
    master_tx_styles: ET.Element | None = None
    theme_root: ET.Element | None = None

    if layout_part is not None:
        if layout_part not in layout_cache:
            layout_cache[layout_part] = PlaceholderIndex.from_part(pkg.read_xml(layout_part), "sldLayout")
        layout_ph = layout_cache[layout_part]

        layout_rels = pkg.read_rels(layout_part)
        master_part: str | None = None
        for rel in layout_rels.values():
            if not rel.external and rel.rel_type == REL_SLIDE_MASTER and pkg.has_part(rel.target):
                master_part = rel.target
                break

        if master_part is not None:
            if master_part not in master_cache:
                m_root = pkg.read_xml(master_part)
                m_ph = PlaceholderIndex.from_part(m_root, "sldMaster")
                m_tx_styles = m_root.find(qn(NS_P, "txStyles"))
                m_theme: ET.Element | None = None
                for mrel in pkg.read_rels(master_part).values():
                    if not mrel.external and mrel.rel_type == REL_THEME and pkg.has_part(mrel.target):
                        m_theme = pkg.read_xml(mrel.target)
                        break
                master_cache[master_part] = (m_ph, m_tx_styles, m_theme)
            master_ph, master_tx_styles, theme_root = master_cache[master_part]

    if theme_root is None:
        # Fallback to presentation-level theme relationship if present
        for prel in pkg.read_rels("ppt/presentation.xml").values():
            if not prel.external and prel.rel_type == REL_THEME and pkg.has_part(prel.target):
                theme_root = pkg.read_xml(prel.target)
                break

    shapes: list[ShapeData] = []
    _walk_shape_tree(sp_tree, AffineTransform(), (), slide_rels, layout_ph,
                     master_ph, shapes, budget or Budget())

    comments = _extract_comments(pkg, slide_rels)
    notes_text = _extract_notes_text(pkg, slide_rels)
    pres_default_text_style = pres_root.find(qn(NS_P, "defaultTextStyle"))

    return SlideData(
        slide_number=slide_number,
        part_path=slide_part,
        slide_width_pt=slide_width_pt,
        slide_height_pt=slide_height_pt,
        shapes=shapes,
        comments=comments,
        notes_text=notes_text,
        layout_placeholders=layout_ph,
        master_placeholders=master_ph,
        master_tx_styles=master_tx_styles,
        theme_root=theme_root,
        pres_default_text_style=pres_default_text_style,
    )
