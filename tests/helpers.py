"""Synthetic deck and raster image builders for deckink tests (stdlib-only)."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
import struct
from xml.sax.saxutils import escape
import zipfile
import zlib

EMU_PER_PT = 12700


def pt(value: float) -> int:
    return int(round(value * EMU_PER_PT))


# ---------------------------------------------------------------------------
# Minimal valid raster image header/file builders (pure stdlib)
# ---------------------------------------------------------------------------


def _png_chunk(chunk_type: bytes, data: bytes) -> bytes:
    crc = zlib.crc32(chunk_type + data) & 0xFFFFFFFF
    return struct.pack(">I", len(data)) + chunk_type + data + struct.pack(">I", crc)


def make_png(width: int, height: int) -> bytes:
    """Create a minimal valid 1-color RGB PNG with exact pixel dimensions."""
    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    # 1 filter byte + 3*width bytes per row (compressed tiny for solid zero)
    raw = (b"\x00" + b"\x00" * (width * 3)) * height
    idat = zlib.compress(raw, level=1)
    return (
        b"\x89PNG\r\n\x1a\n"
        + _png_chunk(b"IHDR", ihdr)
        + _png_chunk(b"IDAT", idat)
        + _png_chunk(b"IEND", b"")
    )


def make_gif(width: int, height: int) -> bytes:
    """Create a minimal valid GIF89a header."""
    return b"GIF89a" + struct.pack("<HHBBB", width, height, 0x00, 0, 0) + b"\x3b"


def make_bmp(width: int, height: int, *, top_down: bool = False) -> bytes:
    """Create a minimal valid BMP header (BITMAPINFOHEADER)."""
    h_val = -height if top_down else height
    dib = struct.pack("<IiiHHIIiiII", 40, width, h_val, 1, 24, 0, 0, 2835, 2835, 0, 0)
    file_hdr = b"BM" + struct.pack("<IHHI", 14 + len(dib), 0, 0, 14 + len(dib))
    return file_hdr + dib


def make_tiff(
    width: int, height: int, *, orientation: int | None = None, little_endian: bool = True
) -> bytes:
    """Create a minimal valid TIFF IFD0 header."""
    endian = "<" if little_endian else ">"
    marker = b"II" if little_endian else b"MM"
    entries: list[tuple[int, int, int, int]] = [
        (0x0100, 4, 1, width),  # ImageWidth (LONG)
        (0x0101, 4, 1, height),  # ImageLength (LONG)
    ]
    if orientation is not None:
        entries.append((0x0112, 3, 1, orientation))  # Orientation (SHORT)

    header = marker + struct.pack(endian + "HI", 42, 8)
    ifd = struct.pack(endian + "H", len(entries))
    for tag, ftype, count, val in entries:
        if ftype == 3:
            val_bytes = struct.pack(endian + "H", val) + b"\x00\x00"
        else:
            val_bytes = struct.pack(endian + "I", val)
        ifd += struct.pack(endian + "HHI", tag, ftype, count) + val_bytes
    ifd += struct.pack(endian + "I", 0)
    return header + ifd


def make_jpeg(width: int, height: int, *, exif_orientation: int | None = None) -> bytes:
    """Create a minimal JPEG marker stream with SOF0 and optional EXIF orientation."""
    out = bytearray(b"\xff\xd8")
    if exif_orientation is not None:
        # Build little-endian TIFF header inside APP1 Exif payload
        tiff = (
            b"II"
            + struct.pack("<HI", 42, 8)
            + struct.pack("<H", 1)
            + struct.pack("<HHI", 0x0112, 3, 1)
            + struct.pack("<H", exif_orientation)
            + b"\x00\x00"
            + struct.pack("<I", 0)
        )
        payload = b"Exif\x00\x00" + tiff
        out += b"\xff\xe1" + struct.pack(">H", len(payload) + 2) + payload
    # SOF0 segment: precision=8, height, width, components=3
    sof = struct.pack(">BHHB", 8, height, width, 3) + b"\x01\x11\x00\x02\x11\x00\x03\x11\x00"
    out += b"\xff\xc0" + struct.pack(">H", len(sof) + 2) + sof
    out += b"\xff\xd9"
    return bytes(out)


def make_svg() -> bytes:
    return b'<svg xmlns="http://www.w3.org/2000/svg" width="100" height="100"></svg>'


# ---------------------------------------------------------------------------
# OpenXML / PPTX synthetic package builder (pure stdlib)
# ---------------------------------------------------------------------------


def xml_run(
    text: str, *, size_pt: float | None = None, font: str | None = None
) -> str:
    attrs = f' sz="{int(round(size_pt * 100))}"' if size_pt is not None else ""
    latin = f'<a:latin typeface="{escape(font)}"/>' if font else ""
    rpr = f"<a:rPr{attrs}>{latin}</a:rPr>" if (attrs or latin) else ""
    return f"<a:r>{rpr}<a:t>{escape(text)}</a:t></a:r>"


def xml_paragraph(
    runs: list[str],
    *,
    level: int | None = None,
    def_size_pt: float | None = None,
    def_font: str | None = None,
) -> str:
    ppr_parts: list[str] = []
    if def_size_pt is not None or def_font is not None:
        attrs = f' sz="{int(round(def_size_pt * 100))}"' if def_size_pt is not None else ""
        latin = f'<a:latin typeface="{escape(def_font)}"/>' if def_font else ""
        ppr_parts.append(f"<a:defRPr{attrs}>{latin}</a:defRPr>")
    lvl_attr = f' lvl="{level}"' if level is not None else ""
    ppr = f"<a:pPr{lvl_attr}>{''.join(ppr_parts)}</a:pPr>" if (lvl_attr or ppr_parts) else ""
    return f"<a:p>{ppr}{''.join(runs)}</a:p>"


def xml_lst_style(levels: dict[int, tuple[float | None, str | None]]) -> str:
    items: list[str] = []
    for lvl, (sz, font) in sorted(levels.items()):
        attrs = f' sz="{int(round(sz * 100))}"' if sz is not None else ""
        latin = f'<a:latin typeface="{escape(font)}"/>' if font else ""
        items.append(f"<a:lvl{lvl + 1}pPr><a:defRPr{attrs}>{latin}</a:defRPr></a:lvl{lvl + 1}pPr>")
    return f"<a:lstStyle>{''.join(items)}</a:lstStyle>"


def xml_xfrm(
    left_pt: float,
    top_pt: float,
    width_pt: float,
    height_pt: float,
    *,
    rot_deg: float = 0.0,
    tag: str = "a:xfrm",
) -> str:
    rot_attr = f' rot="{int(round(rot_deg * 60000))}"' if abs(rot_deg) > 1e-6 else ""
    return (
        f"<{tag}{rot_attr}>"
        f'<a:off x="{pt(left_pt)}" y="{pt(top_pt)}"/>'
        f'<a:ext cx="{pt(width_pt)}" cy="{pt(height_pt)}"/>'
        f"</{tag}>"
    )


def xml_shape(
    shape_id: int,
    name: str,
    *,
    bbox: tuple[float, float, float, float] | None = (50, 50, 300, 100),
    rot_deg: float = 0.0,
    paragraphs: list[str] | None = None,
    lst_style_xml: str = "",
    autofit_scale: int | None = None,
    ph_type: str | None = None,
    ph_idx: str | None = None,
    is_ph: bool = False,
    fill_rgb: str | None = None,
    border_pt: float | None = None,
    font_ref_idx: str | None = None,
) -> str:
    ph_xml = ""
    if is_ph or ph_type is not None or ph_idx is not None:
        t_attr = f' type="{escape(ph_type)}"' if ph_type is not None else ""
        i_attr = f' idx="{escape(ph_idx)}"' if ph_idx is not None else ""
        ph_xml = f"<p:ph{t_attr}{i_attr}/>"

    sp_pr_inner = ""
    if bbox is not None:
        sp_pr_inner += xml_xfrm(*bbox, rot_deg=rot_deg)
    sp_pr_inner += '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    if fill_rgb is not None:
        sp_pr_inner += f'<a:solidFill><a:srgbClr val="{fill_rgb}"/></a:solidFill>'
    if border_pt is not None:
        sp_pr_inner += (
            f'<a:ln w="{pt(border_pt)}"><a:solidFill><a:srgbClr val="333333"/></a:solidFill></a:ln>'
        )

    style_xml = ""
    if font_ref_idx is not None:
        style_xml = (
            '<p:style><a:lnRef idx="0"><a:schemeClr val="tx1"/></a:lnRef>'
            '<a:fillRef idx="0"><a:schemeClr val="tx1"/></a:fillRef>'
            '<a:effectRef idx="0"><a:schemeClr val="tx1"/></a:effectRef>'
            f'<a:fontRef idx="{escape(font_ref_idx)}">'
            f'<a:schemeClr val="tx1"/></a:fontRef></p:style>'
        )

    tx_body = ""
    if paragraphs is not None or lst_style_xml or autofit_scale is not None:
        body_pr = (
            f'<a:bodyPr><a:normAutofit fontScale="{autofit_scale}"/></a:bodyPr>'
            if autofit_scale is not None
            else "<a:bodyPr/>"
        )
        p_xml = "".join(paragraphs) if paragraphs else "<a:p/>"
        tx_body = f"<p:txBody>{body_pr}{lst_style_xml or '<a:lstStyle/>'}{p_xml}</p:txBody>"

    return (
        "<p:sp>"
        f'<p:nvSpPr><p:cNvPr id="{shape_id}" name="{escape(name)}"/>'
        f"<p:cNvSpPr/><p:nvPr>{ph_xml}</p:nvPr></p:nvSpPr>"
        f"<p:spPr>{sp_pr_inner}</p:spPr>"
        f"{style_xml}"
        f"{tx_body}"
        "</p:sp>"
    )


def xml_picture(
    shape_id: int,
    name: str,
    rel_id: str,
    bbox: tuple[float, float, float, float],
    *,
    rot_deg: float = 0.0,
    crop: tuple[int, int, int, int] | None = None,
    border_pt: float | None = None,
    no_fill_border: bool = False,
) -> str:
    src_rect = ""
    if crop is not None:
        l, t, r, b = crop
        src_rect = f'<a:srcRect l="{l}" t="{t}" r="{r}" b="{b}"/>'
    ln_xml = ""
    if no_fill_border:
        ln_xml = "<a:ln><a:noFill/></a:ln>"
    elif border_pt is not None:
        ln_xml = (
            f'<a:ln w="{pt(border_pt)}"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'
        )
    return (
        "<p:pic>"
        f'<p:nvPicPr><p:cNvPr id="{shape_id}" name="{escape(name)}"/>'
        "<p:cNvPicPr/><p:nvPr/></p:nvPicPr>"
        f'<p:blipFill><a:blip r:embed="{escape(rel_id)}"/>{src_rect}'
        "<a:stretch><a:fillRect/></a:stretch></p:blipFill>"
        f"<p:spPr>{xml_xfrm(*bbox, rot_deg=rot_deg)}"
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{ln_xml}</p:spPr>'
        "</p:pic>"
    )


def xml_group(
    group_id: int,
    name: str,
    off_ext: tuple[float, float, float, float],
    ch_off_ext: tuple[float, float, float, float],
    children_xml: list[str],
) -> str:
    x, y, cx, cy = off_ext
    chx, chy, chcx, chcy = ch_off_ext
    return (
        "<p:grpSp>"
        f'<p:nvGrpSpPr><p:cNvPr id="{group_id}" name="{escape(name)}"/>'
        "<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>"
        "<p:grpSpPr><a:xfrm>"
        f'<a:off x="{pt(x)}" y="{pt(y)}"/>'
        f'<a:ext cx="{pt(cx)}" cy="{pt(cy)}"/>'
        f'<a:chOff x="{pt(chx)}" y="{pt(chy)}"/>'
        f'<a:chExt cx="{pt(chcx)}" cy="{pt(chcy)}"/>'
        "</a:xfrm></p:grpSpPr>"
        f"{''.join(children_xml)}"
        "</p:grpSp>"
    )


def xml_table(
    shape_id: int,
    name: str,
    bbox: tuple[float, float, float, float],
    rows: list[list[tuple[str, str | None, float | None, str | None]]],
    *,
    h_merge_cells: set[tuple[int, int]] | None = None,
) -> str:
    """Build a DrawingML table graphicFrame.

    Each cell tuple is (text, fill_rgb_or_none, font_size_pt, font_name).
    """
    h_merge_cells = h_merge_cells or set()
    tr_xml: list[str] = []
    for r_idx, row in enumerate(rows):
        tc_xml: list[str] = []
        for c_idx, (txt, fill_rgb, sz_pt, font) in enumerate(row):
            merge_attr = ' hMerge="1"' if (r_idx, c_idx) in h_merge_cells else ""
            run = xml_run(txt, size_pt=sz_pt, font=font) if txt else ""
            p = f"<a:p>{run}</a:p>"
            if fill_rgb == "NONE":
                tc_pr = "<a:tcPr><a:noFill/></a:tcPr>"
            elif fill_rgb is not None:
                tc_pr = f'<a:tcPr><a:solidFill><a:srgbClr val="{fill_rgb}"/></a:solidFill></a:tcPr>'
            else:
                tc_pr = "<a:tcPr/>"
            tc_xml.append(
                f"<a:tc{merge_attr}><a:txBody><a:bodyPr/><a:lstStyle/>{p}</a:txBody>{tc_pr}</a:tc>"
            )
        tr_xml.append(f'<a:tr h="{pt(30)}">{"".join(tc_xml)}</a:tr>')

    cols = max((len(r) for r in rows), default=1)
    grid = "".join(f'<a:gridCol w="{pt(bbox[2] / max(cols, 1))}"/>' for _ in range(cols))
    return (
        "<p:graphicFrame>"
        f'<p:nvGraphicFramePr><p:cNvPr id="{shape_id}" name="{escape(name)}"/>'
        "<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>"
        f"{xml_xfrm(*bbox, tag='p:xfrm')}"
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        f"<a:tbl><a:tblPr/><a:tblGrid>{grid}</a:tblGrid>{''.join(tr_xml)}</a:tbl>"
        "</a:graphicData></a:graphic>"
        "</p:graphicFrame>"
    )


def xml_connector(
    shape_id: int, name: str, bbox: tuple[float, float, float, float]
) -> str:
    return (
        "<p:cxnSp>"
        f'<p:nvCxnSpPr><p:cNvPr id="{shape_id}" name="{escape(name)}"/>'
        "<p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>"
        f"<p:spPr>{xml_xfrm(*bbox)}"
        '<a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr>'
        "</p:cxnSp>"
    )


@dataclass
class SlideSpec:
    shapes_xml: list[str] = field(default_factory=list)
    media: dict[str, tuple[str, bytes]] = field(default_factory=dict)  # rId -> (filename, bytes)
    legacy_comments: list[str] = field(default_factory=list)
    modern_comments: list[tuple[str, str]] = field(default_factory=list)  # (text, status)
    notes_text: str | None = None


def _theme(major: str, minor: str) -> str:
    colors = dict(dk1="000000", lt1="FFFFFF", dk2="202830", lt2="EEEEEE",
                  accent1="205080", accent2="A05020", accent3="609030", accent4="705090",
                  accent5="308090", accent6="D08020", hlink="0000FF", folHlink="800080")
    palette = "".join(f'<a:{key}><a:srgbClr val="{val}"/></a:{key}>' for key, val in colors.items())
    fonts = "".join(f'<a:{key}Font><a:latin typeface="{escape(face)}"/><a:ea typeface=""/>'
                    f'<a:cs typeface=""/></a:{key}Font>' for key, face in [("major", major), ("minor", minor)])
    fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    lines = "".join(f'<a:ln w="{width}">{fill}<a:prstDash val="solid"/></a:ln>'
                    for width in (6350, 12700, 19050))
    effects = "<a:effectStyle><a:effectLst/></a:effectStyle>" * 3
    return ('<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Synthetic">'
            f'<a:themeElements><a:clrScheme name="Colors">{palette}</a:clrScheme>'
            f'<a:fontScheme name="Fonts">{fonts}</a:fontScheme><a:fmtScheme name="Styles">'
            f'<a:fillStyleLst>{fill * 3}</a:fillStyleLst><a:lnStyleLst>{lines}</a:lnStyleLst>'
            f'<a:effectStyleLst>{effects}</a:effectStyleLst><a:bgFillStyleLst>{fill * 3}</a:bgFillStyleLst>'
            '</a:fmtScheme></a:themeElements></a:theme>')


_COLOR_MAP = ('<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" '
              'accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" '
              'accent6="accent6" hlink="hlink" folHlink="folHlink"/>')


def _overrides(slides: list[SlideSpec]) -> str:
    mime = "application/vnd.openxmlformats-officedocument."
    types = {"theme/theme1": mime + "theme+xml", "slideMasters/slideMaster1": mime + "presentationml.slideMaster+xml",
             "slideLayouts/slideLayout1": mime + "presentationml.slideLayout+xml"}
    for i, slide in enumerate(slides, 1):
        types[f"slides/slide{i}"] = mime + "presentationml.slide+xml"
        if slide.notes_text is not None:
            types["notesMasters/notesMaster1"] = mime + "presentationml.notesMaster+xml"
            types[f"notesSlides/notesSlide{i}"] = mime + "presentationml.notesSlide+xml"
        if slide.legacy_comments:
            types[f"comments/comment{i}"] = mime + "presentationml.comments+xml"
            types["commentAuthors"] = mime + "presentationml.commentAuthors+xml"
        if slide.modern_comments:
            types[f"comments/modernComment{i}"] = "application/vnd.ms-powerpoint.comments+xml"
    return "".join(f'<Override PartName="/ppt/{part}.xml" ContentType="{kind}"/>' for part, kind in types.items())


class DeckBuilder:
    """Builds minimal, standards-compliant synthetic .pptx files in pure stdlib."""

    def __init__(
        self,
        *,
        width_pt: float = 960.0,
        height_pt: float = 540.0,
        major_font: str = "Calibri Light",
        minor_font: str = "Calibri",
        layout_shapes_xml: list[str] | None = None,
        master_shapes_xml: list[str] | None = None,
        master_tx_styles_xml: str | None = None,
        pres_default_style_xml: str | None = None,
    ) -> None:
        self.width_pt = width_pt
        self.height_pt = height_pt
        self.major_font = major_font
        self.minor_font = minor_font
        self.layout_shapes_xml = layout_shapes_xml or []
        self.master_shapes_xml = master_shapes_xml or []
        self.master_tx_styles_xml = master_tx_styles_xml
        self.pres_default_style_xml = pres_default_style_xml
        self.slides: list[SlideSpec] = []

    def add_slide(self, spec: SlideSpec | None = None) -> SlideSpec:
        s = spec or SlideSpec()
        self.slides.append(s)
        return s

    def write(self, path: Path) -> Path:
        ns_decl = (
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
        )
        with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(
                "[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Default Extension="png" ContentType="image/png"/>'
                '<Default Extension="jpg" ContentType="image/jpeg"/>'
                '<Default Extension="gif" ContentType="image/gif"/>'
                '<Default Extension="bmp" ContentType="image/bmp"/>'
                '<Default Extension="tif" ContentType="image/tiff"/>'
                '<Default Extension="svg" ContentType="image/svg+xml"/>'
                '<Override PartName="/ppt/presentation.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
                f"{_overrides(self.slides)}</Types>",
            )
            zf.writestr(
                "_rels/.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
                "</Relationships>",
            )

            zf.writestr("ppt/theme/theme1.xml", _theme(self.major_font, self.minor_font))

            # Master
            tx_styles = self.master_tx_styles_xml or (
                "<p:txStyles>"
                '<p:titleStyle><a:lvl1pPr><a:defRPr sz="3200"/></a:lvl1pPr></p:titleStyle>'
                '<p:bodyStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:bodyStyle>'
                '<p:otherStyle><a:lvl1pPr><a:defRPr sz="1600"/></a:lvl1pPr></p:otherStyle>'
                "</p:txStyles>"
            )
            zf.writestr(
                "ppt/slideMasters/slideMaster1.xml",
                f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f"<p:sldMaster {ns_decl}><p:cSld><p:spTree>"
                '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                "<p:grpSpPr/>"
                f"{''.join(self.master_shapes_xml)}"
                f"</p:spTree></p:cSld>{_COLOR_MAP}"
                '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId2"/></p:sldLayoutIdLst>'
                f"{tx_styles}</p:sldMaster>",
            )
            zf.writestr(
                "ppt/slideMasters/_rels/slideMaster1.xml.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
                "</Relationships>",
            )

            # Layout
            zf.writestr(
                "ppt/slideLayouts/slideLayout1.xml",
                f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<p:sldLayout {ns_decl} type="blank" preserve="1"><p:cSld><p:spTree>'
                '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                "<p:grpSpPr/>"
                f"{''.join(self.layout_shapes_xml)}"
                "</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>",
            )
            zf.writestr(
                "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
                "</Relationships>",
            )

            # Slides
            pres_rels: list[str] = [
                '<Relationship Id="rIdMaster" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
            ]
            rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
            rel_start = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            notes_list = ""
            if any(s.notes_text is not None for s in self.slides):
                pres_rels.append(f'<Relationship Id="rIdNotesMaster" Type="{rel}notesMaster" Target="notesMasters/notesMaster1.xml"/>')
                notes_list = '<p:notesMasterIdLst><p:notesMasterId r:id="rIdNotesMaster"/></p:notesMasterIdLst>'
                zf.writestr("ppt/notesMasters/notesMaster1.xml",
                            f'<p:notesMaster {ns_decl}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/>'
                            '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>'
                            f'{_COLOR_MAP}</p:notesMaster>')
                zf.writestr("ppt/notesMasters/_rels/notesMaster1.xml.rels",
                            f'{rel_start}<Relationship Id="rId1" Type="{rel}theme" Target="../theme/theme1.xml"/></Relationships>')
            if any(s.legacy_comments for s in self.slides):
                pres_rels.append(f'<Relationship Id="rIdAuthors" Type="{rel}commentAuthors" Target="commentAuthors.xml"/>')
                zf.writestr("ppt/commentAuthors.xml", f'<p:cmAuthorLst {ns_decl}><p:cmAuthor id="1" '
                            'name="Reviewer" initials="R" lastIdx="1" clrIdx="0"/></p:cmAuthorLst>')
            sld_ids: list[str] = []
            media_written: set[str] = set()

            for idx, slide in enumerate(self.slides, start=1):
                rid = f"rIdSlide{idx}"
                pres_rels.append(
                    f'<Relationship Id="{rid}" '
                    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" '
                    f'Target="slides/slide{idx}.xml"/>'
                )
                sld_ids.append(f'<p:sldId id="{255 + idx}" r:id="{rid}"/>')

                zf.writestr(
                    f"ppt/slides/slide{idx}.xml",
                    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    f"<p:sld {ns_decl}><p:cSld><p:spTree>"
                    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                    "<p:grpSpPr/>"
                    f"{''.join(slide.shapes_xml)}"
                    "</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>",
                )

                s_rels: list[str] = [
                    '<Relationship Id="rIdLayout" '
                    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" '
                    'Target="../slideLayouts/slideLayout1.xml"/>'
                ]
                for m_rid, (fname, data) in slide.media.items():
                    media_path = f"ppt/media/{fname}"
                    if media_path not in media_written:
                        zf.writestr(media_path, data)
                        media_written.add(media_path)
                    s_rels.append(
                        f'<Relationship Id="{escape(m_rid)}" '
                        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
                        f'Target="../media/{escape(fname)}"/>'
                    )

                if slide.legacy_comments:
                    c_path = f"ppt/comments/comment{idx}.xml"
                    cms = "".join(
                        f'<p:cm authorId="1" idx="{i}"><p:pos x="0" y="0"/><p:text>{escape(txt)}</p:text></p:cm>'
                        for i, txt in enumerate(slide.legacy_comments, start=1)
                    )
                    zf.writestr(
                        c_path,
                        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        f"<p:cmLst {ns_decl}>{cms}</p:cmLst>",
                    )
                    s_rels.append(
                        '<Relationship Id="rIdCommLegacy" '
                        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" '
                        f'Target="../comments/comment{idx}.xml"/>'
                    )

                if slide.modern_comments:
                    mc_path = f"ppt/comments/modernComment{idx}.xml"
                    mcms = "".join(
                        f'<p188:cm authorId="2" status="{escape(status)}">'
                        f"<p188:txBody><a:bodyPr/><a:lstStyle/>"
                        f"<a:p><a:r><a:t>{escape(txt)}</a:t></a:r></a:p></p188:txBody></p188:cm>"
                        for txt, status in slide.modern_comments
                    )
                    zf.writestr(
                        mc_path,
                        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        '<p188:cmLst xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main" '
                        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                        f"{mcms}</p188:cmLst>",
                    )
                    s_rels.append(
                        '<Relationship Id="rIdCommModern" '
                        'Type="http://schemas.microsoft.com/office/2018/10/relationships/comments" '
                        f'Target="../comments/modernComment{idx}.xml"/>'
                    )

                if slide.notes_text is not None:
                    n_path = f"ppt/notesSlides/notesSlide{idx}.xml"
                    zf.writestr(f"ppt/notesSlides/_rels/notesSlide{idx}.xml.rels",
                                f'{rel_start}<Relationship Id="rId1" Type="{rel}slide" Target="../slides/slide{idx}.xml"/>'
                                f'<Relationship Id="rId2" Type="{rel}notesMaster" Target="../notesMasters/notesMaster1.xml"/></Relationships>')
                    body_sp = xml_shape(
                        2,
                        "Notes Placeholder",
                        bbox=(50, 100, 400, 200),
                        paragraphs=[xml_paragraph([xml_run(slide.notes_text)])],
                        ph_type="body",
                        is_ph=True,
                    )
                    num_sp = xml_shape(
                        3,
                        "Slide Number",
                        bbox=(400, 500, 40, 20),
                        paragraphs=[xml_paragraph([xml_run(str(idx))])],
                        ph_type="sldNum",
                        is_ph=True,
                    )
                    zf.writestr(
                        n_path,
                        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        f"<p:notes {ns_decl}><p:cSld><p:spTree>"
                        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                        f"<p:grpSpPr/>{body_sp}{num_sp}</p:spTree></p:cSld></p:notes>",
                    )
                    s_rels.append(
                        '<Relationship Id="rIdNotes" '
                        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" '
                        f'Target="../notesSlides/notesSlide{idx}.xml"/>'
                    )

                zf.writestr(
                    f"ppt/slides/_rels/slide{idx}.xml.rels",
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    f"{''.join(s_rels)}</Relationships>",
                )

            def_style = self.pres_default_style_xml or ""
            zf.writestr(
                "ppt/presentation.xml",
                f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f"<p:presentation {ns_decl}>"
                '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster"/></p:sldMasterIdLst>'
                f"{notes_list}<p:sldIdLst>{''.join(sld_ids)}</p:sldIdLst>"
                f'<p:sldSz cx="{pt(self.width_pt)}" cy="{pt(self.height_pt)}"/>'
                '<p:notesSz cx="6858000" cy="9144000"/>'
                f"{def_style}"
                "</p:presentation>",
            )
            zf.writestr(
                "ppt/_rels/presentation.xml.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f"{''.join(pres_rels)}</Relationships>",
            )
        return path
