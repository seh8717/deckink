"""Stdlib-only raster image header parser (PNG, JPEG+EXIF, GIF, BMP, TIFF)."""

from __future__ import annotations

from dataclasses import dataclass
import struct

_EXIF_SWAP_ORIENTATIONS = frozenset({5, 6, 7, 8})
_JPEG_SOF_MARKERS = frozenset(
    {
        0xC0,
        0xC1,
        0xC2,
        0xC3,
        0xC5,
        0xC6,
        0xC7,
        0xC9,
        0xCA,
        0xCB,
        0xCD,
        0xCE,
        0xCF,
    }
)
_JPEG_STANDALONE_MARKERS = frozenset({0x01, 0xD0, 0xD1, 0xD2, 0xD3, 0xD4, 0xD5, 0xD6, 0xD7, 0xD8})


@dataclass(frozen=True)
class ImageDimensions:
    """Parsed pixel dimensions of an embedded image part."""

    width: int | None
    height: int | None
    fmt: str
    orientation: int | None = None
    skipped_reason: str | None = None

    @property
    def ok(self) -> bool:
        return self.width is not None and self.height is not None and self.width > 0 and self.height > 0


def _read_tiff_ifd_tags(
    blob: bytes, wanted_tags: frozenset[int]
) -> dict[int, int]:
    """Parse IFD0 scalar integer tags (SHORT/LONG) from a TIFF header blob."""
    if len(blob) < 8:
        return {}
    endian_marker = blob[0:2]
    if endian_marker == b"II":
        endian = "<"
    elif endian_marker == b"MM":
        endian = ">"
    else:
        return {}

    magic, ifd_offset = struct.unpack(endian + "HI", blob[2:8])
    if magic != 42:
        return {}
    if ifd_offset < 8 or ifd_offset + 2 > len(blob):
        return {}

    entry_count = struct.unpack(endian + "H", blob[ifd_offset : ifd_offset + 2])[0]
    entry_count = min(entry_count, 512)
    pos = ifd_offset + 2
    values: dict[int, int] = {}

    for _ in range(entry_count):
        if pos + 12 > len(blob):
            break
        tag, field_type, count = struct.unpack(endian + "HHI", blob[pos : pos + 8])
        raw_val = blob[pos + 8 : pos + 12]
        pos += 12
        if tag not in wanted_tags or count < 1:
            continue
        if field_type == 3:  # SHORT (2 bytes)
            values[tag] = struct.unpack(endian + "H", raw_val[:2])[0]
        elif field_type == 4:  # LONG (4 bytes)
            values[tag] = struct.unpack(endian + "I", raw_val)[0]
        elif field_type == 1:  # BYTE (1 byte)
            values[tag] = raw_val[0]

    return values


def _parse_png(data: bytes) -> ImageDimensions:
    if len(data) < 24 or data[12:16] != b"IHDR":
        return ImageDimensions(None, None, "png", skipped_reason="malformed PNG header")
    width, height = struct.unpack(">II", data[16:24])
    if width <= 0 or height <= 0:
        return ImageDimensions(None, None, "png", skipped_reason="invalid PNG dimensions")
    return ImageDimensions(width, height, "png")


def _parse_gif(data: bytes) -> ImageDimensions:
    if len(data) < 10:
        return ImageDimensions(None, None, "gif", skipped_reason="truncated GIF header")
    width, height = struct.unpack("<HH", data[6:10])
    if width <= 0 or height <= 0:
        return ImageDimensions(None, None, "gif", skipped_reason="invalid GIF dimensions")
    return ImageDimensions(width, height, "gif")


def _parse_bmp(data: bytes) -> ImageDimensions:
    if len(data) < 22:
        return ImageDimensions(None, None, "bmp", skipped_reason="truncated BMP header")
    dib_size = struct.unpack("<I", data[14:18])[0]
    if dib_size == 12:
        width, height = struct.unpack("<HH", data[18:22])
    elif dib_size >= 40 and len(data) >= 26:
        width, raw_height = struct.unpack("<ii", data[18:26])
        height = abs(raw_height)
    else:
        return ImageDimensions(None, None, "bmp", skipped_reason="unsupported BMP DIB header")
    if width <= 0 or height <= 0:
        return ImageDimensions(None, None, "bmp", skipped_reason="invalid BMP dimensions")
    return ImageDimensions(width, height, "bmp")


def _parse_tiff(data: bytes) -> ImageDimensions:
    tags = _read_tiff_ifd_tags(data, frozenset({0x0100, 0x0101, 0x0112}))
    width = tags.get(0x0100)
    height = tags.get(0x0101)
    orientation = tags.get(0x0112)
    if width is None or height is None or width <= 0 or height <= 0:
        return ImageDimensions(None, None, "tiff", orientation, skipped_reason="missing TIFF dimension tags")
    if orientation in _EXIF_SWAP_ORIENTATIONS:
        width, height = height, width
    return ImageDimensions(width, height, "tiff", orientation=orientation)


def _parse_jpeg(data: bytes) -> ImageDimensions:
    pos = 2
    n = len(data)
    width: int | None = None
    height: int | None = None
    orientation: int | None = None

    while pos < n:
        # Advance to next 0xFF marker prefix
        if data[pos] != 0xFF:
            pos += 1
            continue
        while pos < n and data[pos] == 0xFF:
            pos += 1
        if pos >= n:
            break
        marker = data[pos]
        pos += 1

        if marker == 0xD9 or marker == 0xDA:  # EOI or SOS (entropy-coded stream starts)
            break
        if marker == 0x00 or marker in _JPEG_STANDALONE_MARKERS:
            continue

        if pos + 2 > n:
            break
        seg_len = struct.unpack(">H", data[pos : pos + 2])[0]
        if seg_len < 2 or pos + seg_len > n:
            break
        payload = data[pos + 2 : pos + seg_len]
        pos += seg_len

        if marker == 0xE1 and orientation is None and payload.startswith(b"Exif\x00\x00"):
            tags = _read_tiff_ifd_tags(payload[6:], frozenset({0x0112}))
            if 0x0112 in tags:
                orientation = tags[0x0112]
        elif marker in _JPEG_SOF_MARKERS and width is None:
            if len(payload) >= 5:
                h_raw, w_raw = struct.unpack(">HH", payload[1:5])
                if w_raw > 0 and h_raw > 0:
                    width, height = w_raw, h_raw

        if width is not None and orientation is not None:
            break

    if width is None or height is None:
        return ImageDimensions(None, None, "jpeg", orientation, skipped_reason="JPEG SOF header not found")
    if orientation in _EXIF_SWAP_ORIENTATIONS:
        width, height = height, width
    return ImageDimensions(width, height, "jpeg", orientation=orientation)


def parse_image_dimensions(data: bytes, filename: str = "") -> ImageDimensions:
    """Parse pixel dimensions from image bytes using standard library only.

    Supports PNG, JPEG (including EXIF orientation), GIF, BMP, and TIFF.
    Unknown or unsupported formats return skipped_reason instead of raising.
    """
    if not data:
        return ImageDimensions(None, None, "unknown", skipped_reason="empty image payload")
    if data.startswith(b"\x89PNG\r\n\x1a\n"):
        return _parse_png(data)
    if data.startswith(b"\xff\xd8"):
        return _parse_jpeg(data)
    if data.startswith((b"GIF87a", b"GIF89a")):
        return _parse_gif(data)
    if data.startswith(b"BM"):
        return _parse_bmp(data)
    if len(data) >= 4 and (data[:4] == b"II\x2a\x00" or data[:4] == b"MM\x00\x2a"):
        return _parse_tiff(data)

    ext = filename.rsplit(".", 1)[-1].lower() if "." in filename else "unknown"
    return ImageDimensions(
        None,
        None,
        ext,
        skipped_reason=f"unsupported image format ({ext})",
    )
