"""Safe Open Packaging Conventions (OPC) reader for .pptx files."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import hashlib
import posixpath
import xml.etree.ElementTree as ET
import zipfile

from deckink.errors import PackageError

# OpenXML namespaces
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PR = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_P188 = "http://schemas.microsoft.com/office/powerpoint/2018/8/main"

REL_SLIDE_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
REL_SLIDE_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
REL_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
REL_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
REL_MODERN_COMMENTS = "http://schemas.microsoft.com/office/2018/10/relationships/comments"
REL_NOTES_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"

# Defensive zip / XML caps
MAX_ZIP_ENTRIES = 10_000
MAX_PART_BYTES = 50 * 1024 * 1024  # 50 MiB per member
MAX_XML_BYTES = 10 * 1024 * 1024  # 10 MiB per XML part
MAX_TOTAL_UNCOMPRESSED_BYTES = 256 * 1024 * 1024  # 256 MiB total
MAX_COMPRESSION_RATIO = 200.0
RATIO_CHECK_MIN_BYTES = 1024 * 1024  # Apply ratio guard above 1 MiB
_READ_CHUNK_BYTES = 65536

NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_BASE = NS_R + "/"
PRESENTATION_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"


def qn(ns: str, tag: str) -> str:
    """Build Clark-notation XML tag name."""
    return f"{{{ns}}}{tag}"


def local_name(tag: str) -> str:
    """Strip namespace URI from Clark-notation XML tag."""
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def _normalize_member_name(name: str) -> str:
    norm = name.replace("\\", "/").lstrip("/")
    if not norm or norm.endswith("/"):
        return norm
    parts = norm.split("/")
    if ".." in parts:
        raise PackageError(f"Unsafe path traversal entry in PPTX archive: {name!r}")
    return posixpath.normpath(norm)


class _SafeTree(ET.TreeBuilder):
    """Reject declarations after XML encoding detection and select supported markup."""

    def __init__(self, part: str) -> None:
        super().__init__()
        self.part = part
        self.namespaces: dict[str, list[str]] = {}
        self.supported: set[ET.Element] = set()

    def doctype(self, name, pubid, system):
        raise PackageError(f"XML DTD or ENTITY declaration is forbidden in part '{self.part}'")

    def start_ns(self, prefix, uri):
        self.namespaces.setdefault(prefix, []).append(uri)

    def end_ns(self, prefix):
        self.namespaces[prefix].pop()

    def start(self, tag, attrs):
        if self.part == "[Content_Types].xml" or self.part.endswith(".rels"):
            allowed = (("Types", "Default", "Override") if self.part == "[Content_Types].xml"
                       else ("Relationships", "Relationship"))
            ns = NS_CT if self.part == "[Content_Types].xml" else NS_PR
            if tag not in {qn(ns, name) for name in allowed}:
                raise PackageError(f"Unexpected OPC metadata element in {self.part}")
        elem = super().start(tag, attrs)
        if tag == qn(NS_MC, "Choice"):
            prefixes = attrs.get("Requires", "").split()
            if prefixes and all(self.namespaces.get(p) and self.namespaces[p][-1] in
                                (NS_P, NS_A, NS_R) for p in prefixes):
                self.supported.add(elem)
        return elem

    def end(self, tag):
        elem = super().end(tag)
        if tag == qn(NS_MC, "AlternateContent"):
            selected = next((c for c in elem if c in self.supported), None)
            if selected is None:
                selected = elem.find(qn(NS_MC, "Fallback"))
            if selected is None:
                raise PackageError(f"No supported AlternateContent branch in '{self.part}'")
            elem[:] = list(selected)
        elif any(c.tag == qn(NS_MC, "AlternateContent") for c in elem):
            elem[:] = [node for c in elem for node in
                       (c if c.tag == qn(NS_MC, "AlternateContent") else [c])]
        return elem


def parse_xml_bytes(raw: bytes, part_name: str) -> ET.Element:
    if len(raw) > MAX_XML_BYTES:
        raise PackageError(f"XML part '{part_name}' exceeds maximum allowed size ({MAX_XML_BYTES} bytes)")
    try:
        return ET.fromstring(raw, parser=ET.XMLParser(target=_SafeTree(part_name)))
    except (ET.ParseError, LookupError, ValueError) as exc:
        raise PackageError(f"Malformed XML in part '{part_name}': {exc}") from exc


@dataclass(frozen=True)
class Relationship:
    """Single OPC relationship entry."""

    rel_id: str
    rel_type: str
    target: str
    external: bool = False


def file_digest(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(_READ_CHUNK_BYTES), b""):
            digest.update(chunk)
    return digest.hexdigest()


class PptxPackage:
    """Read-only, bounded OPC archive wrapper for .pptx packages."""

    def __init__(
        self,
        path: Path,
        *,
        max_entries: int = MAX_ZIP_ENTRIES,
        max_part_bytes: int = MAX_PART_BYTES,
        max_xml_bytes: int = MAX_XML_BYTES,
        max_total_bytes: int = MAX_TOTAL_UNCOMPRESSED_BYTES,
    ) -> None:
        self.path = path
        self.max_entries = max_entries
        self.max_part_bytes = max_part_bytes
        self.max_xml_bytes = max_xml_bytes
        self.max_total_bytes = max_total_bytes
        self._zf: zipfile.ZipFile | None = None
        self._members: dict[str, zipfile.ZipInfo] = {}
        self._bytes_read: int = 0
        self._xml_cache: dict[str, ET.Element] = {}
        self._rels_cache: dict[str, dict[str, Relationship]] = {}

    def __enter__(self) -> PptxPackage:
        if not self.path.exists():
            raise PackageError(f"PPTX file not found: {self.path}")
        if not self.path.is_file():
            raise PackageError(f"PPTX path is not a file: {self.path}")
        try:
            zf = zipfile.ZipFile(self.path, "r")
        except (zipfile.BadZipFile, OSError) as exc:
            raise PackageError(f"Cannot open PPTX archive '{self.path}': {exc}") from exc

        self._zf = zf
        try:
            infos = zf.infolist()
            if len(infos) > self.max_entries:
                raise PackageError(
                    f"PPTX archive has too many entries ({len(infos)} > {self.max_entries})"
                )
            seen: set[str] = set()
            total_declared = 0
            for info in infos:
                if info.is_dir():
                    continue
                norm = _normalize_member_name(info.filename)
                if info.file_size > self.max_part_bytes:
                    raise PackageError(
                        f"Archive member '{norm}' exceeds maximum size "
                        f"({info.file_size} > {self.max_part_bytes} bytes)"
                    )
                if (
                    info.file_size > RATIO_CHECK_MIN_BYTES
                    and info.compress_size > 0
                    and (info.file_size / info.compress_size) > MAX_COMPRESSION_RATIO
                ):
                    raise PackageError(
                        f"Archive member '{norm}' has suspicious compression ratio "
                        f"({info.file_size / info.compress_size:.1f}x)"
                    )
                total_declared += info.file_size
                if total_declared > self.max_total_bytes:
                    raise PackageError(
                        f"PPTX archive uncompressed size exceeds limit "
                        f"({total_declared} > {self.max_total_bytes} bytes)"
                    )
                if norm.casefold() in seen:
                    raise PackageError(f"Duplicate package member: {norm}")
                seen.add(norm.casefold())
                self._members[norm] = info
        except Exception:
            zf.close()
            self._zf = None
            raise
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        if self._zf is not None:
            self._zf.close()
            self._zf = None

    def has_part(self, part_path: str) -> bool:
        norm = _normalize_member_name(part_path)
        return norm in self._members

    def read_bytes(self, part_path: str, *, max_bytes: int | None = None) -> bytes:
        """Read a single archive part using bounded streaming decompression."""
        if self._zf is None:
            raise PackageError("PptxPackage is not open")
        norm = _normalize_member_name(part_path)
        info = self._members.get(norm)
        if info is None:
            raise PackageError(f"Required PPTX part not found: '{norm}'")

        cap = self.max_part_bytes if max_bytes is None else min(max_bytes, self.max_part_bytes)
        chunks: list[bytes] = []
        part_total = 0
        try:
            with self._zf.open(info, "r") as stream:
                while True:
                    chunk = stream.read(_READ_CHUNK_BYTES)
                    if not chunk:
                        break
                    part_total += len(chunk)
                    self._bytes_read += len(chunk)
                    if part_total > cap:
                        raise PackageError(
                            f"Part '{norm}' exceeded size limit during decompression ({cap} bytes)"
                        )
                    if self._bytes_read > self.max_total_bytes:
                        raise PackageError(
                            f"Total decompressed bytes exceeded limit ({self.max_total_bytes} bytes)"
                        )
                    chunks.append(chunk)
        except PackageError:
            raise
        except (zipfile.BadZipFile, RuntimeError, OSError, ValueError) as exc:
            raise PackageError(f"Failed reading part '{norm}': {exc}") from exc

        return b"".join(chunks)

    def read_xml(self, part_path: str) -> ET.Element:
        norm = _normalize_member_name(part_path)
        cached = self._xml_cache.get(norm)
        if cached is not None:
            return cached
        raw = self.read_bytes(norm, max_bytes=self.max_xml_bytes)
        elem = parse_xml_bytes(raw, norm)
        self._xml_cache[norm] = elem
        return elem

    def resolve_target(self, source_part: str, target: str) -> str:
        """Resolve an OPC relative or root-anchored target path safely."""
        clean = target.replace("\\", "/")
        if clean.startswith("/"):
            resolved = posixpath.normpath(clean.lstrip("/"))
        else:
            base_dir = posixpath.dirname(_normalize_member_name(source_part))
            resolved = posixpath.normpath(posixpath.join(base_dir, clean))
        if resolved.startswith("..") or "/../" in f"/{resolved}/":
            raise PackageError(
                f"Relationship target '{target}' escapes package root from '{source_part}'"
            )
        return resolved

    def read_rels(self, source_part: str) -> dict[str, Relationship]:
        """Parse the .rels file associated with source_part, if present."""
        norm = _normalize_member_name(source_part) if source_part else ""
        if norm in self._rels_cache:
            return self._rels_cache[norm]

        parent = posixpath.dirname(norm)
        filename = posixpath.basename(norm)
        rels_path = posixpath.join(parent, "_rels", f"{filename}.rels") if parent else f"_rels/{filename}.rels"

        rels: dict[str, Relationship] = {}
        if self.has_part(rels_path):
            root = self.read_xml(rels_path)
            if root.tag != qn(NS_PR, "Relationships"):
                raise PackageError(f"Invalid relationships root in {rels_path}")
            for rel_el in root:
                if rel_el.tag != qn(NS_PR, "Relationship") or len(rel_el):
                    raise PackageError(f"Invalid relationship in {rels_path}")
                rid = rel_el.attrib.get("Id", "")
                rtype = rel_el.attrib.get("Type", "")
                raw_target = rel_el.attrib.get("Target", "")
                external = rel_el.attrib.get("TargetMode", "").lower() == "external"
                if not rid or not rtype or not raw_target or rid in rels:
                    raise PackageError(f"Invalid or duplicate relationship ID {rid!r} in {rels_path}")
                target = raw_target if external else self.resolve_target(norm, raw_target)
                if not external and not self.has_part(target):
                    raise PackageError(f"Missing relationship target {target!r} in {rels_path}")
                rels[rid] = Relationship(rel_id=rid, rel_type=rtype, target=target, external=external)

        self._rels_cache[norm] = rels
        return rels

    def _content_types(self) -> dict[str, str]:
        root = self.read_xml("[Content_Types].xml")
        if root.tag != qn(NS_CT, "Types"):
            raise PackageError("Invalid package content types")
        overrides = {}
        defaults = {}
        for node in root:
            if node.tag == qn(NS_CT, "Override"):
                key, target = node.get("PartName", ""), overrides
            elif node.tag == qn(NS_CT, "Default"):
                key, target = node.get("Extension", ""), defaults
            else:
                raise PackageError("Unknown content type declaration")
            mime = node.get("ContentType", "")
            if not key or not mime or len(node) or key.lower() in target:
                raise PackageError("Missing or duplicate content type declaration")
            target[key.lower()] = mime
        if defaults.get("rels") != "application/vnd.openxmlformats-package.relationships+xml":
            raise PackageError("Invalid relationships content type")
        return {part: overrides.get("/" + part.lower(), defaults.get(part.rsplit(".", 1)[-1].lower(), ""))
                for part in self._members}

    def _required_target(self, part: str, role: str) -> str:
        matches = [rel for rel in self.read_rels(part).values()
                   if rel.rel_type == REL_BASE + role and not rel.external]
        if len(matches) != 1:
            raise PackageError(f"Expected one {role} relationship in {part}")
        return matches[0].target

    def validate_for_com(self) -> None:
        """Require a non-macro presentation before entering the Office backend."""
        types = self.read_xml("[Content_Types].xml")
        main_types = []
        for entry in types:
            content = entry.get("ContentType", "").lower()
            if "macroenabled" in content or "vba" in content:
                raise PackageError("COM refuses macro-enabled or VBA content")
            if entry.get("PartName", "").lower() == "/ppt/presentation.xml":
                main_types.append(content)
        if main_types != [PRESENTATION_TYPE.lower()] or self.path.suffix.lower() != ".pptx":
            raise PackageError("COM requires a standard non-macro .pptx presentation")
        for name in self._members:
            if posixpath.basename(name).lower() == "vbaproject.bin":
                raise PackageError("COM refuses VBA project parts")
            if name.lower().endswith(".rels"):
                for rel in self.read_xml(name):
                    if "vbaproject" in rel.get("Type", "").lower():
                        raise PackageError("COM refuses VBA project relationships")

    def get_presentation_info(self) -> tuple[float, float, list[str], ET.Element]:
        """Return (slide_width_pt, slide_height_pt, ordered_slide_parts, presentation_root)."""
        pres_path = "ppt/presentation.xml"
        if not self.has_part(pres_path):
            raise PackageError("Invalid PPTX: missing 'ppt/presentation.xml'")
        pres_root = self.read_xml(pres_path)
        if pres_root.tag != qn(NS_P, "presentation"):
            raise PackageError("Invalid presentation root")
        types = self._content_types()
        if types[pres_path] != PRESENTATION_TYPE:
            raise PackageError("Expected standard presentation content type (no macro-enabled files)")
        documents = [r for r in self.read_rels("").values() if r.rel_type == REL_BASE + "officeDocument"]
        if len(documents) != 1 or documents[0].external or documents[0].target != pres_path:
            raise PackageError("Missing or invalid officeDocument relationship")

        sld_sz = pres_root.find(qn(NS_P, "sldSz"))
        if sld_sz is None:
            raise PackageError("Invalid PPTX: missing 'p:sldSz' in ppt/presentation.xml")
        try:
            cx = int(sld_sz.attrib["cx"])
            cy = int(sld_sz.attrib["cy"])
        except (KeyError, ValueError) as exc:
            raise PackageError("Invalid PPTX: malformed slide dimensions in p:sldSz") from exc
        if cx <= 0 or cy <= 0:
            raise PackageError("Invalid PPTX: slide dimensions must be positive")

        slide_width_pt = cx / 12700.0
        slide_height_pt = cy / 12700.0

        pres_rels = self.read_rels(pres_path)
        slide_parts: list[str] = []
        seen_slides: set[str] = set()
        seen_ids: set[int] = set()
        masters = set()
        for entry in pres_root.findall(f"{qn(NS_P, 'sldMasterIdLst')}/{qn(NS_P, 'sldMasterId')}"):
            master = pres_rels.get(entry.get(qn(NS_R, "id"), ""))
            if not master or master.external or master.rel_type != REL_SLIDE_MASTER:
                raise PackageError("Invalid slide master reference")
            masters.add(master.target)
        if not masters:
            raise PackageError("Missing slide master reference")
        if pres_root.find(qn(NS_P, "notesSz")) is None:
            raise PackageError("Missing presentation notes size")
        checked_layouts: set[str] = set()
        mime = "application/vnd.openxmlformats-officedocument."
        sld_id_lst = pres_root.find(qn(NS_P, "sldIdLst"))
        if sld_id_lst is not None:
            for sld_id in sld_id_lst.findall(qn(NS_P, "sldId")):
                raw_id = sld_id.get("id", "")
                if not raw_id.isascii() or not raw_id.isdigit() or len(raw_id) > 32:
                    raise PackageError("Missing or malformed numeric slide ID")
                number = int(raw_id)
                if not 256 <= number < 2**31 or number in seen_ids:
                    raise PackageError("Duplicate or out-of-range slide ID")
                seen_ids.add(number)
                rid = sld_id.attrib.get(qn(NS_R, "id"))
                if not rid:
                    raise PackageError("Missing slide relationship ID")
                rel = pres_rels.get(rid)
                if rel is None or rel.external or rel.rel_type != REL_BASE + "slide":
                    raise PackageError(f"Slide relationship '{rid}' not found in presentation.xml.rels")
                if not self.has_part(rel.target):
                    raise PackageError(f"Slide part '{rel.target}' referenced by '{rid}' is missing")
                if rel.target in seen_slides:
                    raise PackageError(f"Duplicate slide reference: {rel.target}")
                if types[rel.target] != mime + "presentationml.slide+xml":
                    raise PackageError("Invalid slide content type")
                layout = self._required_target(rel.target, "slideLayout")
                if layout not in checked_layouts:
                    master_path = self._required_target(layout, "slideMaster")
                    theme = self._required_target(master_path, "theme")
                    if master_path not in masters or not any(
                        not r.external and r.rel_type == REL_SLIDE_LAYOUT and r.target == layout
                        for r in self.read_rels(master_path).values()
                    ):
                        raise PackageError("Missing master/layout relationship")
                    if (types[layout] != mime + "presentationml.slideLayout+xml"
                            or types[master_path] != mime + "presentationml.slideMaster+xml"
                            or types[theme] != mime + "theme+xml"):
                        raise PackageError("Invalid layout, master or theme content type")
                    checked_layouts.add(layout)
                seen_slides.add(rel.target)
                slide_parts.append(rel.target)

        return slide_width_pt, slide_height_pt, slide_parts, pres_root
