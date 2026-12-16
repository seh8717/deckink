"""Tests for safe OPC/PPTX package reading and stdlib raster image header parsing."""

from __future__ import annotations

from pathlib import Path
import sys
import tempfile
import unittest
import zipfile

REPO_ROOT = Path(__file__).resolve().parent.parent
SRC_DIR = REPO_ROOT / "src"
TESTS_DIR = Path(__file__).resolve().parent
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))
if str(TESTS_DIR) not in sys.path:
    sys.path.insert(0, str(TESTS_DIR))

import helpers  # noqa: E402
from deckink.errors import PackageError  # noqa: E402
from deckink.images import parse_image_dimensions  # noqa: E402
from deckink.opc import PptxPackage, parse_xml_bytes  # noqa: E402


class TestImageHeaders(unittest.TestCase):
    def test_png_gif_bmp_tiff_jpeg_dimensions(self) -> None:
        png = parse_image_dimensions(helpers.make_png(320, 240), "a.png")
        self.assertTrue(png.ok)
        self.assertEqual((png.width, png.height, png.fmt), (320, 240, "png"))

        gif = parse_image_dimensions(helpers.make_gif(128, 64), "a.gif")
        self.assertTrue(gif.ok)
        self.assertEqual((gif.width, gif.height, gif.fmt), (128, 64, "gif"))

        bmp = parse_image_dimensions(helpers.make_bmp(400, 300), "a.bmp")
        self.assertTrue(bmp.ok)
        self.assertEqual((bmp.width, bmp.height, bmp.fmt), (400, 300, "bmp"))

        bmp_td = parse_image_dimensions(helpers.make_bmp(400, 300, top_down=True), "b.bmp")
        self.assertTrue(bmp_td.ok)
        self.assertEqual((bmp_td.width, bmp_td.height), (400, 300))

        tiff_le = parse_image_dimensions(helpers.make_tiff(500, 250, little_endian=True), "a.tif")
        self.assertTrue(tiff_le.ok)
        self.assertEqual((tiff_le.width, tiff_le.height, tiff_le.fmt), (500, 250, "tiff"))

        tiff_be_rot = parse_image_dimensions(
            helpers.make_tiff(500, 250, orientation=6, little_endian=False), "b.tif"
        )
        self.assertTrue(tiff_be_rot.ok)
        self.assertEqual((tiff_be_rot.width, tiff_be_rot.height), (250, 500))

        jpg = parse_image_dimensions(helpers.make_jpeg(800, 600), "a.jpg")
        self.assertTrue(jpg.ok)
        self.assertEqual((jpg.width, jpg.height, jpg.fmt), (800, 600, "jpeg"))

        jpg_orient1 = parse_image_dimensions(
            helpers.make_jpeg(800, 600, exif_orientation=1), "b.jpg"
        )
        self.assertEqual((jpg_orient1.width, jpg_orient1.height), (800, 600))

        for rot_val in (5, 6, 7, 8):
            with self.subTest(exif_orientation=rot_val):
                jpg_rot = parse_image_dimensions(
                    helpers.make_jpeg(800, 600, exif_orientation=rot_val), "rot.jpg"
                )
                self.assertTrue(jpg_rot.ok)
                self.assertEqual((jpg_rot.width, jpg_rot.height), (600, 800))

    def test_unknown_and_truncated_images_skip_without_crash(self) -> None:
        svg = parse_image_dimensions(helpers.make_svg(), "vector.svg")
        self.assertFalse(svg.ok)
        self.assertIn("unsupported", svg.skipped_reason or "")

        empty = parse_image_dimensions(b"", "empty.bin")
        self.assertFalse(empty.ok)

        bad_png = parse_image_dimensions(b"\x89PNG\r\n\x1a\nshort", "bad.png")
        self.assertFalse(bad_png.ok)

        bad_jpg = parse_image_dimensions(b"\xff\xd8\xff\xd9", "bad.jpg")
        self.assertFalse(bad_jpg.ok)


class TestSafeOpcReader(unittest.TestCase):
    def setUp(self) -> None:
        td = tempfile.TemporaryDirectory(prefix="deckink_opc_")
        self.addCleanup(td.cleanup)
        self.root = Path(td.name)

    def test_missing_and_corrupt_archive_raise_package_error(self) -> None:
        with self.assertRaises(PackageError):
            with PptxPackage(self.root / "missing.pptx"):
                pass

        bad = self.root / "corrupt.pptx"
        bad.write_bytes(b"not a zip archive at all")
        with self.assertRaises(PackageError):
            with PptxPackage(bad):
                pass

    def test_rejects_dtd_and_entity_declarations(self) -> None:
        dtd_xml = b'<?xml version="1.0"?><!DOCTYPE foo [<!ENTITY xxe "boom">]><root/>'
        with self.assertRaises(PackageError) as ctx:
            parse_xml_bytes(dtd_xml, "ppt/slides/slide1.xml")
        self.assertIn("DTD", str(ctx.exception))

        # Also test inside an actual .pptx archive
        deck_path = self.root / "xxe.pptx"
        with zipfile.ZipFile(deck_path, "w") as zf:
            zf.writestr("ppt/presentation.xml", dtd_xml)
        with PptxPackage(deck_path) as pkg:
            with self.assertRaises(PackageError):
                pkg.get_presentation_info()

    def test_rejects_zip_bomb_ratio_and_oversized_parts(self) -> None:
        bomb = self.root / "bomb.pptx"
        # 2 MiB of zeros compresses with >500x ratio
        with zipfile.ZipFile(bomb, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("ppt/media/zero.bin", b"\x00" * (2 * 1024 * 1024))
        with self.assertRaises(PackageError) as ctx:
            with PptxPackage(bomb):
                pass
        self.assertIn("compression ratio", str(ctx.exception))

        oversized = self.root / "oversized.pptx"
        with zipfile.ZipFile(oversized, "w", compression=zipfile.ZIP_STORED) as zf:
            zf.writestr("ppt/presentation.xml", b"x" * 2048)
        with self.assertRaises(PackageError):
            with PptxPackage(oversized, max_part_bytes=1024):
                pass

    def test_rejects_excessive_entries_and_path_traversal(self) -> None:
        many = self.root / "many.pptx"
        with zipfile.ZipFile(many, "w") as zf:
            for i in range(15):
                zf.writestr(f"part_{i}.xml", "<a/>")
        with self.assertRaises(PackageError):
            with PptxPackage(many, max_entries=10):
                pass

        trav = self.root / "trav.pptx"
        with zipfile.ZipFile(trav, "w") as zf:
            zf.writestr("../escape.xml", "<a/>")
        with self.assertRaises(PackageError):
            with PptxPackage(trav):
                pass


if __name__ == "__main__":
    unittest.main()
