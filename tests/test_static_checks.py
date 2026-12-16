"""Tests for all Group A static OpenXML lint checks."""

from __future__ import annotations

import json
from pathlib import Path
import sys
import tempfile
import unittest

REPO_ROOT = Path(__file__).resolve().parent.parent
SRC_DIR = REPO_ROOT / "src"
TESTS_DIR = Path(__file__).resolve().parent
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))
if str(TESTS_DIR) not in sys.path:
    sys.path.insert(0, str(TESTS_DIR))

import helpers  # noqa: E402
from deckink.cli import run_lint  # noqa: E402
from deckink.config import LintConfig, load_config_file, parse_config_dict  # noqa: E402


class TestStaticChecks(unittest.TestCase):
    def setUp(self) -> None:
        td = tempfile.TemporaryDirectory(prefix="deckink_static_")
        self.addCleanup(td.cleanup)
        self.root = Path(td.name)

    def test_canvas_bounds_direct_rotated_group_and_placeholder_inheritance(self) -> None:
        # Layout defines a title placeholder inside canvas and a footer placeholder outside canvas
        layout_shapes = [
            helpers.xml_shape(10, "Layout Title", bbox=(40, 20, 880, 50), ph_type="title", is_ph=True),
            helpers.xml_shape(11, "Layout Bad Footer", bbox=(860, 500, 140, 50), ph_type="ftr", is_ph=True),
        ]
        builder = helpers.DeckBuilder(layout_shapes_xml=layout_shapes)
        s = builder.add_slide()
        # Inherits valid geometry from layout
        s.shapes_xml.append(
            helpers.xml_shape(
                2,
                "Slide Title",
                bbox=None,
                paragraphs=[helpers.xml_paragraph([helpers.xml_run("Valid Title", size_pt=24)])],
                ph_type="title",
                is_ph=True,
            )
        )
        # Inherits out-of-bounds geometry from layout (right=1000 > 960)
        s.shapes_xml.append(
            helpers.xml_shape(
                3,
                "Slide Footer",
                bbox=None,
                paragraphs=[helpers.xml_paragraph([helpers.xml_run("Footer", size_pt=12)])],
                ph_type="ftr",
                is_ph=True,
            )
        )
        # Nested group transform scaling child outside canvas:
        # Outer group: off=(100,100), ext=(400,200), chOff=(0,0), chExt=(200,100) -> 2x scale
        # Inner group: off=(150,20), ext=(100,50), chOff=(0,0), chExt=(100,50) -> placed at x=100+150*2=400, w=200
        # Child inside inner: x=250, w=100 -> abs x=400+250*2=900, abs w=200 -> right=1100 > 960!
        leaf = helpers.xml_shape(
            5,
            "Grouped Overflow",
            bbox=(250, 10, 100, 20),
            paragraphs=[helpers.xml_paragraph([helpers.xml_run("In Group", size_pt=12)])],
        )
        inner = helpers.xml_group(4, "Inner Group", (150, 20, 100, 50), (0, 0, 100, 50), [leaf])
        outer = helpers.xml_group(6, "Outer Group", (100, 100, 400, 200), (0, 0, 200, 100), [inner])
        s.shapes_xml.append(outer)

        # Rotated shape: center at (10, 200), size 60x10 rotated 90 deg -> left=-20 -> exceeds left!
        # Wait: 60x10 at (10, 200) -> center (40, 205); rotated 90 deg -> w=10, h=60 -> still inside.
        # Put 100x20 at (2, 200) -> center (52, 210); rotated 90 deg -> aabb_w=20, aabb_h=100 -> left=42.
        # Put 20x120 at (10, 10) -> center (20, 70); rotated 90 deg -> aabb_w=120, aabb_h=20 -> left=20-60=-40!
        s.shapes_xml.append(
            helpers.xml_shape(
                7,
                "Rotated Box",
                bbox=(10, 10, 20, 120),
                rot_deg=90.0,
                paragraphs=[helpers.xml_paragraph([helpers.xml_run("Rot", size_pt=12)])],
            )
        )

        deck = builder.write(self.root / "bounds.pptx")
        cfg = parse_config_dict({"only": ["canvas-bounds"]})
        res = run_lint(deck, cfg)
        self.assertEqual(res.exit_code, 1)
        shapes_hit = {f.shape for f in res.findings}
        self.assertEqual(shapes_hit, {"Slide Footer", "Grouped Overflow", "Rotated Box"})

    def test_safe_margins_and_keepout_zones(self) -> None:
        builder = helpers.DeckBuilder()
        s = builder.add_slide()
        s.shapes_xml.append(
            helpers.xml_shape(2, "Good Body", bbox=(60, 80, 400, 200), paragraphs=[helpers.xml_paragraph([helpers.xml_run("OK", size_pt=14)])])
        )
        s.shapes_xml.append(
            helpers.xml_shape(3, "Too Close Left", bbox=(10, 120, 100, 80), paragraphs=[helpers.xml_paragraph([helpers.xml_run("Edge", size_pt=14)])])
        )
        s.shapes_xml.append(
            helpers.xml_shape(4, "Slide Num", bbox=(920, 515, 30, 20), ph_type="sldNum", is_ph=True, paragraphs=[helpers.xml_paragraph([helpers.xml_run("1", size_pt=10)])])
        )
        s.shapes_xml.append(
            helpers.xml_shape(5, "Logo Intruder", bbox=(830, 460, 100, 60), paragraphs=[helpers.xml_paragraph([helpers.xml_run("Bad", size_pt=12)])])
        )
        deck = builder.write(self.root / "margins_keepout.pptx")

        cfg = parse_config_dict(
            {
                "only": ["safe-margins", "keepout-zones"],
                "margins": {
                    "left": 36,
                    "top": 36,
                    "right": 36,
                    "bottom": 36,
                    "ignore_placeholders": ["sldNum"],
                },
                "keepout_zones": {
                    "zones": [
                        {
                            "name": "Corner Badge",
                            "left": 820,
                            "top": 450,
                            "right": 950,
                            "bottom": 530,
                            "ignore_roles": ["sldNum"],
                        }
                    ]
                },
            }
        )
        res = run_lint(deck, cfg)
        self.assertEqual(res.exit_code, 1)
        by_check = [(f.check_id, f.shape) for f in res.findings]
        self.assertIn(("safe-margins", "Too Close Left"), by_check)
        self.assertIn(("keepout-zones", "Logo Intruder"), by_check)
        # Slide Num is ignored by both ignore_placeholders and ignore_roles
        self.assertFalse(any(shp == "Slide Num" for _, shp in by_check))

    def test_shape_overlap_exclusions_and_configurable_severity(self) -> None:
        builder = helpers.DeckBuilder()
        s = builder.add_slide()
        # Full-slide background frame (>70% area) - excluded
        s.shapes_xml.append(helpers.xml_shape(2, "BG Frame", bbox=(0, 0, 960, 540), fill_rgb="F5F5F5"))
        # Decorative card container enclosing Box A - excluded
        s.shapes_xml.append(helpers.xml_shape(3, "Card Container", bbox=(40, 40, 400, 220), fill_rgb="EEEEEE", border_pt=1.0))
        # Two overlapping sibling text boxes - flagged
        s.shapes_xml.append(
            helpers.xml_shape(4, "Box A", bbox=(60, 60, 200, 100), paragraphs=[helpers.xml_paragraph([helpers.xml_run("A", size_pt=14)])])
        )
        s.shapes_xml.append(
            helpers.xml_shape(5, "Box B", bbox=(200, 100, 200, 100), paragraphs=[helpers.xml_paragraph([helpers.xml_run("B", size_pt=14)])])
        )
        # Picture behind overlay label - excluded when exclude_image_overlays=True
        s.media["rIdPic"] = ("bg.png", helpers.make_png(400, 300))
        s.shapes_xml.append(helpers.xml_picture(6, "Photo", "rIdPic", (500, 60, 240, 180)))
        s.shapes_xml.append(
            helpers.xml_shape(7, "Photo Caption", bbox=(520, 80, 120, 40), paragraphs=[helpers.xml_paragraph([helpers.xml_run("Label", size_pt=12)])])
        )
        # Connector line crossing Box A - excluded
        s.shapes_xml.append(helpers.xml_connector(8, "Line 1", (50, 80, 300, 2)))

        deck = builder.write(self.root / "overlap.pptx")

        # Default WARN
        res_warn = run_lint(deck, parse_config_dict({"only": ["shape-overlap"]}))
        self.assertEqual(res_warn.exit_code, 0)
        self.assertEqual(len(res_warn.findings), 1)
        self.assertEqual(res_warn.findings[0].severity, "WARN")
        self.assertIn("Box A", res_warn.findings[0].shape)
        self.assertIn("Box B", res_warn.findings[0].shape)

        # Configurable FAIL + disable image overlay exclusion
        res_fail = run_lint(
            deck,
            parse_config_dict(
                {
                    "only": ["shape-overlap"],
                    "overlap": {"severity": "FAIL", "exclude_image_overlays": False},
                }
            ),
        )
        self.assertEqual(res_fail.exit_code, 1)
        self.assertEqual(len(res_fail.findings), 2)

    def test_image_aspect_crop_exif_group_scaling_dpi_border_and_unknown_format(self) -> None:
        builder = helpers.DeckBuilder()
        s = builder.add_slide()
        # 1. Cropped 400x400 PNG cropped 50% horizontally (l=25000, r=25000 -> 200x400 eff px, aspect 0.5)
        # Rendered at 100x200 pt (aspect 0.5, DPI = 200/(100/72)=144 >= 110) -> PASS aspect & DPI
        s.media["rId1"] = ("sq.png", helpers.make_png(400, 400))
        s.shapes_xml.append(
            helpers.xml_picture(2, "Cropped Good", "rId1", (20, 20, 100, 200), crop=(25000, 0, 25000, 0), border_pt=1.0)
        )
        # 2. JPEG 800x400 with EXIF orientation 6 -> effective 400x800 (aspect 0.5),
        # rendered at 200x100 pt (aspect 2.0) -> FAIL aspect!
        s.media["rId2"] = ("rot.jpg", helpers.make_jpeg(800, 400, exif_orientation=6))
        s.shapes_xml.append(
            helpers.xml_picture(3, "Exif Rotated Bad", "rId2", (150, 20, 200, 100), no_fill_border=True)
        )
        # 3. Low DPI image inside a scaled group (group scales width by 2x, height by 2x)
        # 200x200 PNG in child 100x100 pt inside 2x group -> rendered 200x200 pt -> DPI = 72 < 110 -> WARN dpi
        s.media["rId3"] = ("low.png", helpers.make_png(200, 200))
        grp_pic = helpers.xml_picture(4, "Scaled Low DPI", "rId3", (0, 0, 100, 100), border_pt=0.25)
        s.shapes_xml.append(
            helpers.xml_group(5, "Img Group", (400, 20, 200, 200), (0, 0, 100, 100), [grp_pic])
        )
        # 4. Unknown format (SVG) -> INFO skipped, never crash
        s.media["rId4"] = ("vec.svg", helpers.make_svg())
        s.shapes_xml.append(
            helpers.xml_picture(6, "Vector Graphic", "rId4", (650, 20, 100, 100), border_pt=1.0)
        )

        deck = builder.write(self.root / "images.pptx")
        cfg = parse_config_dict(
            {
                "only": ["image-aspect", "image-dpi", "image-border"],
                "images": {"border_enabled": True, "border_mode": "require", "min_border_pt": 0.5},
            }
        )
        res = run_lint(deck, cfg)
        self.assertEqual(res.exit_code, 1)

        aspect_fails = [f for f in res.findings if f.check_id == "image-aspect" and f.severity == "FAIL"]
        self.assertEqual([f.shape for f in aspect_fails], ["Exif Rotated Bad"])

        dpi_warns = [f for f in res.findings if f.check_id == "image-dpi" and f.severity == "WARN"]
        self.assertEqual([f.shape for f in dpi_warns], ["Scaled Low DPI"])

        info_skips = [f for f in res.findings if f.severity == "INFO"]
        self.assertEqual({(f.check_id, f.shape) for f in info_skips}, {
            ("image-aspect", "Vector Graphic"),
            ("image-dpi", "Vector Graphic"),
        })

        border_warns = [f for f in res.findings if f.check_id == "image-border"]
        self.assertEqual({f.shape for f in border_warns}, {"Exif Rotated Bad", "Scaled Low DPI"})

    def test_font_size_inheritance_autofit_and_theme_font_family(self) -> None:
        layout_shapes = [
            helpers.xml_shape(
                10,
                "Layout Body",
                bbox=(40, 100, 400, 200),
                lst_style_xml=helpers.xml_lst_style({0: (7.0, "+mn-lt")}),
                ph_type="body",
                is_ph=True,
            )
        ]
        builder = helpers.DeckBuilder(
            major_font="Helvetica Neue",
            minor_font="Comic Sans MS",
            layout_shapes_xml=layout_shapes,
        )
        s = builder.add_slide()
        # 1. Inherits 7.0pt and +mn-lt ("Comic Sans MS") from layout placeholder -> FAIL both size and family
        s.shapes_xml.append(
            helpers.xml_shape(
                2,
                "Inherited Body",
                bbox=None,
                paragraphs=[helpers.xml_paragraph([helpers.xml_run("Inherited small text")])],
                ph_type="body",
                is_ph=True,
            )
        )
        # 2. Explicit 10pt scaled to 60% by normAutofit -> effective 6.0pt -> FAIL font-size, allowed monospace family
        s.shapes_xml.append(
            helpers.xml_shape(
                3,
                "Autofit Code",
                bbox=(500, 100, 300, 100),
                autofit_scale=60000,
                paragraphs=[helpers.xml_paragraph([helpers.xml_run("x = 1", size_pt=10.0, font="Consolas")])],
            )
        )
        # 3. Title inheriting +mj-lt ("Helvetica Neue") via fontRef="major" and 32pt from master titleStyle -> PASS both
        s.shapes_xml.append(
            helpers.xml_shape(
                4,
                "Good Title",
                bbox=(40, 20, 800, 60),
                ph_type="title",
                is_ph=True,
                font_ref_idx="major",
                paragraphs=[helpers.xml_paragraph([helpers.xml_run("Clean Title")])],
            )
        )
        # 4. Table with 7pt cell text using math font Cambria Math -> FAIL size only
        s.shapes_xml.append(
            helpers.xml_table(
                5,
                "Metrics Table",
                (40, 320, 400, 100),
                [[("Value", "1F4E79", 7.0, "Cambria Math")]],
            )
        )

        deck = builder.write(self.root / "fonts.pptx")
        cfg = parse_config_dict(
            {
                "only": ["font-size", "font-family"],
                "typography": {
                    "min_font_pt": 8.0,
                    "allowed_fonts": ["Helvetica Neue"],
                    "monospace_fonts": ["Consolas"],
                    "math_fonts": ["Cambria Math"],
                },
            }
        )
        res = run_lint(deck, cfg)
        self.assertEqual(res.exit_code, 1)
        size_shapes = {f.shape for f in res.findings if f.check_id == "font-size"}
        family_shapes = {f.shape for f in res.findings if f.check_id == "font-family"}
        self.assertEqual(size_shapes, {"Inherited Body", "Autofit Code", "Metrics Table"})
        self.assertEqual(family_shapes, {"Inherited Body"})
        self.assertIn("Comic Sans MS", [f for f in res.findings if f.check_id == "font-family"][0].message)

    def test_text_patterns_relative_file_exemptions_and_groups_tables(self) -> None:
        patterns_file = self.root / "rules" / "denied.txt"
        patterns_file.parent.mkdir(parents=True, exist_ok=True)
        patterns_file.write_text("# comment line\nTBD\n", encoding="utf-8")

        cfg_path = self.root / "deckink.json"
        cfg_path.write_text(
            json.dumps(
                {
                    "only": ["text-patterns"],
                    "text_patterns": {
                        "deny_patterns": [
                            {"pattern": r"FIXME-\d+", "regex": True},
                        ],
                        "deny_patterns_file": "rules/denied.txt",
                        "exempt_titles": True,
                        "exempt_slides": [2],
                    },
                }
            ),
            encoding="utf-8",
        )

        builder = helpers.DeckBuilder()
        s1 = builder.add_slide()
        # Title contains TBD -> exempt
        s1.shapes_xml.append(
            helpers.xml_shape(
                2, "Title", bbox=(40, 20, 600, 50), ph_type="title", is_ph=True,
                paragraphs=[helpers.xml_paragraph([helpers.xml_run("TBD Roadmap", size_pt=24)])],
            )
        )
        # Table contains TBD -> hit
        s1.shapes_xml.append(
            helpers.xml_table(3, "Data Table", (40, 100, 400, 120), [[("TBD item", "1F4E79", 12, "Calibri")]])
        )
        # Grouped shape contains FIXME-42 -> hit
        grp_child = helpers.xml_shape(
            4, "Grouped Note", bbox=(0, 0, 200, 60),
            paragraphs=[helpers.xml_paragraph([helpers.xml_run("See FIXME-42 later", size_pt=12)])],
        )
        s1.shapes_xml.append(helpers.xml_group(5, "Grp", (500, 100, 200, 60), (0, 0, 200, 60), [grp_child]))

        # Slide 2 is exempt
        s2 = builder.add_slide()
        s2.shapes_xml.append(
            helpers.xml_shape(
                6, "Exempt Body", bbox=(40, 100, 400, 80),
                paragraphs=[helpers.xml_paragraph([helpers.xml_run("TBD and FIXME-99", size_pt=12)])],
            )
        )

        deck = builder.write(self.root / "patterns.pptx")
        cfg = load_config_file(cfg_path)
        res = run_lint(deck, cfg)
        self.assertEqual(res.exit_code, 1)
        self.assertEqual({f.shape for f in res.findings}, {"Data Table", "Grouped Note"})

    def test_comments_notes_and_table_style(self) -> None:
        builder = helpers.DeckBuilder()
        s = builder.add_slide()
        s.legacy_comments.append("Fix axis label")
        s.modern_comments.append(("Check footnote", "active"))
        s.modern_comments.append(("Already done", "resolved"))
        s.notes_text = "Speaker reminder: pause after chart"
        # Inconsistent header fill (col 1 = 1F4E79, col 2 = FF0000, col 3 merged skipped)
        s.shapes_xml.append(
            helpers.xml_table(
                2,
                "Bad Table",
                (40, 40, 400, 120),
                [[("H1", "1F4E79", 12, "Calibri"), ("H2", "FF0000", 12, "Calibri"), ("", None, 12, "Calibri")]],
                h_merge_cells={(0, 2)},
            )
        )
        # Good table matching expected fill
        s.shapes_xml.append(
            helpers.xml_table(
                3,
                "Good Table",
                (40, 220, 400, 120),
                [[("H1", "1F4E79", 12, "Calibri"), ("H2", "1F4E79", 12, "Calibri")]],
            )
        )

        deck = builder.write(self.root / "comments_table.pptx")

        # Default: comments ON, notes OFF, table-style OFF
        res_def = run_lint(deck, parse_config_dict({"only": ["comments-notes", "table-style"]}))
        self.assertEqual(res_def.exit_code, 0)
        self.assertEqual(len(res_def.findings), 2)  # 1 legacy + 1 active modern (resolved skipped, notes off)

        # Enable notes and table-style with header_fill
        res_full = run_lint(
            deck,
            parse_config_dict(
                {
                    "only": ["comments-notes", "table-style"],
                    "comments_notes": {"comments_enabled": True, "notes_enabled": True},
                    "tables": {"header_fill": "#1F4E79"},
                }
            ),
        )
        cn_findings = [f for f in res_full.findings if f.check_id == "comments-notes"]
        tbl_findings = [f for f in res_full.findings if f.check_id == "table-style"]
        self.assertEqual(len(cn_findings), 3)  # legacy + modern active + notes
        self.assertEqual({f.shape for f in tbl_findings}, {"Bad Table"})
        self.assertEqual(len(tbl_findings), 2)  # inconsistent + fill mismatch

    def test_python_pptx_and_pillow_interoperability(self) -> None:
        try:
            from PIL import Image  # type: ignore[import-not-found]
            from pptx import Presentation  # type: ignore[import-not-found]
            from pptx.util import Inches, Pt  # type: ignore[import-not-found]
        except ImportError:
            self.skipTest("Optional test extra (python-pptx, Pillow) not installed")

        img_path = self.root / "sample.png"
        Image.new("RGB", (300, 200), color=(40, 90, 140)).save(img_path, format="PNG")

        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        tb = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(5.0), Inches(1.0))
        p = tb.text_frame.paragraphs[0]
        run = p.add_run()
        run.text = "Generated by python-pptx"
        run.font.size = Pt(16)
        slide.shapes.add_picture(str(img_path), Inches(6.0), Inches(1.0), width=Inches(2.0), height=Inches(1.333))

        deck = self.root / "from_python_pptx.pptx"
        prs.save(str(deck))

        res = run_lint(deck, LintConfig())
        self.assertEqual(res.exit_code, 0, res.findings)
        self.assertEqual(res.findings, [])


if __name__ == "__main__":
    unittest.main()
