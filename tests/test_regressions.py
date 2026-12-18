"""Synthetic regression cases for package, CLI, and rendering boundaries."""

from contextlib import redirect_stderr, redirect_stdout
import io
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
import zipfile

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

import helpers as h
from deckink import cli, com_adapter as com
from deckink.checks_rendered import evaluate_rendered_checks
from deckink.config import parse_config_dict
from deckink.errors import ComError
from deckink.models import ALL_RENDERED_CHECKS

SLIDE = "ppt/slides/slide1.xml"
PRES = "ppt/presentation.xml"
RELS = "ppt/_rels/presentation.xml.rels"
TYPES = "[Content_Types].xml"


class Synthetic(unittest.TestCase):
    def setUp(self):
        td = tempfile.TemporaryDirectory()
        self.addCleanup(td.cleanup)
        self.root = Path(td.name)
        self.deck = self.root / "sample.pptx"
        self.build()

    def build(self, *shapes, builder=None, media=None):
        b = builder or h.DeckBuilder()
        slide = b.add_slide()
        slide.shapes_xml.extend(shapes)
        if media:
            slide.media.update(media)
        b.write(self.deck)

    def change(self, member, update):
        with zipfile.ZipFile(self.deck) as z:
            parts = {k: z.read(k) for k in z.namelist()}
        if update is None:
            del parts[member]
        else:
            parts[member] = update(parts.get(member, b""))
        with zipfile.ZipFile(self.deck, "w") as z:
            for k, data in parts.items():
                z.writestr(k, data)

    def invoke(self, *args):
        out, err = io.StringIO(), io.StringIO()
        with redirect_stdout(out), redirect_stderr(err):
            rc = cli.main(["lint", str(self.deck), *args])
        return rc, out.getvalue(), err.getvalue()

    def invalid(self, *args):
        rc, out, err = self.invoke(*args)
        self.assertEqual(rc, 2, (out[:100], err))
        self.assertEqual(out, "")
        self.assertTrue(err.startswith("ERROR: "))
        self.assertNotIn("Unexpected internal error", err)
        self.assertNotIn("Traceback", err)
        return err

    def findings(self, **options):
        return cli.run_lint(self.deck, parse_config_dict(options)).findings


class TestInput(Synthetic):

    def test_existing_slide_id_must_be_unique(self):
        self.change(PRES, lambda raw: raw.replace(b"</p:sldIdLst>", b'<p:sldId id="257" '
                    b'r:id="rIdSlide1"/></p:sldIdLst>'))
        self.invalid()

    def test_huge_range(self):
        self.assertEqual(cli.parse_slide_selection("1-" + "9" * 5000, 1), [1])

    def test_bad_inherited_root(self):
        for part in ["ppt/slideLayouts/slideLayout1.xml", "ppt/slideMasters/slideMaster1.xml"]:
            with self.subTest(part=part):
                self.build()
                self.change(part, lambda _: b"<x/>")
                self.invalid()

    def test_output_check_precedes_measurement(self):
        with patch.object(com, "is_com_available", return_value=False) as available:
            self.invalid("--mode", "com", "--out", str(self.deck))
            available.assert_not_called()

    def test_pass_and_determinism(self):
        self.build(h.xml_shape(2, "Inside", bbox=(100, 100, 100, 50),
                               paragraphs=[h.xml_paragraph([h.xml_run("Ready")])]),
                   h.xml_shape(3, "Outside zone", bbox=(250, 150, 100, 50)))
        opts = dict(margins=dict(left=30), text_patterns=dict(deny_patterns=["TBD"]),
                    keepout_zones=dict(zones=[dict(name="Zone", left=5, top=10, right=50, bottom=60)]))
        self.assertEqual(self.findings(**opts), [])
        first = self.invoke("--format", "json")
        self.assertEqual(first[0], 0)
        self.assertEqual(first, self.invoke("--format", "json"))

    def test_total_zip_limit(self):
        from deckink.errors import PackageError
        from deckink.opc import PptxPackage
        with self.assertRaisesRegex(PackageError, "uncompressed"):
            with PptxPackage(self.deck, max_total_bytes=1000):
                self.fail("Excessive package accepted")

    def test_output_aliases(self):
        link = self.root / "alias"
        link.hardlink_to(self.deck)
        for target in [self.deck, link]:
            with self.subTest(target=target), patch.object(Path, "write_text") as write:
                self.invalid("--out", str(target))
                write.assert_not_called()

    def test_bomless_dtd(self):
        for enc in ("utf-16-le", "utf-16-be"):
            with self.subTest(encoding=enc):
                self.build()
                self.change(SLIDE, lambda raw: ('<!DOCTYPE s [<!ENTITY x "safe">]>'
                            + raw.decode().split("?>")[1]).encode(enc))
                self.assertIn("DTD", self.invalid())

    def test_normalized_member_collision(self):
        self.change("ppt/slides/./slide1.xml", lambda _: b"<x/>")
        self.invalid()

    def test_required_parts(self):
        for k in [TYPES, "_rels/.rels", "ppt/slideLayouts/slideLayout1.xml"]:
            with self.subTest(part=k):
                self.build()
                self.change(k, None)
                self.invalid()

    def test_bad_relationships(self):
        for k, old, new in [
            (PRES, b"<p:sldIdLst>", b'<p:sldIdLst><p:sldId id="991"/>'),
            (RELS, b"relationships/slide", b"relationships/image"),
            (RELS, b"</Relationships>", b'<Relationship Id="rIdSlide1" Type="other" '
             b'Target="slides/slide1.xml"/></Relationships>'),
            (RELS, b"slides/slide1.xml", b"../../outside.xml"),
        ]:
            with self.subTest(change=new):
                self.build()
                self.change(k, lambda data: data.replace(old, new))
                self.invalid()

    def test_invalid_slide_structure(self):
        for data in [b"<x/>", b'<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>']:
            with self.subTest(xml=data):
                self.change(SLIDE, lambda _: data)
                self.invalid()

    def test_invalid_coordinates(self):
        for value in ["NaN", "inf", "bad"]:
            with self.subTest(value=value):
                self.build(h.xml_shape(2, "Test").replace('x="635000"', f'x="{value}"'))
                self.invalid()

    def test_duplicate_json_keys(self):
        conf = self.root / "test.json"
        conf.write_text('{"canvas":{"enabled":false,"enabled":true}}', encoding="utf-8")
        self.assertIn("duplicate", self.invalid("--config", str(conf)).lower())

    def test_empty_checks(self):
        self.invalid("--only", "canvas-bounds", "--skip", "canvas-bounds")
        self.invalid("--only", "safe-margins")
        self.invalid("--only", "unit-split")

    def test_clipped_range(self):
        with patch.object(cli, "range", wraps=range, create=True) as ranges:
            self.assertEqual(cli.parse_slide_selection("1-9999", 1), [1])
            ranges.assert_called_once_with(1, 2)

    def test_resource_limits(self):
        b = h.DeckBuilder()
        for _ in range(2):
            b.add_slide().shapes_xml.extend(
                h.xml_shape(n, f"S{n}", bbox=(50 + n * 20, 50, 100, 50),
                            paragraphs=[h.xml_paragraph([h.xml_run(f"S{n}")])])
                for n in [2, 3]
            )
        b.write(self.deck)
        # The comparison budget is per slide. Exceed it on one slide.
        b.slides[0].shapes_xml.append(
            h.xml_shape(4, "Third", bbox=(130, 50, 100, 50),
                        paragraphs=[h.xml_paragraph([h.xml_run("Third")])])
        )
        b.write(self.deck)
        for key, cap in [("MAX_SHAPES", 3), ("MAX_COMPARISONS", 1), ("MAX_FINDINGS", 1)]:
            with self.subTest(key=key), patch("deckink.limits." + key, cap):
                self.assertIn("limit", self.invalid().lower())

    def test_public_quickstart(self):
        root = Path(__file__).resolve().parents[1]
        intro = (root / "README.md").read_text(encoding="utf-8").split("## Features")[0]
        for marker in ("## Why", "30-second", "skipped_com_checks", "--mode xml",
                       "--mode com", "--mode auto", "ci.yml/badge.svg"):
            self.assertIn(marker, intro)
        self.assertIn("venv/", (root / ".gitignore").read_text().splitlines())
        self.assertIn("Windows", (root / "pyproject.toml").read_text().split("description = ")[1].splitlines()[0])


def payload(*shapes):
    return dict(slide_width_pt=960, slide_height_pt=540,
                slides=[dict(slide_number=1, shapes=list(shapes))])


def box(**kw):
    return dict(dict(left=0, top=0, width=100, height=100), **kw)


class TestCom(Synthetic):

    def test_bad_nested_measurements(self):
        shape = dict(name="A", shape_id="1", is_table=False, shape_bbox=box(),
                     text_bbox=box(), paragraphs=[dict(text="A", lines=[dict(box(), text="A")])])
        def parse(**change):
            return com.parse_com_payload(payload(dict(shape, **change)), expected_slides=[1])
        self.assertEqual(len(parse().slides), 1)
        for bad in [dict(shape_id=None), dict(paragraphs=[]), dict(paragraphs=[{}]),
                    dict(paragraphs=[dict(text="A", lines=[])]), dict(text_bbox=None)]:
            with self.subTest(bad=bad), self.assertRaises(ComError):
                parse(**bad)

    def test_special_path_is_one_argument(self):
        path = self.root / "O'Brien & \u00e9 $test.pptx"
        path.write_bytes(self.deck.read_bytes())
        fake = subprocess.CompletedProcess([], 0, json.dumps(payload()), "")
        with patch.object(sys, "platform", "win32"), patch.object(
            com.shutil, "which", return_value="powershell.exe"
        ), patch.object(com.subprocess, "run", return_value=fake) as run:
            com.measure_deck_com(path, [1])
            cmd = run.call_args.args[0]
            copy = Path(cmd[cmd.index("-DeckPath") + 1])
            self.assertNotEqual(copy, path.resolve())
            self.assertFalse(copy.exists())
            self.assertEqual(cmd.count("-DeckPath"), 1)
            self.assertNotIn(path.name, com._POWERSHELL_SCRIPT)
            self.assertFalse(run.call_args.kwargs.get("shell", False))

    def test_macro_gate(self):
        for member, update in [
            (TYPES, lambda raw: raw.replace(b"presentation.main+xml", b"presentation.macroEnabled.main+xml")),
            ("ppt/vbaProject.bin", lambda _: b"synthetic"),
            (TYPES, lambda raw: raw.replace(b"</Types>", b'<Default Extension="bin" '
             b'ContentType="application/vnd.ms-office.vbaProject"/></Types>')),
        ]:
            for mode in ("auto", "com"):
                with self.subTest(part=member, mode=mode), patch.object(
                    com, "is_com_available", return_value=True
                ) as available, patch.object(com, "measure_deck_com") as measure:
                    self.build()
                    self.change(member, update)
                    self.assertRegex(self.invalid("--mode", mode), "(?i)macro|VBA")
                    available.assert_not_called()
                    measure.assert_not_called()

    def test_com_ownership(self):
        helper = com._POWERSHELL_SCRIPT
        self.assertNotIn(".Quit(", helper)
        self.assertNotIn("DisplayAlerts =", helper)
        self.assertIn("$pres.Close()", helper)
        self.assertIn("$app.AutomationSecurity = 3", helper)
        self.assertIn("$app.AutomationSecurity = $previousSecurity", helper)
        self.assertIn("Presentations.Open", helper)
        self.assertNotIn("$paras.Item", helper)

    def test_cooperative_timeout(self):
        self.assertIn("Stopwatch", com._POWERSHELL_SCRIPT)
        self.assertIn("Check-Deadline", com._POWERSHELL_SCRIPT)
        with patch.object(sys, "platform", "win32"), patch.object(
            com.shutil, "which", return_value="powershell.exe"
        ), patch.object(com.subprocess, "run", side_effect=subprocess.TimeoutExpired([], 1)) as run:
            with self.assertRaises(ComError):
                com.measure_deck_com(self.deck, [1], timeout_sec=1)
            self.assertGreater(run.call_args.kwargs["timeout"], 1)
            cmd = run.call_args.args[0]
            self.assertFalse(Path(cmd[cmd.index("-File") + 1]).exists())

    def test_invalid_measurements(self):
        shape = dict(name="A", shape_id="1", is_table=False, shape_bbox=box(),
                     text_bbox=None, paragraphs=[])
        for data in [
            dict(payload(), slides=[]), dict(payload(), slides=payload()["slides"] * 2),
            dict(payload(), slide_width_pt=0), dict(payload(), slide_height_pt=float("inf")),
            dict(payload(), slides=[dict(slide_number=2, shapes=[])]),
            payload(dict(shape, is_table="false")), payload(dict(shape, shape_id={})),
            payload(dict(shape, shape_bbox=box(width=-1))),
            payload(dict(shape, text_bbox=box(top=float("nan")))),
            payload(dict(shape, measurement_error="cannot measure")),
            payload(dict(name="no bounds")),
        ]:
            proc = subprocess.CompletedProcess([], 0, json.dumps(data), "")
            with self.subTest(data=data), patch.object(sys, "platform", "win32"), patch.object(
                com, "is_com_available", return_value=True
            ), patch.object(com.shutil, "which", return_value="powershell.exe"), patch.object(
                com.subprocess, "run", return_value=proc
            ):
                self.invalid("--mode", "com")

    def test_rendered_limits(self):
        data = payload(*[dict(name=str(i), shape_bbox=box(), text_bbox=box()) for i in range(3)])
        for key in ["MAX_SHAPES", "MAX_COMPARISONS", "MAX_FINDINGS"]:
            with self.subTest(limit=key), patch("deckink.limits." + key, 1):
                from deckink.errors import DeckinkError
                with self.assertRaises(DeckinkError):
                    evaluate_rendered_checks(com.parse_com_payload(data), parse_config_dict({}),
                                             set(ALL_RENDERED_CHECKS))

    def test_unit_manual_break(self):
        lines = [{"text": "50\v"}, {"text": "kHz"}]
        deck = com.parse_com_payload(payload(dict(name="Test", shape_bbox=box(),
                                      paragraphs=[dict(text="50 kHz", lines=lines)])))
        self.assertEqual(len(evaluate_rendered_checks(deck, parse_config_dict({}), {"unit-split"})), 1)

    def test_overlaid_tables(self):
        data = payload(*[dict(name=str(y), is_table=True, shape_bbox=box(top=y)) for y in [0, 30]])
        self.assertEqual(evaluate_rendered_checks(com.parse_com_payload(data), parse_config_dict(
            {"tables": {"bottom_align_enabled": True}}), {"table-bottom-align"}), [])


class TestGeometry(Synthetic):

    def test_nested_nonzero_offsets_and_flip(self):
        shape = h.xml_shape(4, "Nested", bbox=(12, 15, 5, 10))
        inner = h.xml_group(3, "Inner", (30, 40, 40, 40), (10, 10, 20, 20), [shape])
        outer = h.xml_group(2, "Outer", (100, 100, 200, 300), (20, 30, 100, 100), [inner])
        for flip, expected in [(False, [128, 160, 148, 220]), (True, [128, 280, 148, 340])]:
            with self.subTest(flip=flip):
                self.build(outer.replace("<a:xfrm>", '<a:xfrm flipV="1">', 1) if flip else outer,
                           builder=h.DeckBuilder(width_pt=100))
                self.assertEqual(self.findings()[0].details["bbox_pt"], expected)

    def test_forbid_and_max_border(self):
        self.build(h.xml_picture(2, "Picture", "rId1", (0, 0, 100, 100), border_pt=2),
                   media={"rId1": ("test.png", h.make_png(200, 200))})
        for opts in [dict(border_mode="forbid"), dict(max_border_pt=1)]:
            self.assertEqual([f.check_id for f in self.findings(images=opts)], ["image-border"])

    def test_chart_bounds(self):
        try:
            from pptx import Presentation
            from pptx.chart.data import ChartData
            from pptx.enum.chart import XL_CHART_TYPE
            from pptx.util import Pt
        except ImportError:
            self.skipTest("Test extra unavailable")
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        data = ChartData()
        data.categories = ["one"]
        data.add_series("sample", (1,))
        slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(-10), Pt(90), Pt(220), Pt(190), data)
        prs.save(self.deck)
        self.assertEqual([f.check_id for f in self.findings()], ["canvas-bounds"])

    def test_group_orientation(self):
        for attr in ['flipH="1"', 'rot="10800000"']:
            for x in [0, 80]:
                with self.subTest(attr=attr, x=x):
                    child = h.xml_shape(3, "Child", bbox=(x, 20, 20, 20))
                    group = h.xml_group(2, "Group", (870, 20, 100, 100), (0, 0, 100, 100), [child])
                    self.build(group.replace("<a:xfrm>", f"<a:xfrm {attr}>", 1))
                    hits = self.findings(margins=dict(right=10), keepout_zones=dict(
                        zones=[dict(name="Right", left=940, right=960, top=20, bottom=120)]))
                    self.assertEqual({f.check_id for f in hits}, {
                        "keepout-zones", "canvas-bounds", "safe-margins"} if x == 0 else set())

    def test_master_by_type(self):
        def ph(i, kind, idx, x=None):
            return h.xml_shape(i, kind, bbox=None if x is None else (x, 10, 50, 50),
                               is_ph=True, ph_type=kind, ph_idx=idx)
        b = h.DeckBuilder(layout_shapes_xml=[ph(2, "obj", "2")],
                          master_shapes_xml=[ph(3, "body", "1", -20), ph(4, "dt", "2", 50)])
        self.build(ph(5, "obj", "2"), builder=b)
        self.assertEqual([f.check_id for f in self.findings()], ["canvas-bounds"])

    def test_alternate_content(self):
        choice = h.xml_shape(2, "Choice", bbox=(-5, 0, 100, 20))
        fallback = choice.replace("Choice", "Fallback")
        for prefix in ["p", "unknown"]:
            with self.subTest(prefix=prefix):
                self.build('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/'
                           'markup-compatibility/2006" xmlns:unknown="urn:unknown">'
                           f'<mc:Choice Requires="{prefix}">{choice}</mc:Choice>'
                           f'<mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>')
                self.assertEqual([f.shape for f in self.findings()],
                                 ["Choice" if prefix == "p" else "Fallback"])

    def test_connector_keepout(self):
        self.build(h.xml_connector(2, "Cross", (10, 50, 200, 0)),
                   h.xml_connector(3, "Clear", (10, 90, 200, 0)))
        hits = self.findings(keepout_zones=dict(zones=[
            dict(name="Zone", left=40, right=70, top=30, bottom=70)]))
        self.assertEqual([f.shape for f in hits], ["Cross"])

    def test_small_overlap(self):
        self.build(h.xml_shape(2, "Thin", bbox=(20, 20, 1.5, 50)),
                   h.xml_shape(3, "Other", bbox=(20, 20, 10, 50)))
        self.assertEqual(len(self.findings(overlap=dict(mode="all", min_overlap_pt=1))), 1)
        self.assertEqual(self.findings(overlap=dict(mode="all")), [])
        self.build(
            h.xml_shape(2, "Thin", bbox=(18.0, 20, 1.8, 50),
                        paragraphs=[h.xml_paragraph([h.xml_run("A")])]),
            h.xml_shape(3, "Other", bbox=(18.6, 20, 10, 50),
                        paragraphs=[h.xml_paragraph([h.xml_run("B")])]),
        )
        self.assertEqual(len(self.findings(overlap=dict(min_overlap_pt=1))), 1)
        self.assertEqual(self.findings(), [])

    def test_role_glob(self):
        self.build(h.xml_shape(2, "Body"))
        self.assertEqual(self.findings(keepout_zones=dict(ignore_roles=["Sha*"], zones=[
            dict(name="Zone", left=40, right=70, top=30, bottom=70)])), [])

    def test_picture_percentages(self):
        for src, dest, expected in [(200, '<a:fillRect/>', []),
                                    (100, '<a:fillRect l="50000"/>', ["image-aspect"])]:
            with self.subTest(width=src):
                pic = h.xml_picture(2, "Image", "rId1", (10, 10, 100, 100),
                                    crop=(25000, 0, 25000, 0) if src == 200 else None)
                self.build(pic.replace('"25000"', '"25%"').replace("<a:fillRect/>", dest),
                           media={"rId1": ("test.png", h.make_png(src, 100))})
                hits = self.findings(only=["image-aspect"])
                self.assertEqual([f.check_id for f in hits], expected)


class TestText(Synthetic):

    def test_presentation_default_and_fallback(self):
        style = ('<p:defaultTextStyle><a:lvl1pPr><a:defRPr sz="600"/></a:lvl1pPr>'
                 '</p:defaultTextStyle>')
        for xml, size, source in [(None, 18, "ooxml_fallback"), (style, 6, "presentation_default")]:
            builder = h.DeckBuilder(master_tx_styles_xml="<p:txStyles/>", pres_default_style_xml=xml)
            self.build(h.xml_shape(2, "Style", paragraphs=[h.xml_paragraph([h.xml_run("Text")])]),
                       builder=builder)
            details = self.findings(typography=dict(min_font_pt=19))[0].details
            self.assertEqual((details["min_font_pt"], details["source"]), (size, source))

    def test_empty_notes_and_closed_comments(self):
        builder = h.DeckBuilder()
        slide = builder.add_slide()
        slide.notes_text = "  "
        slide.modern_comments = [("Done", "closed")]
        builder.write(self.deck)
        self.assertEqual(self.findings(comments_notes=dict(notes_enabled=True)), [])

    def test_script_fonts(self):
        run = h.xml_run("a\u4e00", font="Allowed").replace(
            "</a:rPr>", '<a:ea typeface="Denied"/></a:rPr>')
        self.build(h.xml_shape(2, "Mixed", paragraphs=[h.xml_paragraph([run])]))
        for allowed, bad in [("Allowed", "Denied"), ("Denied", "Allowed")]:
            with self.subTest(allowed=allowed):
                hits = self.findings(typography=dict(allowed_fonts=[allowed]))
                self.assertEqual([f.details["disallowed_fonts"] for f in hits], [[bad]])

    def test_unresolved_family(self):
        self.build(h.xml_shape(2, "Text", paragraphs=[h.xml_paragraph([h.xml_run("A")])]))
        self.change("ppt/theme/theme1.xml", lambda x: x.replace(b'typeface="Calibri"', b'typeface=""'))
        hits = self.findings(typography=dict(allowed_fonts=["Allowed"]))
        self.assertEqual([f.check_id for f in hits], ["font-family"])

    def test_partial_style(self):
        style = ('<a:lstStyle><a:defPPr><a:defRPr sz="600"/></a:defPPr>'
                 '<a:lvl1pPr><a:defRPr b="1"/></a:lvl1pPr></a:lstStyle>')
        self.build(h.xml_shape(2, "Style", paragraphs=[h.xml_paragraph([h.xml_run("A")])],
                               lst_style_xml=style))
        self.assertEqual([f.details["min_font_pt"] for f in self.findings()], [6])

    def test_percent_autofit(self):
        self.build(h.xml_shape(2, "Text", paragraphs=[h.xml_paragraph([h.xml_run("A", size_pt=12)])],
                               autofit_scale=50000).replace('"50000"', '"50%"'))
        self.assertEqual([f.details["min_font_pt"] for f in self.findings()], [6])

    def test_grouped_notes(self):
        builder = h.DeckBuilder()
        builder.add_slide().notes_text = " "
        builder.write(self.deck)
        shape = h.xml_shape(2, "Memo", paragraphs=[h.xml_paragraph([h.xml_run("Text")])])
        group = h.xml_group(3, "Notes", (0, 0, 100, 100), (0, 0, 100, 100), [shape])
        self.change("ppt/notesSlides/notesSlide1.xml",
                    lambda xml: xml.replace(b"</p:spTree>", group.encode() + b"</p:spTree>"))
        self.assertEqual(len(self.findings(comments_notes=dict(notes_enabled=True))), 1)
