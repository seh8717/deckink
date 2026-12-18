"""Offline package, reporting, and Office boundary regressions."""

from contextlib import redirect_stdout
import hashlib
import io
import json
import os
from pathlib import Path
import subprocess
import sys
from unittest.mock import patch
import xml.etree.ElementTree as ET
import zipfile

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
import helpers as h
from test_regressions import Synthetic, box, payload, PRES, RELS, TYPES
from deckink import cli, com_adapter as com
from deckink.checks_rendered import evaluate_rendered_checks
from deckink.config import LintConfig
from deckink.opc import NS_A, NS_P, NS_R, NS_PR

MASTER = "ppt/slideMasters/slideMaster1.xml"
LAYOUT = "ppt/slideLayouts/slideLayout1.xml"
THEME = "ppt/theme/theme1.xml"
SREL = "ppt/slides/_rels/slide1.xml.rels"


class TestPackage(Synthetic):
    def test_presentationml_structure(self):
        ns = dict(p=NS_P, a=NS_A, r=NS_R)
        with zipfile.ZipFile(self.deck) as z:
            def read(k):
                return ET.fromstring(z.read(k))

            types = {e.get("PartName"): e.get("ContentType") for e in read(TYPES)}
            for path, suffix in [(PRES, "presentation.main"), (MASTER, "slideMaster"),
                                 (LAYOUT, "slideLayout"), ("ppt/slides/slide1.xml", "slide"),
                                 (THEME, "theme")]:
                self.assertTrue(types["/" + path].endswith("." + suffix + "+xml"))
            pres = read(PRES)
            self.assertIsNotNone(pres.find("p:notesSz", ns))
            self.assertGreaterEqual(int(pres.find("p:sldIdLst/p:sldId", ns).get("id")), 256)
            master = read(MASTER)
            self.assertIsNotNone(master.find("p:clrMap", ns))
            for root, tag, rel, role in [
                (pres, "sldMasterId", RELS, "slideMaster"),
                (master, "sldLayoutId", "ppt/slideMasters/_rels/slideMaster1.xml.rels", "slideLayout"),
            ]:
                node = root.find(f"p:{tag}Lst/p:{tag}", ns)
                self.assertGreaterEqual(int(node.get("id")), 2**31)
                rid = node.get(f"{{{NS_R}}}id")
                self.assertTrue(any(x.get("Id") == rid and x.get("Type") == NS_R + "/" + role
                                    for x in read(rel)))
            elements = read(THEME).find("a:themeElements", ns)
            self.assertEqual(len(elements.find("a:clrScheme", ns)), 12)
            for name in ["fillStyleLst", "lnStyleLst", "effectStyleLst", "bgFillStyleLst"]:
                self.assertGreaterEqual(len(elements.find("a:fmtScheme/a:" + name, ns)), 3)
            for slot in ["latin", "ea", "cs"]:
                self.assertIsNotNone(elements.find("a:fontScheme/a:minorFont/a:" + slot, ns))

    def test_measurement_inputs_offline(self):
        try:
            from pptx import Presentation
        except ImportError:
            self.skipTest("Test extra unavailable")
        from test_rendered_and_com import _measurement_cases
        for path in _measurement_cases(self.root):
            with self.subTest(deck=path.name):
                shape = Presentation(path).slides[0].shapes[0]
                self.assertEqual(shape.text, "50\vkHz")
                self.assertEqual(shape.height.pt, 12)
                with cli.PptxPackage(path) as pkg:
                    pkg.validate_for_com()
                    self.assertEqual(com._expected_text(pkg, [1]), {(1, "2"): "50kHz"})

    def test_fixture_roundtrip(self):
        try:
            from pptx import Presentation
        except ImportError:
            self.skipTest("Test extra unavailable")
        prs = Presentation(self.deck)
        self.assertEqual(len(prs.slide_masters), 1)
        self.assertEqual(len(prs.slide_layouts), 1)
        self.assertEqual(len(prs.slides), 1)
        self.assertEqual(prs.slides[0].slide_layout.part.partname, "/" + LAYOUT)

    def test_core_metadata(self):
        for name, mutate in [
            (TYPES, lambda _: b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'),
            (TYPES, lambda x: x.replace(b"presentation.main+xml", b"wrong+xml")),
            (RELS, lambda x: x.replace(b"<Relationship ", b'<Relationship xmlns="urn:other" ')),
            (PRES, lambda x: x.replace(b'id="256"', b'')),
            (PRES, lambda x: x.replace(b'id="256"', b'id="255"')),
            (PRES, lambda x: x.replace(b'id="257"', b'id="0256"')),
        ]:
            with self.subTest(part=name):
                b = h.DeckBuilder()
                b.add_slide()
                self.build(builder=b)
                self.change(name, mutate)
                self.invalid()

    def test_layout_relationship_required(self):
        self.change(SREL, None)
        self.change(LAYOUT, None)
        self.invalid()

    def test_metadata_choice(self):
        for name, end in [(TYPES, b"</Types>"), (RELS, b"</Relationships>")]:
            with self.subTest(part=name), patch.object(com, "is_com_available", return_value=False) as gate:
                self.build()
                branch = (b'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
                          b'<mc:Choice Requires="x"><Default ContentType="application/vnd.ms-office.vbaProject"/>'
                          b'</mc:Choice><mc:Fallback/></mc:AlternateContent>')
                self.change(name, lambda x: x.replace(end, branch + end))
                self.invalid("--mode", "auto")
                gate.assert_not_called()


class TestOutput(Synthetic):
    def test_policy_inputs_and_ads(self):
        policy = self.root / "rules.json"
        patterns = self.root / "patterns.txt"
        policy.write_text(json.dumps({"text_patterns": {"deny_patterns_file": patterns.name}}))
        patterns.write_text("TBD")
        for source in [policy, patterns]:
            link = source.with_suffix(".link")
            link.hardlink_to(source)
            for target in [source, link]:
                with self.subTest(target=target), patch.object(Path, "write_text"):
                    self.invalid("--config", str(policy), "--out", str(target))
        with patch.object(Path, "write_text"):
            self.invalid("--out", str(self.deck) + ":report")

    def test_atomic_race(self):
        target = self.root / "report"
        before = self.deck.read_bytes()
        replace = os.replace

        def race(src, dest):
            self.assertEqual(Path(src).parent, target.parent)
            target.hardlink_to(self.deck)
            replace(src, dest)

        with patch("os.replace", side_effect=race) as swap:
            self.assertEqual(self.invoke("--out", str(target))[0], 0)
            swap.assert_called_once()
        self.assertEqual(before, self.deck.read_bytes())
        self.assertIn("status=PASS", target.read_text())

    def test_report_limits(self):
        self.build(
            *[
                h.xml_shape(i, "Q" * 800, bbox=(50 + i * 20, 50, 100, 50),
                            paragraphs=[h.xml_paragraph([h.xml_run(f"T{i}")])])
                for i in range(2, 5)
            ]
        )
        hits = self.findings()
        self.assertTrue(hits)
        for f in hits:
            self.assertLess(len(f.shape), 256)
            self.assertLess(len(f.details["shape_a"]), 128)
            self.assertLess(len(f.message), 512)
        with patch("deckink.report.MAX_REPORT_BYTES", 100, create=True):
            for fmt in ["text", "json", "markdown"]:
                self.assertIn("limit", self.invalid("--format", fmt).lower())

    def test_inapplicable(self):
        cfg = self.root / "rules.json"
        for check, options in [
            ("canvas-bounds", {"slide_exemptions": [1]}),
            ("font-family", {"typography": {"family_enabled": True}}),
            ("text-patterns", {"text_patterns": {"enabled": True}}),
            ("keepout-zones", {"keepout_zones": {"enabled": True}}),
            ("safe-margins", {"margins": {"enabled": True}}),
            ("text-patterns", {"text_patterns": {"deny_patterns": [{"pattern": "abc", "message": ""}]}}),
        ]:
            with self.subTest(check=check):
                cfg.write_text(json.dumps(options))
                self.invalid("--only", check, "--config", str(cfg))

    def test_help_and_documentation(self):
        out = io.StringIO()
        with redirect_stdout(out):
            cli.main(["--help"])
        self.assertIn("Windows", out.getvalue())
        self.assertIn("PowerPoint", out.getvalue())
        readme = (Path(__file__).resolve().parents[1] / "README.md").read_text(encoding="utf-8")
        for text in ["0.70", "lowercase", "enclose"]:
            self.assertIn(text, readme)


class TestOffice(Synthetic):
    def test_verified_copy(self):
        original = self.deck.read_bytes()

        def run(cmd, **kw):
            copy = Path(cmd[cmd.index("-DeckPath") + 1])
            self.assertNotEqual(copy, self.deck)
            self.deck.write_bytes(b"changed")
            self.assertEqual(copy.read_bytes(), original)
            self.assertIn(hashlib.sha256(original).hexdigest(), cmd)
            return subprocess.CompletedProcess(cmd, 0, json.dumps(payload()), "")

        with patch.object(sys, "platform", "win32"), patch.object(com.shutil, "which", return_value="ps"), \
                patch.object(com.subprocess, "run", side_effect=run):
            com.measure_deck_com(self.deck, [1])
        self.assertIn("FileShare]::Read", com._POWERSHELL_SCRIPT)

    def test_security_mutex(self):
        ps = com._POWERSHELL_SCRIPT
        self.assertIn("Mutex", ps)
        steps = ["WaitOne", "$previousSecurity =", "AutomationSecurity = 3", "Presentations.Open",
                 "AutomationSecurity = $previousSecurity", "AutomationSecurity -ne $previousSecurity",
                 "ReleaseMutex"]
        order = [ps.index(x) for x in steps]
        self.assertEqual(order, sorted(order))

    def test_xml_measurements(self):
        self.build(h.xml_shape(2, "Text", paragraphs=[h.xml_paragraph([h.xml_run("Hello")])]))
        line = dict(box(), text="Hello")
        def measured(**changes):
            return dict(dict(name="Text", shape_id="2", is_table=False, shape_bbox=box(), text_bbox=box(),
                             paragraphs=[dict(text="Hello", lines=[line])]), **changes)
        for shapes in [[], [measured(), measured()], [measured(shape_id=" ")],
                       [measured(text_bbox=None, paragraphs=[])],
                       [measured(paragraphs=[dict(text="Hello", lines=[dict(line, measurement_error="failed")])])],
                       [measured(paragraphs=[dict(text="Hello", lines=[dict(line, text="Hel")])])],
                       [measured(paragraphs=[dict(text="Hel", lines=[dict(line, text="Hel")])])]]:
            fake = subprocess.CompletedProcess([], 0, json.dumps(payload(*shapes)), "")
            with self.subTest(case=str(shapes)[:60]), patch.object(sys, "platform", "win32"), \
                    patch.object(com, "is_com_available", return_value=True), \
                    patch.object(com.shutil, "which", return_value="ps"), \
                    patch.object(com.subprocess, "run", return_value=fake):
                self.invalid("--mode", "com")


class TestRules(Synthetic):
    def test_default_placeholder(self):
        layout = h.xml_shape(2, "Base", bbox=(-10, 0, 10, 10), ph_idx="0")
        for idx in [None, "00"]:
            with self.subTest(idx=idx):
                ph = h.xml_shape(3, "Child", bbox=None, is_ph=True, ph_idx=idx)
                self.build(ph, builder=h.DeckBuilder(layout_shapes_xml=[layout]))
                self.assertEqual(len(self.findings()), 1)
                self.assertEqual(self.findings(only=["safe-margins"],
                                               margins=dict(left=30, ignore_placeholders=["obj"])), [])
        self.build(h.xml_shape(2, "Object", is_ph=True))
        self.assertEqual(self.findings(keepout_zones=dict(ignore_roles=["obj"], zones=[
            dict(name="Zone", left=0, top=0, right=90, bottom=90)])), [])

    def test_supplemental_font(self):
        run = '<a:r><a:rPr lang="ko-KR"><a:ea typeface="+mn-ea"/></a:rPr><a:t>&#xAC00;</a:t></a:r>'
        self.build(h.xml_shape(2, "EA", paragraphs=[h.xml_paragraph([run])]))
        self.change(THEME, lambda x: x.replace(b"</a:minorFont>",
                    b'<a:font script="Hang" typeface="Supplement"/></a:minorFont>'))
        hits = self.findings(typography=dict(allowed_fonts=["Calibri"]))
        self.assertEqual([f.details["disallowed_fonts"] for f in hits], [["Supplement"]])
        self.assertEqual(self.findings(typography=dict(allowed_fonts=["Supplement"])), [])

    def test_exact_overlap(self):
        # Decimal EMU coordinates can produce 2.0000000000000018 pt.
        for x, expected in [(2.1, 0), (2.1 - 1 / 12700, 1)]:
            with self.subTest(x=x):
                self.build(
                    h.xml_shape(2, "A", bbox=(0.1, 10, 4, 10),
                                paragraphs=[h.xml_paragraph([h.xml_run("A")])]),
                    h.xml_shape(3, "B", bbox=(x, 10, 30, 10),
                                paragraphs=[h.xml_paragraph([h.xml_run("B")])]),
                )
                self.assertEqual(len(self.findings()), expected)

    def test_table_notes(self):
        b = h.DeckBuilder()
        b.add_slide().notes_text = ""
        b.write(self.deck)
        table = h.xml_table(8, "Memo", (10, 10, 40, 30), [[("Note", None, 12, "Calibri")]])
        group = h.xml_group(7, "G", (0, 0, 80, 80), (0, 0, 80, 80), [table])
        self.change("ppt/notesSlides/notesSlide1.xml",
                    lambda x: x.replace(b"</p:spTree>", group.encode() + b"</p:spTree>"))
        self.assertEqual(len(self.findings(comments_notes=dict(notes_enabled=True))), 1)

    def test_preset_line(self):
        self.build(h.xml_shape(2, "Line", bbox=(0, 50, 110, 0)).replace('prst="rect"', 'prst="line"'))
        self.assertEqual(len(self.findings(keepout_zones=dict(zones=[
            dict(name="Z", left=40, top=30, right=70, bottom=70)]))), 1)

    def test_empty_fill(self):
        for value in ["100%", "110%"]:
            pic = h.xml_picture(2, "P", "rId1", (0, 0, 50, 50))
            self.build(pic.replace("<a:fillRect/>", f'<a:fillRect l="{value}"/>'),
                       media={"rId1": ("img.png", h.make_png(10, 10))})
            self.assertEqual({f.check_id for f in self.findings()}, {"image-aspect", "image-dpi"})

    def test_reversed_clipped_range(self):
        self.invalid("--slides", "1,999-100")

    def test_scientific_units(self):
        for token in ["\u22125", "5e3", "-2.5E-3"]:
            lines = [dict(text=token + "\v"), dict(text="kHz")]
            deck = com.parse_com_payload(payload(dict(name="T", shape_bbox=box(), paragraphs=[
                dict(text=token + " kHz", lines=lines)])))
            self.assertEqual(len(evaluate_rendered_checks(deck, LintConfig(), {"unit-split"})), 1)

    def test_per_slide_budget(self):
        b = h.DeckBuilder()
        for _ in range(2):
            b.add_slide().shapes_xml.extend(
                h.xml_shape(i, "S", bbox=(50 + i * 20, 50, 100, 50),
                            paragraphs=[h.xml_paragraph([h.xml_run(f"S{i}")])])
                for i in (2, 3)
            )
        b.write(self.deck)
        with patch("deckink.limits.MAX_COMPARISONS", 1):
            self.assertEqual(self.invoke()[0], 0)

    def test_spatial_filter(self):
        self.build(*(h.xml_shape(i, "S", bbox=(i * 10, 20, 5, 5)) for i in range(2, 30)))
        with patch("deckink.limits.MAX_COMPARISONS", 1):
            self.assertEqual(self.invoke()[0], 0)

    def test_group_depth(self):
        self.build("<p:grpSp>" * 70 + h.xml_shape(2, "Deep") + "</p:grpSp>" * 70)
        self.assertIn("depth", self.invalid().lower())
