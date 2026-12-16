"""Tests for Group B rendered checks, COM adapter mocking, timeouts, and live COM gate."""

from __future__ import annotations

import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest import mock

REPO_ROOT = Path(__file__).resolve().parent.parent
SRC_DIR = REPO_ROOT / "src"
TESTS_DIR = Path(__file__).resolve().parent
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))
if str(TESTS_DIR) not in sys.path:
    sys.path.insert(0, str(TESTS_DIR))

import helpers  # noqa: E402
from deckink.checks_rendered import evaluate_rendered_checks  # noqa: E402
from deckink.cli import main as cli_main  # noqa: E402
from deckink.com_adapter import measure_deck_com, parse_com_payload  # noqa: E402
from deckink.config import LintConfig, parse_config_dict  # noqa: E402
from deckink.errors import ComError  # noqa: E402
from deckink.models import ALL_RENDERED_CHECKS  # noqa: E402


def _measurement_cases(root: Path) -> tuple[Path, Path]:
    """Two independent writers, same explicit break and undersized text box."""
    from pptx import Presentation
    from pptx.enum.text import MSO_AUTO_SIZE
    from pptx.util import Pt

    builder = helpers.DeckBuilder()
    paragraph = helpers.xml_paragraph([
        helpers.xml_run("50", size_pt=30), "<a:br/>", helpers.xml_run("kHz", size_pt=30)
    ])
    shape = helpers.xml_shape(2, "Overflow", bbox=(80, 80, 240, 12), paragraphs=[paragraph])
    builder.add_slide().shapes_xml.append(
        shape.replace("<a:bodyPr/>", "<a:bodyPr><a:noAutofit/></a:bodyPr>")
    )
    fixture = builder.write(root / "builder.pptx")
    reference = root / "reference.pptx"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    frame = slide.shapes.add_textbox(Pt(80), Pt(80), Pt(240), Pt(12)).text_frame
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.text = "50\vkHz"
    frame.paragraphs[0].font.size = Pt(30)
    prs.save(reference)

    return fixture, reference


class TestRenderedChecksAndCom(unittest.TestCase):
    def setUp(self) -> None:
        td = tempfile.TemporaryDirectory(prefix="deckink_com_test_")
        self.addCleanup(td.cleanup)
        self.root = Path(td.name)
        builder = helpers.DeckBuilder()
        s = builder.add_slide()
        s.shapes_xml.append(
            helpers.xml_shape(
                2,
                "Clean Box",
                bbox=(50, 50, 300, 100),
                paragraphs=[helpers.xml_paragraph([helpers.xml_run("Hello", size_pt=14)])],
            )
        )
        self.deck = builder.write(self.root / "clean.pptx")

    def test_parse_com_payload_validation(self) -> None:
        with self.assertRaises(ComError):
            parse_com_payload("not a dict")
        with self.assertRaises(ComError):
            parse_com_payload({"slide_width_pt": 960})
        with self.assertRaises(ComError):
            parse_com_payload({"slide_width_pt": 960, "slide_height_pt": 540, "slides": [{"slide_number": 0}]})
        with self.assertRaises(ComError):
            parse_com_payload(
                {
                    "slide_width_pt": 960,
                    "slide_height_pt": 540,
                    "slides": [{"slide_number": 1, "shapes": [{"name": ""}]}],
                }
            )

    def test_all_group_b_rules_fail_and_pass(self) -> None:
        payload = {
            "slide_width_pt": 960.0,
            "slide_height_pt": 540.0,
            "slides": [
                {
                    "slide_number": 1,
                    "shapes": [
                        # 1. rendered-bounds FAIL (right = 975 > 960) & rendered-overflow FAIL (text right > shape right)
                        {
                            "shape_id": "2",
                            "name": "Wide Text",
                            "is_table": False,
                            "shape_bbox": {"left": 700, "top": 40, "width": 240, "height": 50},
                            "text_bbox": {"left": 700, "top": 40, "width": 275, "height": 50},
                            "paragraphs": [
                                {
                                    "text": "Single line",
                                    "lines": [{"text": "Single line"}],
                                }
                            ],
                        },
                        # 2 & 3. rendered-text-overlap FAIL + orphan-wrap WARN + unit-split WARN
                        {
                            "shape_id": "3",
                            "name": "Paragraph A",
                            "is_table": False,
                            "shape_bbox": {"left": 50, "top": 120, "width": 300, "height": 120},
                            "text_bbox": {"left": 55, "top": 125, "width": 280, "height": 90},
                            "paragraphs": [
                                {
                                    "text": "Switching frequency reaches 50 kHz in steady state.",
                                    "lines": [
                                        {"text": "Switching frequency reaches 50 "},
                                        {"text": "kHz in steady "},
                                        {"text": "state."},
                                    ],
                                },
                                {
                                    "text": "This line ends with 10 seconds without splitting.",
                                    "lines": [
                                        {"text": "This line ends with 10 "},
                                        {"text": "seconds without splitting."},
                                    ],
                                },
                                {
                                    "text": "Ignored phrase on short tail.",
                                    "lines": [
                                        {"text": "Ignored phrase on a wrapped line"},
                                        {"text": "Fig. 1"},
                                    ],
                                },
                            ],
                        },
                        {
                            "shape_id": "4",
                            "name": "Paragraph B",
                            "is_table": False,
                            "shape_bbox": {"left": 200, "top": 180, "width": 300, "height": 100},
                            "text_bbox": {"left": 210, "top": 185, "width": 250, "height": 60},
                            "paragraphs": [
                                {
                                    "text": "Duty ratio is 45.5 % nominal",
                                    "lines": [
                                        {"text": "Duty ratio is 45.5"},
                                        {"text": "% nominal value here"},
                                    ],
                                }
                            ],
                        },
                        # 4 & 5. Side-by-side tables misaligned by 8.0 pt (> 3.0 pt) -> table-bottom-align WARN
                        {
                            "shape_id": "5",
                            "name": "Table Left",
                            "is_table": True,
                            "shape_bbox": {"left": 50, "top": 320, "width": 400, "height": 120},
                            "text_bbox": None,
                            "paragraphs": [],
                        },
                        {
                            "shape_id": "6",
                            "name": "Table Right",
                            "is_table": True,
                            "shape_bbox": {"left": 500, "top": 320, "width": 400, "height": 128},
                            "text_bbox": None,
                            "paragraphs": [],
                        },
                    ],
                }
            ],
        }
        deck = parse_com_payload(payload)
        cfg = parse_config_dict(
            {
                "com": {"orphan_ignore_phrases": ["Fig. 1"]},
                "tables": {"bottom_align_enabled": True, "bottom_align_tolerance_pt": 3.0},
            }
        )
        findings = evaluate_rendered_checks(deck, cfg, set(ALL_RENDERED_CHECKS))
        ids = [f.check_id for f in findings]
        self.assertIn("rendered-bounds", ids)
        self.assertIn("rendered-overflow", ids)
        self.assertIn("rendered-text-overlap", ids)
        self.assertIn("orphan-wrap", ids)
        self.assertIn("unit-split", ids)
        self.assertIn("table-bottom-align", ids)

        # Ensure "10" / "seconds" did NOT falsely trigger unit-split for "s"
        unit_findings = [f for f in findings if f.check_id == "unit-split"]
        self.assertEqual(len(unit_findings), 2)
        self.assertEqual({f.details["unit"] for f in unit_findings}, {"kHz", "%"})

        # Ensure "Fig. 1" was ignored by orphan-wrap, leaving only "state."
        orphan_findings = [f for f in findings if f.check_id == "orphan-wrap"]
        self.assertEqual(len(orphan_findings), 1)
        self.assertEqual(orphan_findings[0].details["tail"], "state.")

        # Passing payload produces zero findings
        clean_payload = {
            "slide_width_pt": 960.0,
            "slide_height_pt": 540.0,
            "slides": [
                {
                    "slide_number": 1,
                    "shapes": [
                        {
                            "shape_id": "1",
                            "name": "OK Box",
                            "is_table": False,
                            "shape_bbox": {"left": 50, "top": 50, "width": 400, "height": 100},
                            "text_bbox": {"left": 54, "top": 54, "width": 380, "height": 80},
                            "paragraphs": [
                                {
                                    "text": "Clean wrapped text with plenty of trailing words.",
                                    "lines": [
                                        {"text": "Clean wrapped text with plenty of"},
                                        {"text": "trailing words on the final line."},
                                    ],
                                }
                            ],
                        },
                        {
                            "shape_id": "2",
                            "name": "Table A",
                            "is_table": True,
                            "shape_bbox": {"left": 50, "top": 200, "width": 380, "height": 100},
                            "text_bbox": None,
                            "paragraphs": [],
                        },
                        {
                            "shape_id": "3",
                            "name": "Table B",
                            "is_table": True,
                            "shape_bbox": {"left": 480, "top": 200, "width": 380, "height": 102},
                            "text_bbox": None,
                            "paragraphs": [],
                        },
                    ],
                }
            ],
        }
        clean_findings = evaluate_rendered_checks(
            parse_com_payload(clean_payload), cfg, set(ALL_RENDERED_CHECKS)
        )
        self.assertEqual(clean_findings, [])

    def test_table_bottom_align_target_pt_and_stacked_tables(self) -> None:
        # Stacked tables (non-overlapping vertical spans) should NOT be flagged against each other
        stacked = parse_com_payload(
            {
                "slide_width_pt": 960.0,
                "slide_height_pt": 540.0,
                "slides": [
                    {
                        "slide_number": 1,
                        "shapes": [
                            {
                                "shape_id": "1",
                                "name": "Top Table",
                                "is_table": True,
                                "shape_bbox": {"left": 50, "top": 50, "width": 300, "height": 100},
                                "text_bbox": None,
                            },
                            {
                                "shape_id": "2",
                                "name": "Bottom Table",
                                "is_table": True,
                                "shape_bbox": {"left": 50, "top": 250, "width": 300, "height": 100},
                                "text_bbox": None,
                            },
                        ],
                    }
                ],
            }
        )
        cfg_side = parse_config_dict({"tables": {"bottom_align_enabled": True}})
        self.assertEqual(evaluate_rendered_checks(stacked, cfg_side, {"table-bottom-align"}), [])

        # Target alignment mode checks every table against target_pt
        cfg_target = parse_config_dict({"tables": {"bottom_align_target_pt": 350.0}})
        res = evaluate_rendered_checks(stacked, cfg_target, {"table-bottom-align"})
        self.assertEqual([f.shape for f in res], ["Top Table"])

    def test_non_windows_com_exit_2_and_auto_fallback(self) -> None:
        import io
        from contextlib import redirect_stderr, redirect_stdout

        def invoke(args: list[str]) -> tuple[int, str, str]:
            out, err = io.StringIO(), io.StringIO()
            with redirect_stdout(out), redirect_stderr(err):
                rc = cli_main(args)
            return rc, out.getvalue(), err.getvalue()

        with mock.patch("deckink.com_adapter.is_com_available", return_value=False):
            rc, out, err = invoke(["lint", str(self.deck), "--mode", "com"])
            self.assertEqual(rc, 2)
            self.assertEqual(out, "")
            self.assertTrue(err.startswith("ERROR: "), err)
            self.assertNotIn("Traceback", err)

            rc_a, out_a, err_a = invoke(["lint", str(self.deck), "--mode", "auto", "--format", "json"])
            self.assertEqual(rc_a, 0, err_a)
            payload = json.loads(out_a)
            self.assertEqual(payload["mode"], "auto")
            self.assertFalse(payload["com_available"])
            self.assertIn("rendered-bounds", payload["summary"]["skipped_com_checks"])

    def test_com_timeout_and_error_handling_without_launching_powerpoint(self) -> None:
        with (
            mock.patch.object(sys, "platform", "win32"),
            mock.patch("deckink.com_adapter.shutil.which", return_value="powershell.exe"),
            mock.patch(
                "deckink.com_adapter.subprocess.run",
                side_effect=subprocess.TimeoutExpired(cmd=["powershell.exe"], timeout=5.0),
            ),
        ):
            with self.assertRaises(ComError) as ctx:
                measure_deck_com(self.deck, [1], timeout_sec=5.0)
            self.assertIn("timed out", str(ctx.exception))

        # Non-zero exit code from PowerShell helper
        fake_fail = subprocess.CompletedProcess(["powershell.exe"], 1, stdout="", stderr="COM init failed")
        with (
            mock.patch.object(sys, "platform", "win32"),
            mock.patch("deckink.com_adapter.shutil.which", return_value="powershell.exe"),
            mock.patch("deckink.com_adapter.subprocess.run", return_value=fake_fail),
        ):
            with self.assertRaises(ComError) as ctx2:
                measure_deck_com(self.deck, [1], timeout_sec=10.0)
            self.assertIn("COM init failed", str(ctx2.exception))

        # Malformed non-JSON stdout
        fake_bad_json = subprocess.CompletedProcess(["powershell.exe"], 0, stdout="not json", stderr="")
        with (
            mock.patch.object(sys, "platform", "win32"),
            mock.patch("deckink.com_adapter.shutil.which", return_value="powershell.exe"),
            mock.patch("deckink.com_adapter.subprocess.run", return_value=fake_bad_json),
        ):
            with self.assertRaises(ComError) as ctx3:
                measure_deck_com(self.deck, [1], timeout_sec=10.0)
            self.assertIn("invalid JSON", str(ctx3.exception))

        # Successful mocked subprocess returns parsed RenderedDeck and cleans temp script dir
        created_scripts: list[Path] = []

        def fake_ok(cmd, **kwargs):
            file_idx = cmd.index("-File") + 1
            script_p = Path(cmd[file_idx])
            created_scripts.append(script_p)
            self.assertTrue(script_p.is_file())
            payload = {
                "slide_width_pt": 960.0,
                "slide_height_pt": 540.0,
                "slides": [{"slide_number": 1, "shapes": [{
                    "shape_id": "2", "name": "Clean Box", "is_table": False,
                    "shape_bbox": dict(left=50, top=50, width=300, height=100),
                    "text_bbox": dict(left=55, top=55, width=60, height=14),
                    "paragraphs": [{"text": "Hello", "lines": [
                        dict(text="Hello", left=55, top=55, width=60, height=14)]}],
                }]}],
            }
            return subprocess.CompletedProcess(cmd, 0, stdout=json.dumps(payload), stderr="")

        with (
            mock.patch.object(sys, "platform", "win32"),
            mock.patch("deckink.com_adapter.shutil.which", return_value="powershell.exe"),
            mock.patch("deckink.com_adapter.subprocess.run", side_effect=fake_ok),
        ):
            res = measure_deck_com(self.deck, [1], timeout_sec=10.0)
            self.assertEqual(len(res.slides), 1)
            self.assertEqual(len(created_scripts), 1)
            self.assertFalse(created_scripts[0].exists())

    @unittest.skipUnless(
        os.environ.get("DECKINK_LIVE_COM") == "1",
        "Live PowerPoint COM tests are opt-in (set DECKINK_LIVE_COM=1)",
    )
    def test_live_powerpoint_com_smoke(self) -> None:
        for path in _measurement_cases(self.root):
            with self.subTest(deck=path.name):
                rendered = measure_deck_com(path, [1], timeout_sec=30.0)
                checks = {"rendered-overflow", "unit-split"}
                hits = evaluate_rendered_checks(rendered, LintConfig(), checks)
                self.assertEqual({f.check_id for f in hits}, checks)
                self.assertEqual([f.details["unit"] for f in hits if f.check_id == "unit-split"], ["kHz"])


if __name__ == "__main__":
    unittest.main()
