"""Tests for CLI options, strict JSON config, output formats, demo script, and AST hygiene."""

from __future__ import annotations

import ast
from contextlib import redirect_stderr, redirect_stdout
import hashlib
import io
import json
import os
from pathlib import Path
import subprocess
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
from deckink import __version__  # noqa: E402
from deckink.cli import main as deckink_main  # noqa: E402

FORBIDDEN_NETWORK_MODULES = frozenset(
    {
        "socket",
        "urllib",
        "http",
        "ftplib",
        "smtplib",
        "ssl",
        "xmlrpc",
        "requests",
        "httpx",
        "aiohttp",
        "asyncio",
        "socketserver",
        "poplib",
        "imaplib",
        "nntplib",
        "telnetlib",
        "websocket",
        "websockets",
    }
)


def _invoke(args: list[str]) -> tuple[int, str, str]:
    out = io.StringIO()
    err = io.StringIO()
    with redirect_stdout(out), redirect_stderr(err):
        rc = deckink_main(args)
    return rc, out.getvalue(), err.getvalue()


class TestCliAndConfig(unittest.TestCase):
    def setUp(self) -> None:
        td = tempfile.TemporaryDirectory(prefix="deckink_cli_")
        self.addCleanup(td.cleanup)
        self.root = Path(td.name)

        # Build a 3-slide deck:
        # Slide 1: clean
        # Slide 2: WARN only (unresolved legacy comment)
        # Slide 3: FAIL (canvas-bounds) + WARN (comment)
        builder = helpers.DeckBuilder()
        s1 = builder.add_slide()
        s1.shapes_xml.append(
            helpers.xml_shape(2, "S1 Title", bbox=(50, 40, 600, 60), paragraphs=[helpers.xml_paragraph([helpers.xml_run("Slide One", size_pt=24)])])
        )
        s2 = builder.add_slide()
        s2.shapes_xml.append(
            helpers.xml_shape(3, "S2 Body", bbox=(50, 40, 600, 60), paragraphs=[helpers.xml_paragraph([helpers.xml_run("Slide Two", size_pt=14)])])
        )
        s2.legacy_comments.append("Needs review")
        s3 = builder.add_slide()
        s3.shapes_xml.append(
            helpers.xml_shape(4, "S3 Overflow", bbox=(800, 40, 300, 60), paragraphs=[helpers.xml_paragraph([helpers.xml_run("Slide Three", size_pt=14)])])
        )
        s3.legacy_comments.append("Fix box width")
        self.deck = builder.write(self.root / "three_slides.pptx")

    def assert_error_exit2(self, args: list[str], expected_substr: str) -> None:
        rc, out, err = _invoke(args)
        self.assertEqual((rc, out), (2, ""), err)
        self.assertTrue(err.startswith("ERROR: "), err)
        self.assertIn(expected_substr, err)
        self.assertNotIn("Traceback", err)

    def test_version_and_module_entrypoint(self) -> None:
        rc, out, err = _invoke(["--version"])
        self.assertEqual((rc, out.strip(), err), (0, f"deckink {__version__}", ""))

        env = dict(os.environ)
        env["PYTHONPATH"] = str(SRC_DIR)
        env["PYTHONDONTWRITEBYTECODE"] = "1"
        proc = subprocess.run(
            [sys.executable, "-B", "-m", "deckink", "--version"],
            env=env,
            capture_output=True,
            text=True,
            timeout=15,
            check=False,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertEqual(proc.stdout.strip(), f"deckink {__version__}")

    def test_readonly_invariant_and_exit_codes_and_slide_selection(self) -> None:
        before_sha = hashlib.sha256(self.deck.read_bytes()).hexdigest()

        # Slide 1 -> exit 0
        rc1, out1, err1 = _invoke(["lint", str(self.deck), "--slides", "1"])
        self.assertEqual(rc1, 0, err1)
        self.assertIn("status=PASS", out1)

        # Slide 2 -> WARN only -> exit 0 without --fail-on-warn, exit 1 with --fail-on-warn
        rc2, out2, err2 = _invoke(["lint", str(self.deck), "--slides", "2"])
        self.assertEqual(rc2, 0, err2)
        self.assertIn("warn=1", out2)

        rc2_strict, _, _ = _invoke(["lint", str(self.deck), "--slides", "2", "--fail-on-warn"])
        self.assertEqual(rc2_strict, 1)

        # Slides 1,3 -> slide 3 has FAIL -> exit 1
        rc13, out13, _ = _invoke(["lint", str(self.deck), "--slides", "1,3", "--format", "json"])
        self.assertEqual(rc13, 1)
        payload = json.loads(out13)
        self.assertEqual(payload["command"], "lint")
        self.assertEqual(payload["version"], __version__)
        self.assertEqual(payload["mode"], "xml")
        self.assertFalse(payload["com_available"])
        self.assertEqual(payload["status"], "fail")
        self.assertEqual(payload["exit_code"], 1)
        self.assertEqual(payload["summary"]["slides_scanned"], [1, 3])
        self.assertEqual(payload["summary"]["fail_count"], 1)
        self.assertEqual(payload["summary"]["warn_count"], 1)

        # Input deck untouched
        after_sha = hashlib.sha256(self.deck.read_bytes()).hexdigest()
        self.assertEqual(before_sha, after_sha)

    def test_cli_off_slide_only_exits_zero_and_old_option_exits_one(self) -> None:
        builder = helpers.DeckBuilder()
        s = builder.add_slide()
        s.shapes_xml.append(
            helpers.xml_shape(
                2, "Off Canvas Note", bbox=(1000, 40, 120, 60),
                paragraphs=[helpers.xml_paragraph([helpers.xml_run("Note", size_pt=14)])],
            )
        )
        off_deck = builder.write(self.root / "off_slide_cli.pptx")

        rc, out, err = _invoke(["lint", str(off_deck), "--fail-on-warn"])
        self.assertEqual((rc, err), (0, ""))
        self.assertIn("fail=0 warn=0 info=1 | status=PASS", out)
        self.assertIn("completely off the slide", out)

        cfg_path = self.root / "old_canvas.json"
        cfg_path.write_text(json.dumps({"canvas": {"off_slide_as_info": False}}), encoding="utf-8")
        rc_old, out_old, err_old = _invoke(["lint", str(off_deck), "--config", str(cfg_path)])
        self.assertEqual((rc_old, err_old), (1, ""))
        self.assertIn("fail=1 warn=0 info=0 | status=FAIL", out_old)
        self.assertIn("exceeds slide canvas", out_old)

    def test_zero_slides_selected_and_empty_deck_are_exit_2(self) -> None:
        self.assert_error_exit2(["lint", str(self.deck), "--slides", "5-7"], "Zero slides")
        self.assert_error_exit2(["lint", str(self.deck), "--slides", "3-1"], "Invalid slide range")

        empty_deck = helpers.DeckBuilder().write(self.root / "empty.pptx")
        self.assert_error_exit2(["lint", str(empty_deck)], "zero slides")

    def test_markdown_format_and_out_file(self) -> None:
        out_file = self.root / "report.md"
        rc, out, err = _invoke(
            ["lint", str(self.deck), "--format", "markdown", "--out", str(out_file)]
        )
        self.assertEqual((rc, out, err), (1, "", ""))
        md = out_file.read_text(encoding="utf-8")
        self.assertIn("# deckink Lint Report", md)
        self.assertIn("### Slide 3", md)
        self.assertIn("`canvas-bounds`", md)

        self.assert_error_exit2(
            ["lint", str(self.deck), "--out", str(self.root / "no_such_dir" / "out.txt")],
            "Output directory",
        )

    def test_strict_config_validation_rejects_unknown_keys_and_bad_types(self) -> None:
        bad_configs = [
            ({"unknown_top": True}, "Unknown key"),
            ({"canvas": {"bogus": 1}}, "Unknown key"),
            ({"canvas": {"tolerance_pt": True}}, "must be a number"),
            ({"canvas": {"severity": "CRITICAL"}}, "must be one of"),
            ({"canvas": {"off_slide_as_info": "yes"}}, "must be a boolean"),
            ({"overlap": {"mode": "strict"}}, "must be 'text_partial' or 'all'"),
            ({"overlap": {"mode": True}}, "must be a string"),
            ({"mode": "libreoffice"}, "must be one of"),
            ({"only": ["nonexistent-check"]}, "Unknown check ID"),
            ({"keepout_zones": {"zones": [{"name": "z", "left": 50, "top": 10, "right": 50, "bottom": 40}]}}, "left < right"),
            ({"text_patterns": {"deny_patterns": [{"pattern": "[unclosed", "regex": True}]}}, "Invalid regex"),
            ({"tables": {"header_fill": "not-hex"}}, "6-digit hex"),
            ({"com": {"timeout_sec": 0}}, "must be > 0"),
            ({"slide_exemptions": {"bad-id": [1]}}, "Unknown check ID"),
        ]
        for idx, (cfg_obj, expected) in enumerate(bad_configs):
            with self.subTest(idx=idx, expected=expected):
                p = self.root / f"bad_{idx}.json"
                p.write_text(json.dumps(cfg_obj), encoding="utf-8")
                self.assert_error_exit2(["lint", str(self.deck), "--config", str(p)], expected)

        bad_utf8 = self.root / "bad_utf8.json"
        bad_utf8.write_bytes(b'{"mode":"\xff"}')
        self.assert_error_exit2(["lint", str(self.deck), "--config", str(bad_utf8)], "UTF-8")

    def test_cli_overrides_config_fields_precisely(self) -> None:
        cfg_path = self.root / "override.json"
        cfg_path.write_text(
            json.dumps(
                {
                    "mode": "xml",
                    "only": ["comments-notes"],
                    "skip": ["canvas-bounds"],
                    "fail_on_warn": True,
                    "com": {"timeout_sec": 15},
                }
            ),
            encoding="utf-8",
        )
        # With config alone on slide 2: comments-notes WARN + fail_on_warn=True -> exit 1
        rc1, _, err1 = _invoke(["lint", str(self.deck), "--slides", "2", "--config", str(cfg_path)])
        self.assertEqual(rc1, 1, err1)

        # CLI --no-fail-on-warn overrides config.fail_on_warn -> exit 0
        rc2, _, err2 = _invoke(
            ["lint", str(self.deck), "--slides", "2", "--config", str(cfg_path), "--no-fail-on-warn"]
        )
        self.assertEqual(rc2, 0, err2)

        # CLI --only replaces config.only, and --skip replaces config.skip:
        # On slide 3, config had only=[comments-notes], skip=[canvas-bounds].
        # Passing --only canvas-bounds --skip image-dpi runs canvas-bounds and fails (exit 1)!
        rc3, out3, err3 = _invoke(
            [
                "lint",
                str(self.deck),
                "--slides",
                "3",
                "--config",
                str(cfg_path),
                "--only",
                "canvas-bounds",
                "--skip",
                "image-dpi",
                "--format",
                "json",
            ]
        )
        self.assertEqual(rc3, 1, err3)
        payload = json.loads(out3)
        self.assertEqual([f["check_id"] for f in payload["findings"]], ["canvas-bounds"])

    def test_synthetic_demo_script_runs_cleanly(self) -> None:
        demo_path = REPO_ROOT / "examples" / "demo_synthetic.py"
        proc = subprocess.run(
            [sys.executable, "-I", "-B", str(demo_path)],
            capture_output=True,
            text=True,
            timeout=20,
            check=False,
        )
        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        self.assertIn("status=PASS", proc.stdout)
        self.assertIn("status=FAIL", proc.stdout)
        self.assertIn("canvas-bounds", proc.stdout)
        self.assertIn("unit-split", proc.stdout)
        self.assertIn("orphan-wrap", proc.stdout)

    def test_ast_stdlib_only_and_zero_network_imports(self) -> None:
        """Enforce zero runtime dependencies and zero network module imports in src/deckink/."""
        pkg_dir = SRC_DIR / "deckink"
        py_files = sorted(pkg_dir.rglob("*.py"))
        self.assertGreaterEqual(len(py_files), 12)

        stdlib_names = set(sys.stdlib_module_names)
        for py_file in py_files:
            tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
            for node in ast.walk(tree):
                if isinstance(node, ast.Import):
                    for alias in node.names:
                        top = alias.name.split(".", 1)[0]
                        self.assertNotIn(
                            top,
                            FORBIDDEN_NETWORK_MODULES,
                            f"Forbidden network import '{alias.name}' in {py_file}",
                        )
                        self.assertTrue(
                            top == "deckink" or top in stdlib_names,
                            f"Non-stdlib import '{alias.name}' in {py_file}",
                        )
                elif isinstance(node, ast.ImportFrom):
                    if node.level > 0 or node.module is None:
                        continue
                    top = node.module.split(".", 1)[0]
                    self.assertNotIn(
                        top,
                        FORBIDDEN_NETWORK_MODULES,
                        f"Forbidden network import '{node.module}' in {py_file}",
                    )
                    self.assertTrue(
                        top == "deckink" or top in stdlib_names,
                        f"Non-stdlib import '{node.module}' in {py_file}",
                    )


if __name__ == "__main__":
    unittest.main()
