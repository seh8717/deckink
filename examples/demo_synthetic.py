"""Synthetic demonstration of deckink XML linting and mocked COM rule evaluation.

Creates temporary synthetic .pptx decks in a temp directory, runs a passing
and a failing XML lint, evaluates Group B checks on a mocked COM payload,
prints concise output, and deletes all temporary files automatically.
"""

from __future__ import annotations

from pathlib import Path
import sys
import tempfile

REPO_ROOT = Path(__file__).resolve().parent.parent
SRC_DIR = REPO_ROOT / "src"
TESTS_DIR = REPO_ROOT / "tests"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))
if str(TESTS_DIR) not in sys.path:
    sys.path.insert(0, str(TESTS_DIR))

from deckink.checks_rendered import evaluate_rendered_checks  # noqa: E402
from deckink.cli import run_lint  # noqa: E402
from deckink.com_adapter import parse_com_payload  # noqa: E402
from deckink.config import LintConfig  # noqa: E402
from deckink.models import ALL_RENDERED_CHECKS  # noqa: E402
from deckink.report import format_text  # noqa: E402
import helpers  # noqa: E402


def _build_passing_deck(path: Path) -> None:
    builder = helpers.DeckBuilder(width_pt=960.0, height_pt=540.0)
    slide = builder.add_slide()
    slide.shapes_xml.append(
        helpers.xml_shape(
            2,
            "Title 1",
            bbox=(48, 28, 864, 56),
            paragraphs=[helpers.xml_paragraph([helpers.xml_run("Quarterly Architecture Review", size_pt=28, font="Calibri")])],
            ph_type="title",
            is_ph=True,
        )
    )
    slide.shapes_xml.append(
        helpers.xml_shape(
            3,
            "Body 2",
            bbox=(48, 108, 420, 260),
            paragraphs=[helpers.xml_paragraph([helpers.xml_run("All widgets fit inside bounds with readable typography.", size_pt=14, font="Calibri")])],
        )
    )
    slide.media["rIdImg1"] = ("diagram.png", helpers.make_png(600, 400))
    slide.shapes_xml.append(
        helpers.xml_picture(4, "Diagram 1", "rIdImg1", (500, 108, 300, 200))
    )
    builder.write(path)


def _build_failing_deck(path: Path) -> None:
    builder = helpers.DeckBuilder(width_pt=960.0, height_pt=540.0)
    slide = builder.add_slide()
    # Out of canvas bounds + tiny 6pt font
    slide.shapes_xml.append(
        helpers.xml_shape(
            2,
            "Overflowing Box",
            bbox=(720, 40, 300, 80),
            paragraphs=[helpers.xml_paragraph([helpers.xml_run("Tiny footnote text", size_pt=6.0, font="Arial")])],
        )
    )
    # Distorted aspect ratio + low DPI image (100x100 rendered as 300x150 pt)
    slide.media["rIdImgBad"] = ("stretched.png", helpers.make_png(100, 100))
    slide.shapes_xml.append(
        helpers.xml_picture(3, "Stretched Chart", "rIdImgBad", (60, 160, 300, 150))
    )
    slide.legacy_comments.append("Please replace placeholder graphic before review.")
    builder.write(path)


def main() -> int:
    with tempfile.TemporaryDirectory(prefix="deckink_demo_") as td:
        root = Path(td)
        pass_deck = root / "passing.pptx"
        fail_deck = root / "failing.pptx"
        _build_passing_deck(pass_deck)
        _build_failing_deck(fail_deck)

        cfg = LintConfig()
        pass_res = run_lint(pass_deck, cfg)
        fail_res = run_lint(fail_deck, cfg)

        print("=== Passing Deck (XML mode) ===")
        print(format_text(pass_res).rstrip())
        print()
        print("=== Failing Deck (XML mode) ===")
        print(format_text(fail_res).rstrip())
        print()

        # Mocked COM payload evaluation (never launches PowerPoint)
        mocked_payload = {
            "slide_width_pt": 960.0,
            "slide_height_pt": 540.0,
            "slides": [
                {
                    "slide_number": 1,
                    "shapes": [
                        {
                            "shape_id": "10",
                            "name": "Callout Box",
                            "is_table": False,
                            "shape_bbox": {"left": 60, "top": 120, "width": 260, "height": 60},
                            "text_bbox": {"left": 60, "top": 120, "width": 260, "height": 78},
                            "paragraphs": [
                                {
                                    "text": "Switching frequency reaches 50 kHz in steady state.",
                                    "lines": [
                                        {"text": "Switching frequency reaches 50 "},
                                        {"text": "kHz in steady"},
                                        {"text": "state."},
                                    ],
                                }
                            ],
                        }
                    ],
                }
            ],
        }
        rendered_deck = parse_com_payload(mocked_payload)
        com_findings = evaluate_rendered_checks(
            rendered_deck, cfg, set(ALL_RENDERED_CHECKS) - {"table-bottom-align"}
        )
        print("=== Mocked COM Evaluation (Group B) ===")
        for f in sorted(com_findings, key=lambda x: x.sort_key()):
            print(f"{f.slide}:{f.shape}: [{f.severity}] ({f.check_id}) {f.message}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
