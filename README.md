# deckink

Check PowerPoint layout, images, and typography before sharing a deck. The default `--mode xml` checks static XML only. Rendered text checks require Windows desktop PowerPoint and `--mode com` or `--mode auto`.

[![CI](https://github.com/seh8717/deckink/actions/workflows/ci.yml/badge.svg)](https://github.com/seh8717/deckink/actions/workflows/ci.yml)
[![License: Apache-2.0](https://img.shields.io/badge/license-Apache--2.0-blue)](LICENSE)
![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue)
![Zero runtime dependencies](https://img.shields.io/badge/runtime_dependencies-0-green)

![deckink demo](docs/demo.svg)

## Why

- Catch off-slide shapes, stretched pictures, and small inherited fonts in CI.
- Apply your own margins, allowed fonts, and text policies without editing the deck.
- Use PowerPoint measurements to find text overflow, short wrapped lines, and values separated from units.

## 30-second quickstart

Install the release from GitHub with Python 3.10+ and Git, then lint your own `.pptx`. No checkout is needed.

```sh
python -m pip install "git+https://github.com/seh8717/deckink.git@v0.2.0"
python -m deckink lint path/to/deck.pptx
```

With [uv](https://docs.astral.sh/uv/), install the `deckink` command in its own environment instead:

```sh
uv tool install "git+https://github.com/seh8717/deckink.git@v0.2.0"
deckink lint path/to/deck.pptx
```

The default command runs static XML checks only. On Windows with desktop PowerPoint, append `--mode com` for required rendering or `--mode auto` to allow static checks when PowerPoint is unavailable. Use COM only with trusted files.

The synthetic demo prints this excerpt for a deck with three failures. The second line lists checks skipped in XML mode.

```text
deckink 0.2.0 | mode=xml | slides=1/1 | fail=3 warn=2 info=0 | status=FAIL
skipped_com_checks: rendered-bounds, rendered-overflow, rendered-text-overlap, orphan-wrap, unit-split
1:Overflowing Box: [FAIL] (canvas-bounds) Shape exceeds slide canvas (right by 60.0 pt)
```

## Real deck example

Running XML mode on a public 2011 research talk from [VisIt](https://github.com/visit-dav/visit) (BSD-3-Clause), [`ParallelJacobiInsituExample.pptx`](https://github.com/visit-dav/visit/blob/b10ab67dfaa856bdd1f53bd22dedcff9d9ed8854/docs/Presentations/ParallelJacobiInsituExample.pptx) (this project is not affiliated with VisIt):

```sh
curl -fsSL -o ParallelJacobiInsituExample.pptx \
  "https://github.com/visit-dav/visit/raw/b10ab67dfaa856bdd1f53bd22dedcff9d9ed8854/docs/Presentations/ParallelJacobiInsituExample.pptx"
python -m deckink lint ParallelJacobiInsituExample.pptx
```

Trimmed output using the default settings (`...` marks omitted warning lines):

```text
deckink 0.2.0 | mode=xml | slides=20/20 | fail=6 warn=7 info=0 | status=FAIL
skipped_com_checks: rendered-bounds, rendered-overflow, rendered-text-overlap, orphan-wrap, unit-split
4:TextBox 54: [FAIL] (canvas-bounds) Shape exceeds slide canvas (right by 3.8 pt)
...
5:TextBox 37: [FAIL] (canvas-bounds) Shape exceeds slide canvas (right by 8.4 pt)
7:TextBox 41: [FAIL] (canvas-bounds) Shape exceeds slide canvas (right by 3.4 pt)
8:Picture 3: [FAIL] (image-aspect) Image aspect ratio distorted by 11.7% (natural 0.885 vs rendered 0.781, max 2.0%)
8:Picture 4: [FAIL] (image-aspect) Image aspect ratio distorted by 10.2% (natural 1.267 vs rendered 1.138, max 2.0%)
8:Picture 3: [WARN] (image-dpi) Image effective DPI 68.0 is below minimum 110.0 (x=77.0, y=68.0)
...
14:TextBox 43: [FAIL] (canvas-bounds) Shape exceeds slide canvas (right by 14.3 pt)
...
```

In this deck, two photos on slide 8 are drawn 11.7% and 10.2% off their original proportions, and four text boxes extend past the right edge. Because `canvas-bounds` checks the shape bounding box rather than rendered glyphs, the text inside those boxes may still be visible on the slide.

## Features

All checks use stable check IDs and configurable severities (`FAIL`, `WARN`, `INFO`). Policy rules default to empty/disabled unless configured.

### Group A: Static OpenXML Checks (`--mode xml`, all OSes, no PowerPoint)

Computes absolute transformed bounding boxes including nested group transforms (`a:chOff`/`a:chExt`), rotation AABBs, and layout/master placeholder geometry inheritance. Defends against zip bombs, oversized parts, path traversal, and XML DTD/entity declarations.

| Check ID | Default | Default Severity | Description |
| --- | --- | --- | --- |
| `canvas-bounds` | On | `FAIL` (`INFO` if off-slide) | Flags shapes whose transformed bounding box extends past slide edges beyond `tolerance_pt` (default `1.0` pt). Shapes completely off the slide (no interior inside the slide canvas, including shapes touching only an edge) are reported as `INFO` by default (`off_slide_as_info: true`); partly outside shapes keep `canvas.severity`. |
| `safe-margins` | Off | `FAIL` | Enabled when `margins` (`left`/`top`/`right`/`bottom`) are configured; enforces inner margin bounds. |
| `keepout-zones` | Off | `FAIL` | Enabled when `keepout_zones.zones` are configured; flags shapes intruding into named `{left, top, right, bottom}` pt boxes, with shape-name and role ignore globs. |
| `shape-overlap` | On | `WARN` | Default `mode: "text_partial"` flags sibling pairs where both shapes have stored non-whitespace text (including table cells), neither box strictly encloses the other (mutually containing boxes within `0.5` pt are still reported), and the overlap exceeds `min_overlap_pt` (default `2.0` pt) on both axes. Set `mode: "all"` to check all sibling overlaps. Connectors, boxes with width or height at or below `min_overlap_pt`, boxes covering at least 0.70 of the slide area (default), decorative frames behind shapes they enclose, and image overlays (in `"all"` mode) are excluded. |
| `image-aspect` | On | `FAIL` | Compares natural pixel aspect ratio (PNG, JPEG incl. EXIF orientation, GIF, BMP, TIFF) against rendered aspect ratio including `a:srcRect` crop, stretch `a:fillRect` and group scaling; fails above `2%` relative distortion. Unknown formats report `INFO` skipped. |
| `image-dpi` | On | `WARN` | Flags raster images whose effective DPI (`min(dpi_x, dpi_y)`) is below `min_dpi` (default `110`). Unknown formats report `INFO` skipped. |
| `image-border` | Off | `WARN` | Enabled when configured; requires or forbids image border lines and optional width bounds (`min_border_pt`, `max_border_pt`). |
| `font-size` | On | `FAIL` | Flags text runs below `min_font_pt` (default `8.0` pt), resolving run -> paragraph -> shape `lstStyle` -> layout placeholder -> master placeholder -> master `txStyles` -> presentation `defaultTextStyle` -> fallback and `a:normAutofit/@fontScale`. |
| `font-family` | Off | `FAIL` | Enabled when `typography.allowed_fonts` is configured; supports optional `monospace_fonts` and `math_fonts` allowlists and resolves theme fonts (`+mj-lt`, `+mn-lt`, etc.). |
| `text-patterns` | Off | `FAIL` | Enabled when `text_patterns.deny_patterns` or `deny_patterns_file` is configured; literal/regex scanning over body text, tables, and groups with title and slide exemptions. |
| `comments-notes` | Comments On / Notes Off | `WARN` | Flags unresolved legacy (`p:cm`) and modern (`p188:cm`, skipping `resolved`/`closed`) comments, plus optional non-empty speaker notes. |
| `table-style` | Off | `WARN` | Enabled when configured; checks table header row fill consistency and optional expected RGB hex `header_fill`. |

### Group B: PowerPoint COM Measurement Checks (`--mode com`, or `--mode auto` on Windows)

Uses Windows PowerPoint COM automation via an isolated `powershell.exe` subprocess (no `pywin32` or `comtypes`) to read `TextRange` `BoundLeft`/`BoundTop`/`BoundWidth`/`BoundHeight` and `Lines()`. Rule evaluation is decoupled from COM measurement so all Group B rules are unit-tested with mocked JSON on every OS.

| Check ID | Default | Default Severity | Description |
| --- | --- | --- | --- |
| `rendered-bounds` | On | `FAIL` | Flags rendered text bounding boxes extending outside slide canvas beyond `1.0` pt. |
| `rendered-overflow` | On | `FAIL` | Flags rendered text overflowing its containing shape bounds beyond `1.0` pt. |
| `rendered-text-overlap` | On | `FAIL` | Flags pairs of shapes whose rendered text boxes overlap by more than `2.0` pt on both axes. |
| `orphan-wrap` | On | `WARN` | Flags multi-line paragraphs (2+ lines) whose final wrapped line is `<= 12` characters (with configurable `orphan_ignore_phrases`). |
| `unit-split` | On | `WARN` | Flags a numeric token (including scientific notation and Unicode minus) at the end of line `N` split from a unit at the start of line `N+1` (default units: `s`, `ms`, `us`, `ns`, `V`, `A`, `W`, `Hz`, `kHz`, `MHz`, `%`, `deg`, `pt`, `B`, `KB`, `MB`, `GB`, `rpm`, `rad`; configurable). |
| `table-bottom-align` | Off | `WARN` | Checks tables with overlapping vertical spans and separate horizontal spans within `3.0` pt. Setting `tables.bottom_align_target_pt` enables the check against a fixed target unless `bottom_align_enabled` is explicitly false. |

## Test dependencies

The CLI and synthetic demo use only the standard library. Clone the repository and install the test-only extra for the python-pptx and Pillow interoperability test.

```sh
git clone https://github.com/seh8717/deckink.git
cd deckink
python -m pip install ".[test]"
python -B -m unittest discover -s tests -v
```

## CLI Usage

```sh
deckink lint <deck.pptx> \
  [--config deckink.json] \
  [--mode xml|com|auto] \
  [--only id1,id2] \
  [--skip id1,id2] \
  [--slides 1,3-5] \
  [--fail-on-warn | --no-fail-on-warn] \
  [--com-timeout 60] \
  [--format text|json|markdown] \
  [--out report.json]
```

### Exact CLI vs. Config Precedence

When `--config` is provided, CLI flags override configuration fields as follows:

- `--mode`: replaces `config.mode` only when explicitly passed (default when omitted in both is `xml`).
- `--only`: replaces `config.only` completely when explicitly passed (comma-separated or repeated flags accumulate into the replacement list).
- `--skip`: replaces `config.skip` completely when explicitly passed (comma-separated or repeated flags accumulate into the replacement list).
- `--fail-on-warn` / `--no-fail-on-warn`: explicitly sets `fail_on_warn` to `true` or `false`, overriding `config.fail_on_warn`.
- `--com-timeout`: replaces `config.com.timeout_sec` only when explicitly passed (default `60`).
- `--slides`, `--format`, and `--out` are CLI-only options.

Reversed ranges are rejected before clipping. Valid ranges stop at the last slide. Duplicate selections run once. `--skip` takes precedence over `--only`, which filters enabled checks. If no selected slide has an applicable check after exemptions, the CLI exits with code 2. Enabling safe margins, zones, font families or deny patterns requires a corresponding policy.

`--out` cannot name the input deck, configuration or pattern file, including through symbolic links or hard links. Alternate data streams are refused. A completed report replaces the output path atomically using a temporary file in the same directory.

## Strict JSON Configuration Schema

Configuration files must be valid UTF-8 JSON. Duplicate keys, unknown keys or wrong value types exit with code `2`. Relative file paths inside the config (such as `text_patterns.deny_patterns_file`) resolve relative to the config file's directory.

Allowed top-level keys:

- `mode`: `"xml" | "com" | "auto"`
- `only`: list of valid check IDs
- `skip`: list of valid check IDs
- `fail_on_warn`: boolean
- `slide_exemptions`: list of 1-based slide numbers (exempt from all checks), or object mapping `"*"` / check IDs to lists of 1-based slide numbers
- `canvas`: `{enabled, severity, tolerance_pt, ignore_shapes, off_slide_as_info}`
- `margins`: `{enabled, severity, left, top, right, bottom, tolerance_pt, ignore_shapes, ignore_placeholders}`
- `keepout_zones`: `{enabled, severity, tolerance_pt, ignore_shapes, ignore_roles, zones: [{name, left, top, right, bottom, ignore_shapes, ignore_roles}]}`
- `overlap`: `{enabled, severity, mode, min_overlap_pt, ignore_shapes, exclude_background_frames, background_area_ratio, exclude_image_overlays}`
- `images`: `{aspect_enabled, aspect_severity, max_distortion, dpi_enabled, dpi_severity, min_dpi, border_enabled, border_severity, border_mode, min_border_pt, max_border_pt, ignore_shapes}`
- `typography`: `{size_enabled, size_severity, min_font_pt, family_enabled, family_severity, allowed_fonts, monospace_fonts, math_fonts, ignore_shapes, ignore_placeholders}`
- `text_patterns`: `{enabled, severity, deny_patterns, deny_patterns_file, regex, case_sensitive, exempt_titles, exempt_slides, ignore_shapes}`
- `comments_notes`: `{comments_enabled, comments_severity, notes_enabled, notes_severity}`
- `tables`: `{style_enabled, style_severity, header_fill, require_consistent_header_fill, bottom_align_enabled, bottom_align_severity, bottom_align_tolerance_pt, bottom_align_target_pt}`
- `com`: `{timeout_sec, rendered_bounds_enabled, rendered_bounds_severity, rendered_bounds_tolerance_pt, rendered_overflow_enabled, rendered_overflow_severity, rendered_overflow_tolerance_pt, rendered_text_overlap_enabled, rendered_text_overlap_severity, rendered_text_overlap_min_pt, orphan_wrap_enabled, orphan_wrap_severity, orphan_max_tail_chars, orphan_ignore_phrases, unit_split_enabled, unit_split_severity, units}`

A deny pattern can be a literal string or an object with required `pattern` and optional `regex`, `case_sensitive` and `message`. A supplied message must be nonempty and replaces the default finding text.

`canvas.off_slide_as_info` (boolean, default `true`) reports shapes completely off the slide as `INFO` even when `canvas.severity` is set to `FAIL` or `WARN` (if `canvas.severity` is `INFO`, both partly and completely off-slide shapes are `INFO` with separate messages); set `false` to apply `canvas.severity` and the standard `"exceeds slide canvas"` message to all out-of-bounds shapes.

`overlap.mode` (`"text_partial"` or `"all"`, default `"text_partial"`) selects whether `shape-overlap` reports sibling pairs where both shapes have stored non-whitespace text (including table cell text) and neither box strictly contains the other, or all sibling overlaps subject to `ignore_shapes`, `min_overlap_pt`, `exclude_background_frames`, and `exclude_image_overlays`.

Example configuration

```json
{
  "mode": "xml",
  "fail_on_warn": false,
  "margins": {
    "left": 36,
    "top": 36,
    "right": 36,
    "bottom": 36,
    "ignore_placeholders": ["sldNum", "ftr"]
  },
  "typography": {
    "min_font_pt": 9.0,
    "allowed_fonts": ["Calibri", "Segoe UI"],
    "monospace_fonts": ["Consolas"]
  },
  "text_patterns": {
    "deny_patterns": ["TBD", {"pattern": "TODO:\\s*\\w+", "regex": true}],
    "exempt_titles": false
  },
  "tables": {
    "header_fill": "#1F4E79"
  }
}
```

## Exit Codes and Severities

- `0`: Pass — zero `FAIL` findings (and zero `WARN` findings if `--fail-on-warn` is enabled).
- `1`: Lint failure — one or more `FAIL` findings, or one or more `WARN` findings when `--fail-on-warn` is set.
- `2`: Operational or input error — invalid CLI arguments, invalid/unknown config keys or types, missing/corrupt/unsafe `.pptx`, zero slides selected, COM unavailable for `--mode com`, or COM timeout/failure. Prints `ERROR: ...` on `stderr` without a Python traceback.

Output formats:

- `text`: summary header (`mode`, `slides`, counts, `status`, `skipped_com_checks`) followed by deterministically sorted `slide:shape: [SEVERITY] (check-id) message` lines.
- `json`: deterministic JSON object with keys `command`, `version`, `mode`, `com_available`, `status`, `exit_code`, `summary`, and `findings`. JSON status is lowercase (`pass` or `fail`). Text and Markdown use `PASS` or `FAIL`.
- `markdown`: summary table and per-slide grouped findings tables.

## XML vs. COM Modes and Approximations

- `xml` (default): Cross-platform static OpenXML inspection. Group B checks are reported under `skipped_com_checks`.
- `com` requires Windows desktop PowerPoint. Unavailability, failed or incomplete measurements, or timeout give exit 2.
- `auto` uses the same COM path when available. If the platform, PowerShell or PowerPoint registration is unavailable, it lists skipped rendered checks and runs the selected static checks. A failed measurement is an error in both modes.

### COM safety and timeouts

Both COM modes require a standard non-macro `.pptx` content type. Macro-enabled content and VBA project parts or relationships are rejected before automation. Package metadata must use standard OPC elements without alternate branches. The helper verifies the SHA-256 of a private snapshot under a read lock before opening it. It compares returned IDs and measured text to nonempty XML text shapes, allowing whitespace differences. Missing measurements, duplicate IDs and inconsistent text return exit 2. Dynamic fields that differ from stored text can also cause this error.

PowerPoint can process external content. Only open trusted decks in these modes.

When PowerPoint is running, the helper tries to attach. Otherwise it requests a COM application, which may reuse an existing instance. It leaves display alerts unchanged and temporarily sets `AutomationSecurity` to force-disable macros while opening a read-only, untitled copy without a window. A per-user Windows session mutex serializes changes by deckink helpers. Each helper restores and verifies the previous setting in a `finally` block. It closes only that copy and releases its COM references. It never calls `Quit` or kills PowerPoint, so a newly started application may stay running.

The helper checks `--com-timeout` between operations and attempts to close its copy on timeout. Python allows five extra seconds before terminating the helper. A blocked Office call or forced stop can prevent cleanup, leaving the copy open or the security setting changed. Check PowerPoint before continuing after a timeout.

### Input and work limits

- Up to 10,000 ZIP entries, 50 MiB per part, 10 MiB per parsed XML part and 256 MiB total uncompressed. Parts larger than 1 MiB with a compression ratio over 200 are rejected.
- Duplicate normalized members, duplicate relationship IDs, paths escaping the package, missing required parts, invalid transforms and XML DTDs are errors. For alternate markup, the reader selects the first supported choice or its fallback.
- Up to 50,000 selected shapes including groups, 50,000 rendered shapes, 64 nested group levels and 10,000 findings per run. Spatial filtering limits comparisons to candidate intervals. The 2,000,000 comparison budget applies per slide across static and rendered checks. Overlap thresholds allow 0.000001 pt of numerical rounding. Exceeding a limit returns exit 2 without a partial report.

- Reports are limited to 4 MiB of UTF-8. Long labels and samples are shortened for display, with up to 96 characters per detail string, 32 entries per detail collection, 200 characters per shape label and 384 per message. Matching uses original values.

### Static OpenXML approximations

- Geometry uses transformed axis-aligned bounds. Straight connector and line shape keepout checks use the centerline. Non-positive image fill sizes produce informational diagnostics. Curved and elbow connectors are approximated by their endpoints. Group flips, rotation, and nested child coordinate systems are applied before measuring.
- For `canvas-bounds`, `tolerance_pt` ignores small overshoots past the slide edges; once a shape exceeds the slide beyond `tolerance_pt`, it is treated as completely off the slide when its transformed AABB has no interior inside `(0, width) x (0, height)` (within `0.000001` pt rounding), including shapes and connectors that only touch an edge.
- For `shape-overlap`, the default `"text_partial"` mode judges text from stored non-whitespace text in the file (so hidden shapes and unfilled text boxes count too) and skips a pair only when one box contains the other within `0.5` pt (mutually containing boxes are still reported). This is a deliberate trade-off: a picture, or a shape without text, covering text is not reported by default; a filled shape that has its own text can be. Set `overlap.mode` to `"all"` to check all sibling overlaps.
- Font allowlists check the Latin, East Asian and complex-script slots used by a run using Unicode ranges. Language tags can select supplemental theme fonts, including Hangul for `ko-KR`. Unresolved families are flagged. Font substitution by the operating system is outside the static check. Crop, fill and autofit percentages accept both integer thousandths of a percent and strings such as `50%`.

- **Font inheritance**: When a run omits explicit `sz` and no ancestor (`pPr/defRPr`, `lstStyle`, layout/master placeholder, `txStyles`, `defaultTextStyle`) defines a size, `deckink` falls back to `18.0` pt (PowerPoint's default body size) and records `source=ooxml_fallback`.
- **Autofit scaling**: Explicit `a:normAutofit/@fontScale` percentages saved in the XML are applied statically to resolved font sizes. Dynamic shrink-to-fit computed at render time without a stored `fontScale` attribute requires `--mode com` to detect rendered overflow.

## Synthetic Demo

From the root of a checkout, run the self-contained synthetic demo (creates temporary decks in a temp directory, runs passing/failing XML lints and a mocked Group B evaluation, and cleans up):

```sh
python -I -B examples/demo_synthetic.py
```

The demo exits with code 0 after showing both expected passing and failing examples. The mocked section omits the optional `table-bottom-align` check and never starts PowerPoint.

### Regenerating the demo image

After updating `docs/demo.txt` from real demo output, re-render `docs/demo.svg` with:

```sh
python -I -B tools/render_terminal_svg.py docs/demo.txt docs/demo.svg --title "deckink - synthetic demo" --max-cols 112
```

## Non-Goals

- No auto-fixing or modifying input `.pptx` files
- No OCR, vision-language models, or subjective aesthetic scoring
- No LibreOffice conversion or PDF/PNG rendering
- No built-in organization templates or brand palettes

## License

Apache License, Version 2.0. See [LICENSE](LICENSE) and [NOTICE](NOTICE).
