"""Windows PowerPoint COM measurement adapter via isolated PowerShell subprocess.

This module is imported lazily only when ``--mode com`` or ``--mode auto`` runs.
It has zero third-party dependencies (no pywin32/comtypes).
"""

from __future__ import annotations

from dataclasses import dataclass, field
import json
import math
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
from typing import Any

from deckink.config import unique_keys
from deckink.errors import ComError
from deckink.limits import Budget
from deckink.opc import PptxPackage, file_digest
from deckink.geometry import Rect, _extract_plain_text, load_slide_data

_POWERSHELL_SCRIPT = r"""param(
    [Parameter(Mandatory=$true)][string]$DeckPath,
    [Parameter(Mandatory=$true)][string]$SlidesCsv,
    [Parameter(Mandatory=$true)][string]$ExpectedHash,
    [Parameter(Mandatory=$true)][double]$TimeoutSeconds
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$wanted = @{}
foreach ($tok in ($SlidesCsv -split ',')) {
    $t = $tok.Trim()
    if ($t -ne '') {
        $wanted[[int]$t] = $true
    }
}

$app = $null
$pres = $null
$timer = [Diagnostics.Stopwatch]::StartNew()

function Check-Deadline {
    if ($timer.Elapsed.TotalSeconds -ge $TimeoutSeconds) {
        throw 'PowerPoint measurement timed out'
    }
}

function Extract-ShapeData {
    param($shp, [System.Collections.ArrayList]$OutList)
    Check-Deadline
    # msoGroup == 6
    if ($shp.Type -eq 6) {
        $items = $shp.GroupItems
        for ($g = 1; $g -le $items.Count; $g++) {
            Extract-ShapeData -shp $items.Item($g) -OutList $OutList
        }
        return
    }

    $isTable = ($shp.HasTable -eq -1)
    $hasText = ($shp.HasTextFrame -eq -1)
    $textBbox = $null
    $paragraphs = @()

    if ($hasText) {
        try {
            if ($shp.TextFrame.HasText -eq -1) {
                $tr = $shp.TextFrame.TextRange
                $textBbox = @{
                    left   = [double]$tr.BoundLeft
                    top    = [double]$tr.BoundTop
                    width  = [double]$tr.BoundWidth
                    height = [double]$tr.BoundHeight
                }
                $paras = $tr.Paragraphs()
                for ($p = 1; $p -le $paras.Count; $p++) {
                    Check-Deadline
                    $para = $tr.Paragraphs($p, 1)
                    $pLines = @()
                    $lines = $para.Lines()
                    for ($l = 1; $l -le $lines.Count; $l++) {
                        Check-Deadline
                        $ln = $para.Lines($l, 1)
                        $pLines += @{
                            text   = [string]$ln.Text
                            left   = [double]$ln.BoundLeft
                            top    = [double]$ln.BoundTop
                            width  = [double]$ln.BoundWidth
                            height = [double]$ln.BoundHeight
                        }
                    }
                    $paragraphs += @{
                        text  = [string]$para.Text
                        lines = $pLines
                    }
                }
            }
        } catch {
            throw "Text measurement failed for shape $($shp.Id): $($_.Exception.Message)"
        }
    }

    [void]$OutList.Add(@{
        shape_id   = [string]$shp.Id
        name       = [string]$shp.Name
        is_table   = [bool]$isTable
        shape_bbox = @{
            left   = [double]$shp.Left
            top    = [double]$shp.Top
            width  = [double]$shp.Width
            height = [double]$shp.Height
        }
        text_bbox  = $textBbox
        paragraphs = $paragraphs
    })
}

$lockedFile = [IO.File]::Open($DeckPath, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
try {
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        $actual = [BitConverter]::ToString($sha.ComputeHash($lockedFile)).Replace('-', '')
        if ($actual -ne $ExpectedHash) { throw 'Verified presentation changed' }
    } finally {
        $sha.Dispose()
    }
    try {
        $app = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
    } catch {
        $app = New-Object -ComObject PowerPoint.Application
    }

    Check-Deadline
    $sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    $mutex = [Threading.Mutex]::new($false, "Local\deckink-office-$sid")
    $held = $false
    try {
        $remaining = [Math]::Min(2147483646, [Math]::Max(0, ($TimeoutSeconds - $timer.Elapsed.TotalSeconds) * 1000))
        try {
            $held = $mutex.WaitOne([int]$remaining)
        } catch [Threading.AbandonedMutexException] {
            $held = $true
            throw 'Previous Office operation aborted. Check PowerPoint security settings.'
        }
        if (-not $held) { throw 'Timed out waiting for PowerPoint security lock' }
        Check-Deadline
        $previousSecurity = $app.AutomationSecurity
        try {
            $app.AutomationSecurity = 3
            if ($app.AutomationSecurity -ne 3) { throw 'Cannot disable Office macros' }
            $pres = $app.Presentations.Open($DeckPath, -1, -1, 0)
        } finally {
            $app.AutomationSecurity = $previousSecurity
            if ($app.AutomationSecurity -ne $previousSecurity) { throw 'Cannot restore Office security' }
        }
    } finally {
        if ($held) { $mutex.ReleaseMutex() }
        $mutex.Dispose()
    }
    Check-Deadline
    $slideW = [double]$pres.PageSetup.SlideWidth
    $slideH = [double]$pres.PageSetup.SlideHeight

    $slidesOut = @()
    $count = $pres.Slides.Count
    for ($i = 1; $i -le $count; $i++) {
        if ($wanted.Count -gt 0 -and -not $wanted.ContainsKey($i)) {
            continue
        }
        Check-Deadline
        $sld = $pres.Slides.Item($i)
        $shapeList = New-Object System.Collections.ArrayList
        $sCount = $sld.Shapes.Count
        for ($s = 1; $s -le $sCount; $s++) {
            Extract-ShapeData -shp $sld.Shapes.Item($s) -OutList $shapeList
        }
        $slidesOut += @{
            slide_number = $i
            shapes       = @($shapeList)
        }
    }

    $result = @{
        slide_width_pt  = $slideW
        slide_height_pt = $slideH
        slides          = $slidesOut
    }
    $json = $result | ConvertTo-Json -Depth 10 -Compress
    Check-Deadline
    [Console]::Out.WriteLine($json)
} catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 1
} finally {
    $lockedFile.Dispose()
    try {
        if ($null -ne $pres) {
            try { $pres.Close() }
            finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($pres) }
        }
    } finally {
        # PowerPoint is a multi-use server. Activation does not establish ownership.
        if ($null -ne $app) {
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
        }
    }
}
"""


@dataclass(frozen=True)
class RenderedLine:
    """Single wrapped line reported by PowerPoint TextRange.Lines()."""

    text: str
    bbox: Rect | None = None


@dataclass(frozen=True)
class RenderedParagraph:
    """Paragraph with wrapped lines from PowerPoint COM."""

    text: str
    lines: list[RenderedLine] = field(default_factory=list)


@dataclass(frozen=True)
class RenderedShape:
    """Rendered shape and text geometry from PowerPoint COM."""

    shape_id: str | None
    name: str
    is_table: bool
    shape_bbox: Rect | None
    text_bbox: Rect | None
    paragraphs: list[RenderedParagraph] = field(default_factory=list)


@dataclass(frozen=True)
class RenderedSlide:
    """Rendered geometry for one slide."""

    slide_number: int
    shapes: list[RenderedShape] = field(default_factory=list)


@dataclass(frozen=True)
class RenderedDeck:
    """Complete rendered measurement payload for selected slides."""

    slide_width_pt: float
    slide_height_pt: float
    slides: list[RenderedSlide] = field(default_factory=list)


def _req_float(obj: dict[str, Any], key: str, ctx: str) -> float:
    if key not in obj:
        raise ComError(f"COM payload missing '{key}' in {ctx}")
    val = obj[key]
    if isinstance(val, bool) or not isinstance(val, (int, float)):
        raise ComError(f"COM payload field '{ctx}.{key}' must be numeric")
    try:
        number = float(val)
    except OverflowError as exc:
        raise ComError(f"COM numeric overflow in {ctx}.{key}") from exc
    if not math.isfinite(number) or (key in ("width", "height") and number < 0):
        raise ComError(f"Invalid COM value in {ctx}.{key}")
    return number


def _parse_rect(raw: Any, ctx: str) -> Rect | None:
    if raw is None:
        return None
    if not isinstance(raw, dict):
        raise ComError(f"COM payload '{ctx}' must be an object or null")
    return Rect(
        left=_req_float(raw, "left", ctx),
        top=_req_float(raw, "top", ctx),
        width=_req_float(raw, "width", ctx),
        height=_req_float(raw, "height", ctx),
    )


def parse_com_payload(payload: Any, expected_slides: list[int] | None = None) -> RenderedDeck:
    """Validate and convert decoded JSON COM measurement payload into RenderedDeck."""
    if not isinstance(payload, dict):
        raise ComError("COM payload root must be a JSON object")
    sw = _req_float(payload, "slide_width_pt", "root")
    sh = _req_float(payload, "slide_height_pt", "root")
    if sw <= 0 or sh <= 0 or "measurement_error" in payload:
        raise ComError("Invalid COM dimensions or measurement failure")
    raw_slides = payload.get("slides")
    if not isinstance(raw_slides, list):
        raise ComError("COM payload 'slides' must be a list")

    budget = Budget()
    seen: set[int] = set()
    slides: list[RenderedSlide] = []
    for s_idx, rs in enumerate(raw_slides):
        sctx = f"slides[{s_idx}]"
        if not isinstance(rs, dict):
            raise ComError(f"COM payload '{sctx}' must be an object")
        snum = rs.get("slide_number")
        if isinstance(snum, bool) or not isinstance(snum, int) or snum < 1:
            raise ComError(f"COM payload '{sctx}.slide_number' must be a positive integer")
        if snum in seen or "measurement_error" in rs:
            raise ComError(f"Duplicate slide or measurement failure in {sctx}")
        seen.add(snum)
        raw_shapes = rs.get("shapes")
        if not isinstance(raw_shapes, list):
            raise ComError(f"COM payload '{sctx}.shapes' must be a list")

        budget.count_shapes(len(raw_shapes))
        shape_ids: set[str] = set()
        shapes: list[RenderedShape] = []
        for sh_idx, rsh in enumerate(raw_shapes):
            shctx = f"{sctx}.shapes[{sh_idx}]"
            if not isinstance(rsh, dict):
                raise ComError(f"COM payload '{shctx}' must be an object")
            if "measurement_error" in rsh:
                raise ComError(f"Shape measurement failed in {shctx}")
            if expected_slides is not None and not {"is_table", "shape_id", "text_bbox", "paragraphs"} <= rsh.keys():
                raise ComError(f"Incomplete measurement in {shctx}")
            name = rsh.get("name")
            if not isinstance(name, str) or not name:
                raise ComError(f"COM payload '{shctx}.name' must be a non-empty string")
            shape_id = rsh.get("shape_id")
            if expected_slides is not None and not shape_id:
                raise ComError(f"Missing shape ID in {shctx}")
            if shape_id is not None and not isinstance(shape_id, str):
                raise ComError(f"Invalid shape ID in {shctx}")
            if shape_id is not None:
                shape_id = shape_id.strip()
                if not shape_id or shape_id in shape_ids:
                    raise ComError(f"Blank or duplicate shape ID in {shctx}")
                shape_ids.add(shape_id)
            is_table = rsh.get("is_table", False)
            if not isinstance(is_table, bool):
                raise ComError(f"Invalid table flag in {shctx}")
            shape_bbox = _parse_rect(rsh.get("shape_bbox"), f"{shctx}.shape_bbox")
            if shape_bbox is None:
                raise ComError(f"Missing shape bounds in {shctx}")
            text_bbox = _parse_rect(rsh.get("text_bbox"), f"{shctx}.text_bbox")

            raw_paras = rsh.get("paragraphs", [])
            if not isinstance(raw_paras, list):
                raise ComError(f"COM payload '{shctx}.paragraphs' must be a list")
            if expected_slides is not None and (text_bbox is not None) != bool(raw_paras):
                raise ComError(f"Inconsistent text measurement in {shctx}")
            paragraphs: list[RenderedParagraph] = []
            for p_idx, rp in enumerate(raw_paras):
                pctx = f"{shctx}.paragraphs[{p_idx}]"
                if not isinstance(rp, dict):
                    raise ComError(f"COM payload '{pctx}' must be an object")
                if "measurement_error" in rp:
                    raise ComError(f"Paragraph measurement failed in {pctx}")
                ptxt = rp.get("text", "")
                if not isinstance(ptxt, str):
                    raise ComError(f"COM payload '{pctx}.text' must be a string")
                raw_lines = rp.get("lines", [])
                if not isinstance(raw_lines, list):
                    raise ComError(f"COM payload '{pctx}.lines' must be a list")
                if expected_slides is not None and ("text" not in rp or not raw_lines):
                    raise ComError(f"Incomplete paragraph measurement in {pctx}")
                lines: list[RenderedLine] = []
                for l_idx, rl in enumerate(raw_lines):
                    lctx = f"{pctx}.lines[{l_idx}]"
                    if not isinstance(rl, dict):
                        raise ComError(f"COM payload '{lctx}' must be an object")
                    if "measurement_error" in rl:
                        raise ComError(f"Line measurement failed in {lctx}")
                    ltxt = rl.get("text", "")
                    if not isinstance(ltxt, str):
                        raise ComError(f"COM payload '{lctx}.text' must be a string")
                    keys = {"left", "top", "width", "height"}
                    lbbox = _parse_rect(rl, lctx) if keys.intersection(rl) else None
                    if expected_slides is not None and (lbbox is None or "text" not in rl):
                        raise ComError(f"Incomplete line measurement in {lctx}")
                    lines.append(RenderedLine(text=ltxt, bbox=lbbox))
                if expected_slides is not None and _compact(ptxt) != _compact("".join(line.text for line in lines)):
                    raise ComError(f"Line text mismatch in {pctx}")
                paragraphs.append(RenderedParagraph(text=ptxt, lines=lines))

            shapes.append(
                RenderedShape(
                    shape_id=shape_id,
                    name=name,
                    is_table=is_table,
                    shape_bbox=shape_bbox,
                    text_bbox=text_bbox,
                    paragraphs=paragraphs,
                )
            )
        slides.append(RenderedSlide(slide_number=snum, shapes=shapes))

    if not slides or (expected_slides is not None and seen != set(expected_slides)):
        raise ComError("Measured slides do not match the selection")
    return RenderedDeck(slide_width_pt=sw, slide_height_pt=sh, slides=slides)


def is_com_available() -> bool:
    """Return True if Windows PowerShell and PowerPoint COM ProgID are available."""
    if sys.platform != "win32":
        return False
    if shutil.which("powershell.exe") is None:
        return False
    try:
        import winreg  # noqa: PLC0415

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "PowerPoint.Application"):
            return True
    except OSError:
        return False


def _compact(text: str) -> str:
    # Wrapped ranges can drop boundary spaces and normalize manual line breaks.
    return "".join(text.split())


def _expected_text(pkg: PptxPackage, numbers: list[int]) -> dict[tuple[int, str], str]:
    width, height, parts, pres = pkg.get_presentation_info()
    layouts, masters, expected = {}, {}, {}
    budget = Budget()
    for n in numbers:
        if not 1 <= n <= len(parts):
            raise ComError("Slide outside presentation")
        slide = load_slide_data(pkg, n, parts[n - 1], width, height, pres, layouts, masters, budget)
        for shape in slide.shapes:
            text = _compact(_extract_plain_text(shape.tx_body))
            if text:
                key = (n, shape.shape_id)
                if not shape.shape_id or key in expected:
                    raise ComError(f"Missing or duplicate XML text shape ID on slide {n}")
                expected[key] = text
    return expected


def measure_deck_com(
    deck_path: Path,
    slide_numbers: list[int],
    *,
    timeout_sec: float = 60.0,
    expected_digest: str | None = None,
) -> RenderedDeck:
    """Measure rendered slide geometry via PowerPoint COM in a PowerShell subprocess."""
    if sys.platform != "win32":
        raise ComError("PowerPoint COM mode is only supported on Windows")
    ps_exe = shutil.which("powershell.exe")
    if ps_exe is None:
        raise ComError("powershell.exe was not found on PATH")

    if not math.isfinite(timeout_sec) or timeout_sec <= 0:
        raise ComError("Invalid timeout")
    if deck_path.suffix.lower() != ".pptx":
        raise ComError("COM requires a standard .pptx presentation")
    slides_csv = ",".join(str(n) for n in slide_numbers)

    with tempfile.TemporaryDirectory(prefix="deckink_com_") as td:
        snapshot = Path(td) / "verified.pptx"
        shutil.copyfile(deck_path, snapshot)
        digest = file_digest(snapshot)
        if expected_digest is not None and expected_digest != digest:
            raise ComError("Input deck changed after XML validation")
        with PptxPackage(snapshot) as pkg:
            pkg.validate_for_com()
            expected = _expected_text(pkg, slide_numbers)
        script_path = Path(td) / "measure_com.ps1"
        script_path.write_text(_POWERSHELL_SCRIPT, encoding="utf-8")
        cmd = [
            ps_exe,
            "-NoProfile",
            "-NonInteractive",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(script_path),
            "-DeckPath",
            str(snapshot),
            "-ExpectedHash",
            digest,
            "-SlidesCsv",
            slides_csv,
            "-TimeoutSeconds",
            str(timeout_sec),
        ]
        try:
            proc = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                # Allow the cooperative deadline to unwind the PowerShell finally blocks.
                timeout=timeout_sec + 5,
                check=False,
            )
        except subprocess.TimeoutExpired as exc:
            raise ComError(
                f"PowerPoint COM measurement timed out after {timeout_sec:g}s"
            ) from exc
        except OSError as exc:
            raise ComError(f"Failed to launch PowerShell COM helper: {exc}") from exc

    if proc.returncode != 0:
        detail = (proc.stderr or proc.stdout or "").strip()
        raise ComError(
            f"PowerPoint COM measurement failed (exit {proc.returncode}): "
            f"{detail or 'no details'}"
        )

    stdout = proc.stdout.strip()
    if not stdout:
        raise ComError("PowerPoint COM helper produced empty stdout")
    try:
        raw_payload = json.loads(stdout, object_pairs_hook=unique_keys)
    except ValueError as exc:
        raise ComError(f"PowerPoint COM helper returned invalid JSON: {exc}") from exc

    rendered = parse_com_payload(raw_payload, expected_slides=slide_numbers)
    for slide in rendered.slides:
        for shape in slide.shapes:
            key = (slide.slide_number, shape.shape_id)
            if key in expected:
                text = _compact("".join(p.text for p in shape.paragraphs))
                if shape.text_bbox is None or text != expected.pop(key):
                    raise ComError(f"Missing or inconsistent text for shape {key}")
    if expected:
        raise ComError(f"Missing COM measurement for shape {next(iter(expected))}")
    return rendered
