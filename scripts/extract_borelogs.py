"""
extract_borelogs.py  (Offline OCR version — no API required)
-------------------------------------------------------------
Reads a combined PDF of scanned borelogs, splits pages by borehole,
extracts soil data using Tesseract OCR, and writes master_data.xlsx.

Designed for a fixed borelog layout from one SI contractor:
  - Left columns : Sample depth, USCS symbol, graphic log, soil description
  - Right columns: SPT table with depth (m), blows, N60/N-value

Usage:
    python scripts/extract_borelogs.py

Requirements (one-time install):
    pip install pytesseract Pillow openpyxl
    # Tesseract must also be installed on the OS:
    # Windows : https://github.com/UB-Mannheim/tesseract/wiki
    # Mac     : brew install tesseract
    # Linux   : sudo apt install tesseract-ocr
"""

import os
import re
import sys
import subprocess
import tempfile
from pathlib import Path

import pytesseract
from PIL import Image
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ── Config ────────────────────────────────────────────────────────────────────
BASE_DIR    = Path(__file__).parent.parent
INPUT_DIR   = BASE_DIR / "input_pdfs"
OUTPUT_FILE = BASE_DIR / "master_data.xlsx"
MAX_LAYERS  = 15
DPI         = 250   # higher DPI = better OCR on scanned docs

# Tesseract path — update if tesseract is not on PATH
# Windows example: pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

# Page splitting — how to detect a new borehole starts on a new page
# The header of each borehole page contains its ID (e.g. "DABH-03")
BH_ID_PATTERN = re.compile(
    r'\b(DA[-\s]?BH[-\s]?\d+|BH[-\s]?\d+|BH\d+)\b', re.IGNORECASE
)

# ── Crop regions (as fraction of page width/height) ───────────────────────────
# Tune these if your borelog layout differs.
# The borelog image shows roughly:
#   Left panel  (USCS + description) : x 0.00–0.60
#   SPT panel (depth + N values)     : x 0.60–1.00
# We crop two strips from each page for cleaner OCR.
CROP_HEADER   = (0.00, 0.00, 1.00, 0.08)   # top strip — borehole ID, GL
CROP_USCS     = (0.03, 0.08, 0.12, 0.98)   # USCS symbol column
CROP_SPT      = (0.60, 0.08, 1.00, 0.98)   # SPT table (right panel)
CROP_DEPTH    = (0.00, 0.08, 0.08, 0.98)   # depth markers (left edge)
CROP_LEFT_PANEL = (0.00, 0.15, 0.60, 0.98) # combined depth + USCS + description

# Soil reference table for matching
SOIL_REFERENCE = {
    "Fill": (2,  7,  2),
    "AC1":  (3,  10, 2),
    "AC2":  (24, 50, 2),
    "AC3":  (13, 45, 2),
    "AC4":  (24, 50, 2),
    "AC5":  (14, 32, 2),
    "AC6":  (19, 33, 2),
    "AS1":  (25, 50, 1),
    "AS2":  (12, 40, 1),
}

# USCS codes that indicate sand/gravel (As group, soil_type=1)
USCS_SAND = {"SM", "SP", "SW", "SC", "GW", "GP", "GM", "GC"}

# USCS codes that indicate clay/silt (Ac group, soil_type=2)
USCS_CLAY = {"CH", "CL", "ML", "MH", "OH", "OL", "PT"}

USCS_ALL = USCS_SAND | USCS_CLAY

# Colour keywords for Ac sub-unit disambiguation (checked in order)
# Each entry: (keywords_any_of, unit)
AC_COLOUR_RULES = [
    (["olive"],                          "AC6"),   # light olive brown
    (["strong brown", "reddish brown",
      "yellowish brown"],                "AC3"),   # strong/warm browns → Ac3
    (["brown"],                          "AC3"),   # any remaining brown
    (["dark greenish"],                  "AC4"),   # dark greenish gray
]
# ──────────────────────────────────────────────────────────────────────────────


def pdf_to_images(pdf_path: Path, dpi: int = DPI) -> list:
    """Rasterise every PDF page to a PIL Image using pdftoppm."""
    with tempfile.TemporaryDirectory() as tmpdir:
        prefix = os.path.join(tmpdir, "page")
        subprocess.run(
            ["pdftoppm", "-jpeg", "-r", str(dpi), str(pdf_path), prefix],
            check=True, capture_output=True
        )
        files = sorted(Path(tmpdir).glob("*.jpg"))
        images = [Image.open(f).copy() for f in files]
    return images


def crop(img: Image.Image, fracs: tuple) -> Image.Image:
    """Crop image by fractional coordinates (x0, y0, x1, y1)."""
    w, h = img.size
    x0, y0, x1, y1 = fracs
    return img.crop((int(x0*w), int(y0*h), int(x1*w), int(y1*h)))


def ocr(img: Image.Image, config: str = "--psm 6") -> str:
    """Run Tesseract OCR on a PIL image and return text."""
    return pytesseract.image_to_string(img, config=config)


def ocr_digits(img: Image.Image) -> str:
    """OCR tuned for numeric columns."""
    return pytesseract.image_to_string(
        img, config="--psm 6 -c tessedit_char_whitelist=0123456789./><N= \n"
    )


CROP_DESC     = (0.13, 0.08, 0.60, 0.98)   # soil description column

SOIL_TEXT_HINTS = (
    "CLAY", "SILT", "SAND", "SANDSTONE", "GRAVEL", "FILL",
    "PLASTICITY", "DILATANCY", "TOUGHNESS", "WEATHERED",
)


def normalize_ocr_depth(token: str) -> float | None:
    """Normalise common OCR mistakes in depth tokens like U.UU -> 0.00."""
    cleaned = (
        token.strip()
        .replace("U", "0")
        .replace("O", "0")
        .replace("o", "0")
        .replace("I", "1")
        .replace("l", "1")
    )
    try:
        return float(cleaned)
    except ValueError:
        return None


def infer_uscs_from_description(description: str) -> str | None:
    """Fallback USCS guess when the code is unreadable in OCR output."""
    desc_upper = description.upper()
    if "SANDSTONE" in desc_upper or "SILTY SAND" in desc_upper:
        return "SM"
    if "SAND" in desc_upper:
        return "SM"
    if "SILT" in desc_upper:
        return "ML"
    if "CLAY" in desc_upper:
        return "CL"
    if "PEAT" in desc_upper:
        return "PT"
    return None


def parse_left_panel_layers(left_text: str) -> list:
    """
    Parse layer starts, USCS codes, and descriptions from one OCR pass over
    the full left panel. This is more reliable than OCR on narrow strips.
    """
    lines = [line.rstrip() for line in left_text.splitlines()]
    candidates = []

    for idx, line in enumerate(lines):
        m = re.match(r'\s*([0-9OUolI]{1,2}\.\d{2})\b(.*)$', line)
        if not m:
            continue
        depth = normalize_ocr_depth(m.group(1))
        if depth is None:
            continue
        candidates.append((idx, round(depth, 2)))

    layers = []
    for pos, (line_idx, depth) in enumerate(candidates):
        next_idx = candidates[pos + 1][0] if pos + 1 < len(candidates) else len(lines)
        block_lines = lines[line_idx:next_idx]
        block_text = "\n".join(block_lines).strip()
        upper = block_text.upper()

        has_soil_text = any(hint in upper for hint in SOIL_TEXT_HINTS)
        uscs_match = re.search(r'\b(CH|CL|ML|MH|SM|SP|SW|SC|GW|GP|GM|GC|PT|OH|OL)\b', upper)
        if not has_soil_text and not uscs_match:
            continue

        description = " ".join(part.strip() for part in block_lines if part.strip())
        description = re.sub(r'^\s*[0-9OUolI]{1,2}\.\d{2}\b\s*', '', description)
        description = re.sub(r'\s+', ' ', description).strip()

        uscs = uscs_match.group(1) if uscs_match else infer_uscs_from_description(description)
        if not uscs:
            continue

        layers.append((depth, uscs, description.lower()))

    deduped = []
    seen_depths = set()
    for depth, uscs, description in layers:
        if depth in seen_depths:
            continue
        seen_depths.add(depth)
        deduped.append((depth, uscs, description))

    return deduped


def extract_bh_id(text: str) -> str | None:
    """Find borehole ID from 'BOREHOLE NO. : DABH-03' style header."""
    # Primary: structured header field
    m = re.search(r'BOREHOLE\s+NO\.?\s*[:\-]\s*(\S+)', text, re.IGNORECASE)
    if m:
        raw = m.group(1).strip().upper()
        return raw

    # Fallback: bare ID pattern anywhere in text
    m = BH_ID_PATTERN.search(text)
    if m:
        raw = m.group(1).replace(" ", "").upper()
        nums   = re.search(r'\d+', raw)
        prefix = re.sub(r'\d', '', raw).rstrip('-')
        if nums:
            return f"{prefix}-{nums.group().zfill(2)}"
    return None


def extract_ground_level(text: str) -> float | None:
    """Find ground elevation from 'ELEVATION : 1.973' style header."""
    # Primary: structured header field (confirmed = ground level mRL)
    m = re.search(r'ELEVATION\s*[:\-]\s*([+-]?\d+\.?\d*)', text, re.IGNORECASE)
    if m:
        try:
            return float(m.group(1))
        except ValueError:
            pass

    # Fallbacks
    patterns = [
        r'(?:ground\s*level|GL)\s*[:\-]\s*([+-]?\d+\.?\d*)',
        r'([+-]?\d+\.\d+)\s*(?:m\s*)?(?:RL|mRL)',
    ]
    for pat in patterns:
        m = re.search(pat, text, re.IGNORECASE)
        if m:
            try:
                return float(m.group(1))
            except ValueError:
                continue
    return None


def parse_descriptions(desc_text: str, uscs_layers: list) -> dict:
    """
    Map each layer's depth_from to the soil description text on that page.
    Returns dict: {depth_from -> description_string}
    """
    desc_map = {}
    if not uscs_layers:
        return desc_map

    # Split description text into blocks and assign to layers by order
    # Each layer in the borelog has one description block
    blocks = [b.strip() for b in re.split(r'\n{2,}', desc_text) if b.strip()]

    for i, (d_from, _) in enumerate(uscs_layers):
        desc_map[d_from] = blocks[i].lower() if i < len(blocks) else ""

    return desc_map


def process_page(img: Image.Image) -> dict | None:
    """
    Extract borehole data from a single page image.
    Returns a borehole dict or None if the page is not a borelog page.
    """
    # ── Header: BH ID + ground elevation ─────────────────────────────────────
    # The header occupies the top ~15% — OCR a wider strip to catch both
    # the left-side label column and right-side value column
    header_text = ocr(crop(img, (0.00, 0.00, 1.00, 0.15)))

    bh_id = extract_bh_id(header_text)
    gl    = extract_ground_level(header_text)

    # ── Body columns ──────────────────────────────────────────────────────────
    left_text   = ocr(crop(img, CROP_LEFT_PANEL), "--psm 6")
    spt_text    = ocr(crop(img, CROP_SPT), "--psm 6")

    left_layers = parse_left_panel_layers(left_text)
    uscs_layers = [(depth, uscs) for depth, uscs, _ in left_layers]
    spt_points  = parse_spt_table(spt_text)
    desc_map    = {depth: description for depth, _, description in left_layers}
    layers      = assign_spt_to_layers(uscs_layers, spt_points, desc_map)

    # ── Pile toe = deepest layer with SPT-N ──────────────────────────────────
    toe_layer = next(
        (l for l in reversed(layers) if l["spt_n"] is not None), None
    )
    toe = {}
    if toe_layer:
        toe = {
            "soil_name": toe_layer["soil_name"],
            "soil_type": toe_layer["soil_type"],
            "spt_n":     toe_layer["spt_n"],
        }

    return {
        "borehole_id":          bh_id,
        "ground_elevation_mRL": gl,
        "soil_layers":          layers,
        "pile_toe":             toe,
        "_page_uscs_raw":       left_text[:200],
        "_page_spt_raw":        spt_text[:200],
    }


def parse_spt_table(spt_text: str) -> list:
    """
    Parse the SPT column text into a list of (depth_m, n_value) tuples.

    The SPT table in this borelog format has rows like:
        1.15   3/30   N40=3
        3.15   5/30   N40=5
        ...
        13.15  95/30  N>50

    We extract: depth and the N-value (the number after N40= or N60= or N=,
    or 50 for N>50 / refusal).
    """
    results = []

    # Pattern: depth  blows/drive  N_xx=value  (or N>50 / refusal)
    # Examples: "1.15  3/30  N40=3"  "13.15  95/30  N>50"
    row_pattern = re.compile(
        r'(\d+\.?\d*)'           # depth (group 1)
        r'\s+'
        r'\d+[/\\]\d+'           # blows/drive  e.g. 3/30
        r'\s+'
        r'N\w*'                  # N40 or N60 or N
        r'(?:=\s*(\d+)|>\s*50)', # =value (group 2)  OR  >50 (refusal)
        re.IGNORECASE
    )

    for m in row_pattern.finditer(spt_text):
        depth = float(m.group(1))
        n_raw = m.group(2)
        n_val = float(n_raw) if n_raw else 50.0   # >50 → use 50
        results.append((depth, n_val))

    # Fallback: line-based parsing for noisier OCR output.
    if not results:
        for line in spt_text.splitlines():
            line = line.strip()
            if not line:
                continue

            m = re.search(r'(\d{1,2}\.\d{2}).{0,20}?(\d{1,3})\s*/\s*(\d{1,2})', line)
            if m:
                try:
                    depth = float(m.group(1))
                    blows = int(m.group(2))
                    drive = int(m.group(3))
                except ValueError:
                    continue
                n_val = 50.0 if blows >= 50 or drive < 30 else float(blows)
                results.append((depth, n_val))
                continue

            m = re.search(r'(\d{1,2}\.\d{2}).{0,20}?(\d{1,2})30\b', line)
            if m:
                try:
                    depth = float(m.group(1))
                    blows = int(m.group(2))
                except ValueError:
                    continue
                n_val = 50.0 if blows >= 50 else float(blows)
                results.append((depth, n_val))

    deduped = {}
    for depth, n_val in results:
        deduped[round(depth, 2)] = n_val

    return sorted(deduped.items(), key=lambda x: x[0])


def parse_uscs_symbols(uscs_text: str, depth_text: str) -> list:
    """
    Parse USCS symbols and their approximate depths.
    Returns list of (depth_from, uscs_code) sorted by depth.
    """
    # Extract depth markers from left column
    depth_vals = []
    for m in re.finditer(r'(\d+\.\d+|\d+\.00)', depth_text):
        try:
            depth_vals.append(float(m.group(1)))
        except ValueError:
            continue
    depth_vals = sorted(set(depth_vals))

    # Extract USCS codes
    uscs_codes = re.findall(
        r'\b(CH|CL|ML|MH|SM|SP|SW|SC|GW|GP|GM|GC|PT|OH|OL)\b',
        uscs_text.upper()
    )

    # Pair each unique USCS code with the nearest depth marker
    layers = []
    for i, code in enumerate(uscs_codes):
        d_from = depth_vals[i] if i < len(depth_vals) else (
            depth_vals[-1] if depth_vals else i * 3.0
        )
        layers.append((d_from, code))

    return layers


def classify_soil_unit(uscs: str, spt_n: float | None,
                        description: str, as_index: int) -> tuple[str, int]:
    """
    Classify a soil layer into a soil unit code and type (1=Sand, 2=Clay).

    Priority order:
      1. Fill detection   — description contains 'fill' OR spt_n ≤ 7
      2. Sand vs Clay     — USCS code
      3. Ac sub-unit      — SPT-N range, then colour keyword from description
      4. As sub-unit      — as_index (0 = first As layer = As1, else As2)

    Returns (unit_code, soil_type)
    """
    desc_lower = description.lower()
    n = spt_n if spt_n is not None else 0

    # ── Step 1: Fill — only if description explicitly says 'fill' ────────────
    # Don't use SPT-N alone; N≤7 clays are Ac1, not Fill
    if "fill" in desc_lower or "fill material" in desc_lower:
        return "Fill", 2

    # ── Step 2: Sand vs Clay from USCS ───────────────────────────────────────
    uscs_upper = uscs.upper().strip()
    is_sand = uscs_upper in USCS_SAND

    # ── Step 3a: As sub-unit (sand) ──────────────────────────────────────────
    if is_sand:
        unit = "AS1" if as_index == 0 else "AS2"
        return unit, 1

    # ── Step 3b: Ac sub-unit (clay/silt) ─────────────────────────────────────
    # Ac1: very soft to medium (N ≤ 10) — colour keywords don't override this
    if spt_n is None or n <= 10:
        return "AC1", 2

    # For N > 10 check colour keywords first
    for keywords, unit in AC_COLOUR_RULES:
        if any(kw in desc_lower for kw in keywords):
            return unit, 2

    # No colour match — use SPT-N range
    if 11 <= n <= 23:
        return "AC5", 2   # medium stiff, no colour signal
    else:
        return "AC2", 2   # N 24–50, default


def assign_spt_to_layers(uscs_layers: list, spt_points: list,
                          desc_map: dict, max_depth: float = 60.0) -> list:
    """
    Build a layer table combining USCS layers, SPT-N values, and
    soil descriptions. Uses classify_soil_unit for accurate unit assignment.

    desc_map: dict of {depth_from -> description_text} from OCR
    """
    if not uscs_layers:
        return []

    # Build depth boundaries
    boundaries = []
    for i, (d_from, code) in enumerate(uscs_layers):
        d_to = uscs_layers[i + 1][0] if i + 1 < len(uscs_layers) else max_depth
        boundaries.append((d_from, d_to, code))

    layers    = []
    as_index  = 0   # tracks how many As layers we've seen (for As1/As2 split)

    for d_from, d_to, uscs in boundaries:
        # Average SPT-N for this layer
        pts   = [n for (d, n) in spt_points if d_from <= d < d_to]
        avg_n = round(sum(pts) / len(pts), 1) if pts else None

        # Best description match for this depth range
        desc = desc_map.get(d_from, "")

        unit, soil_type = classify_soil_unit(uscs, avg_n, desc, as_index)

        # Track As layer index
        if soil_type == 1:
            as_index += 1

        layers.append({
            "soil_name":  unit,
            "soil_type":  soil_type,
            "depth_from": d_from,
            "depth_to":   d_to,
            "spt_n":      avg_n,
        })

    return layers






def group_pages_by_borehole(pages_data: list) -> list:
    """
    Some boreholes span multiple pages. Group consecutive pages
    that share the same BH ID and merge their layer data.
    """
    grouped = {}
    order   = []

    for pg in pages_data:
        bh_id = pg.get("borehole_id") or f"UNKNOWN_{len(order)}"
        if bh_id not in grouped:
            grouped[bh_id] = pg.copy()
            order.append(bh_id)
        else:
            # Merge: append deeper layers from subsequent pages
            existing_max = max(
                (l["depth_to"] for l in grouped[bh_id]["soil_layers"]),
                default=0
            )
            new_layers = [
                l for l in pg["soil_layers"]
                if l["depth_from"] >= existing_max - 0.1
            ]
            grouped[bh_id]["soil_layers"].extend(new_layers)

            # Update toe to deepest
            if pg.get("pile_toe") and pg["pile_toe"].get("spt_n"):
                grouped[bh_id]["pile_toe"] = pg["pile_toe"]

    return [grouped[k] for k in order]


# ── Excel writer (same as before) ─────────────────────────────────────────────

def write_master_data(records: list, output_path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Master Data"

    hdr_font  = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    hdr_fill  = PatternFill("solid", start_color="1F4E79")
    center    = Alignment(horizontal="center", vertical="center")
    wrap      = Alignment(wrap_text=True, vertical="center")
    thin      = Side(style="thin", color="BFBFBF")
    border    = Border(left=thin, right=thin, top=thin, bottom=thin)
    inp_font  = Font(name="Arial", color="0000FF", size=9)
    norm_font = Font(name="Arial", size=9)

    # Row 1 section headers
    ws.merge_cells("A1:C1"); ws["A1"] = "BOREHOLE INFO"
    ws.merge_cells("D1:F1"); ws["D1"] = "PILE TOE"
    last_col = get_column_letter(7 + MAX_LAYERS * 4 - 1)
    ws.merge_cells(f"G1:{last_col}1")
    ws["G1"] = f"SOIL LAYERS (up to {MAX_LAYERS})"
    for cell in [ws["A1"], ws["D1"], ws["G1"]]:
        cell.font = hdr_font; cell.fill = hdr_fill; cell.alignment = center

    # Row 2 column headers
    base_hdrs = [
        "Borehole ID", "Ground Elevation\n(mRL)", "Notes",
        "Toe Soil Name", "Toe Soil Type\n(1=Sand 2=Clay)", "Toe SPT-N"
    ]
    layer_hdrs = []
    for i in range(1, MAX_LAYERS + 1):
        layer_hdrs += [f"L{i}\nSoil Name", f"L{i}\nFrom (m)",
                       f"L{i}\nTo (m)",    f"L{i}\nSPT-N"]
    all_hdrs = base_hdrs + layer_hdrs
    for col, hdr in enumerate(all_hdrs, 1):
        cell = ws.cell(row=2, column=col, value=hdr)
        cell.font      = Font(name="Arial", bold=True, color="FFFFFF", size=9)
        cell.fill      = PatternFill("solid", start_color="2E75B6")
        cell.alignment = wrap
        cell.border    = border
    ws.row_dimensions[2].height = 36

    # Data rows
    for rec in records:
        toe = rec.get("pile_toe") or {}
        row = [
            rec.get("borehole_id", ""),
            rec.get("ground_elevation_mRL"),
            "",
            toe.get("soil_name", ""),
            toe.get("soil_type"),
            toe.get("spt_n"),
        ]
        for i in range(MAX_LAYERS):
            lyrs = rec.get("soil_layers", [])
            if i < len(lyrs):
                l = lyrs[i]
                row += [l.get("soil_name",""), l.get("depth_from"), l.get("depth_to"), l.get("spt_n")]
            else:
                row += ["", None, None, None]

        ws.append(row)
        r = ws.max_row
        for col in range(1, len(row) + 1):
            cell = ws.cell(row=r, column=col)
            cell.border    = border
            cell.font      = inp_font if col != 3 else norm_font
            cell.alignment = center

    # Column widths
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 20
    for col in ["D", "E", "F"]:
        ws.column_dimensions[col].width = 13
    for i in range(MAX_LAYERS * 4):
        col = get_column_letter(7 + i)
        ws.column_dimensions[col].width = 11
    ws.freeze_panes = "A3"

    # Instructions sheet
    ws2 = wb.create_sheet("Instructions")
    lines = [
        ["PILE DESIGN AUTOMATION — MASTER DATA (OCR Version)"],
        [""],
        ["WORKFLOW"],
        ["1. Place combined borelog PDF in input_pdfs/ folder"],
        ["2. Run:  python scripts/extract_borelogs.py"],
        ["3. Open master_data.xlsx — REVIEW and correct any OCR errors (blue cells)"],
        ["4. Run:  python scripts/generate_pile_designs.py"],
        ["5. Collect output_excel/*.xlsx — one file per borehole"],
        [""],
        ["WHY YOU MUST REVIEW STEP 3"],
        ["OCR on scanned PDFs is highly accurate but not perfect."],
        ["Always sanity-check: ground elevation, SPT-N values, soil unit codes."],
        ["The Notes column (col C) is free for your comments — ignored by generator."],
        [""],
        ["COMMON OCR FIXES NEEDED"],
        ["• Ground elevation not found → type it in manually (col B)"],
        ["• SPT-N read as None → check original PDF and fill in"],
        ["• Soil unit guessed wrong → correct to AC1/AC2/AS1 etc."],
        ["• Borehole ID missing → fill in manually"],
        [""],
        ["SOIL UNIT CODES"],
        ["Fill  Soft to medium fill,          SPT-N  2–7"],
        ["AC1   Alluvium Cohesive very soft,   SPT-N  3–10"],
        ["AC2   Alluvium Cohesive medium-hard, SPT-N  24–50"],
        ["AC3   Alluvium Cohesive med stiff,   SPT-N  13–45"],
        ["AC4   Alluvium Cohesive med stiff,   SPT-N  24–50"],
        ["AC5   Alluvium Cohesive stiff,       SPT-N  14–32"],
        ["AC6   Alluvium Cohesive stiff,       SPT-N  19–33"],
        ["AS1   Alluvium Sandy dense,          SPT-N  25–50"],
        ["AS2   Alluvium Sandy very dense,     SPT-N  12–40"],
    ]
    for r, row_data in enumerate(lines, 1):
        for c, val in enumerate(row_data, 1):
            cell = ws2.cell(row=r, column=c, value=val)
            cell.font = Font(name="Arial",
                             bold=(r in (1, 3, 10, 14, 20)),
                             size=10 if r == 1 else 9)
    ws2.column_dimensions["A"].width = 55

    wb.save(output_path)
    print(f"  ✓ Saved → {output_path}")


def main():
    pdf_files = sorted(INPUT_DIR.glob("*.pdf"))
    if not pdf_files:
        print(f"No PDF files found in: {INPUT_DIR}")
        print("Place your combined borelog PDF in input_pdfs/ and re-run.")
        sys.exit(1)

    if len(pdf_files) > 1:
        print(f"Found {len(pdf_files)} PDFs — processing all.")
    else:
        print(f"Found: {pdf_files[0].name}")

    all_pages = []
    for pdf_path in pdf_files:
        print(f"\nRasterising {pdf_path.name} at {DPI} DPI...")
        images = pdf_to_images(pdf_path, DPI)
        print(f"  {len(images)} pages — running OCR...")

        for i, img in enumerate(images, 1):
            print(f"  Page {i}/{len(images)}...", end="\r")
            result = process_page(img)
            if result:
                all_pages.append(result)

    print(f"\n\nGrouping pages by borehole...")
    boreholes = group_pages_by_borehole(all_pages)

    print(f"Extracted {len(boreholes)} borehole(s):\n")
    for bh in boreholes:
        bh_id  = bh.get("borehole_id", "?")
        gl     = bh.get("ground_elevation_mRL", "not found")
        n_lyrs = len(bh.get("soil_layers", []))
        flag   = "  ⚠ CHECK" if gl is None else ""
        print(f"  {bh_id:<12}  GL={gl} mRL  {n_lyrs} layers{flag}")

    print(f"\nWriting master_data.xlsx...")
    write_master_data(boreholes, OUTPUT_FILE)

    n_missing_gl = sum(1 for b in boreholes if b.get("ground_elevation_mRL") is None)
    n_no_layers  = sum(1 for b in boreholes if not b.get("soil_layers"))

    print("\n── Summary ──────────────────────────────────────────")
    print(f"  Boreholes extracted : {len(boreholes)}")
    if n_missing_gl:
        print(f"  ⚠ Missing GL        : {n_missing_gl}  ← fill in manually")
    if n_no_layers:
        print(f"  ⚠ No layers found   : {n_no_layers}  ← check OCR output")
    print("  Review master_data.xlsx before running generate_pile_designs.py")
    print("─────────────────────────────────────────────────────")


if __name__ == "__main__":
    main()
