"""
generate_pile_designs.py
------------------------
Reads master_data.xlsx and generates one pile design Excel file per borehole
by populating the template DABH03_r1_TEMPLATE.xlsx.

Layer processing rules applied before writing to template:
  1. DEPTH CAP      — layers truncated at 50m; deeper layers dropped.
  2. 4m EXCLUSION   — top 4m from ground surface carries zero friction.
                      Layers are split at 4m where needed:
                        • Portion 0–4m  → SPT-N set to 0 (no friction)
                        • Portion 4m+   → full SPT-N retained
  3. SOIL GROUPING  — consecutive layers with the same soil unit code are
                      merged if their SPT-N values are within 20% of each
                      other. Merged SPT-N = thickness-weighted average.
  4. SOIL MATCHING  — if a soil name is not in the reference table, the
                      closest match by SPT-N range midpoint is used instead.

Usage:
    python scripts/generate_pile_designs.py
"""

import sys
import openpyxl
from openpyxl import load_workbook
from pathlib import Path

# ── Config ────────────────────────────────────────────────────────────────────
BASE_DIR        = Path(__file__).parent.parent
TEMPLATE_FILE   = BASE_DIR / "DABH03_r1_TEMPLATE.xlsx"
MASTER_FILE     = BASE_DIR / "master_data.xlsx"
OUTPUT_DIR      = BASE_DIR / "output_excel"
MAX_LAYERS      = 15
FRICTION_EXCL_M = 4.0    # metres from ground surface — no friction
MAX_DEPTH_M     = 50.0   # pile design depth cap
MERGE_TOLERANCE = 0.20   # 20% SPT-N tolerance for merging same-unit layers

# Fixed inputs (same for all boreholes)
PILE_TYPE     = "B"
PILE_DIAMETER = 1.5   # metres

# Template sheet / cells
SHEET_NAME      = "D1.5m (DABH01)-Super T"
CELL_BH_ID      = "C3"
CELL_GL         = "G15"
CELL_PILE_TYPE  = "G11"
CELL_PILE_DIA   = "G12"
LAYER_ROW_START = 21
COL_LAYER_NO    = "A"
COL_SOIL_NAME   = "B"
COL_LEVEL_TO    = "D"
COL_SPT_N       = "F"
CELL_TOE_TYPE   = "E45"
CELL_TOE_SOIL   = "E46"
CELL_TOE_N      = "E47"

# Soil reference table — mirrors "Soil matching" sheet in template
# Format: soil_unit -> (spt_n_min, spt_n_max, soil_type)  1=Sand 2=Clay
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
# ──────────────────────────────────────────────────────────────────────────────


def match_soil_unit(soil_name: str, spt_n) -> str:
    """
    Return the best-matching soil unit code.
    - Known code → return as-is.
    - Unknown name + SPT-N → closest unit by midpoint distance.
    - Unknown name + no SPT-N → return original (flag for manual review).
    """
    # Strip the zero-friction marker before matching
    clean = soil_name.rstrip("*")

    if clean in SOIL_REFERENCE:
        return soil_name  # preserve * if present

    if spt_n is None:
        return soil_name

    best_unit = None
    best_dist = float("inf")
    for unit, (lo, hi, _) in SOIL_REFERENCE.items():
        mid  = (lo + hi) / 2
        dist = abs((spt_n or 0) - mid)
        if dist < best_dist:
            best_dist = dist
            best_unit = unit

    # Preserve the * marker on the matched name
    suffix = "*" if soil_name.endswith("*") else ""
    return best_unit + suffix


def apply_depth_cap(layers: list, max_depth: float) -> list:
    """Truncate layers at max_depth; drop any that start at or beyond it."""
    result = []
    for lyr in layers:
        if lyr["depth_from"] >= max_depth:
            break
        if lyr["depth_to"] > max_depth:
            lyr = dict(lyr, depth_to=round(max_depth, 3))
        result.append(lyr)
    return result


def apply_friction_exclusion(layers: list, excl_depth: float) -> list:
    """
    Split layers at excl_depth (4 m from ground surface).
    Portion 0 → excl_depth  : spt_n forced to 0, name marked with *.
    Portion excl_depth → end : original spt_n retained.
    """
    result = []
    for lyr in layers:
        d_from = lyr["depth_from"]
        d_to   = lyr["depth_to"]

        if d_to <= excl_depth:
            # Entirely within exclusion zone
            result.append(dict(lyr, spt_n=0, soil_name=lyr["soil_name"] + "*"))

        elif d_from < excl_depth:
            # Straddles the boundary — split into two sub-layers
            result.append(dict(lyr,
                depth_to=excl_depth,
                spt_n=0,
                soil_name=lyr["soil_name"] + "*"
            ))
            result.append(dict(lyr, depth_from=excl_depth))

        else:
            # Entirely below exclusion zone — no change
            result.append(lyr)

    return result


def weighted_avg_spt(layers: list):
    """Thickness-weighted average SPT-N across a group of layers."""
    total_t = sum(l["depth_to"] - l["depth_from"] for l in layers)
    if total_t == 0:
        return None
    weighted = sum(
        (l["spt_n"] or 0) * (l["depth_to"] - l["depth_from"])
        for l in layers
    )
    return round(weighted / total_t, 1)


def merge_layers(layers: list) -> list:
    """
    Merge consecutive layers with the same soil unit when SPT-N values
    are within MERGE_TOLERANCE of each other.
    Zero-friction layers (marked *) are only merged with other zero-friction
    layers of the same unit.
    """
    if not layers:
        return []

    groups = [[layers[0]]]

    for lyr in layers[1:]:
        prev_group = groups[-1]
        prev       = prev_group[-1]

        same_unit = lyr["soil_name"] == prev["soil_name"]
        n_cur     = lyr["spt_n"]  or 0
        n_prev    = prev["spt_n"] or 0

        if n_prev == 0 and n_cur == 0:
            within_tol = True
        elif n_prev == 0 or n_cur == 0:
            within_tol = False
        else:
            within_tol = (
                abs(n_cur - n_prev) / max(n_prev, n_cur) <= MERGE_TOLERANCE
            )

        if same_unit and within_tol:
            prev_group.append(lyr)
        else:
            groups.append([lyr])

    merged = []
    for group in groups:
        first = group[0]
        last  = group[-1]
        merged.append({
            "soil_name":  first["soil_name"],
            "depth_from": first["depth_from"],
            "depth_to":   last["depth_to"],
            "spt_n":      weighted_avg_spt(group),
        })

    return merged


def process_layers(raw_layers: list) -> list:
    """
    Full processing pipeline:
      depth cap → friction exclusion → merge → soil matching → renumber
    """
    layers = apply_depth_cap(raw_layers, MAX_DEPTH_M)
    layers = apply_friction_exclusion(layers, FRICTION_EXCL_M)
    layers = merge_layers(layers)

    processed = []
    for i, lyr in enumerate(layers):
        soil = match_soil_unit(lyr["soil_name"], lyr["spt_n"])
        processed.append({
            "layer_no":   i + 1,
            "soil_name":  soil,
            "depth_from": lyr["depth_from"],
            "depth_to":   lyr["depth_to"],
            "spt_n":      lyr["spt_n"],
        })

    return processed[:MAX_LAYERS]


def read_master_data(master_path: Path) -> list:
    """Parse master_data.xlsx into a list of borehole dicts."""
    wb = load_workbook(master_path, data_only=True)
    ws = wb["Master Data"]

    boreholes = []
    for row in ws.iter_rows(min_row=3, values_only=True):
        if not row[0]:
            continue

        bh = {
            "borehole_id":          row[0],
            "ground_elevation_mRL": row[1],
            "toe_soil_name":        row[3],
            "toe_soil_type":        int(row[4]) if row[4] else 2,
            "toe_spt_n":            row[5],
            "layers":               []
        }

        for i in range(MAX_LAYERS):
            base = 6 + i * 4
            soil_name  = row[base]     if base     < len(row) else None
            depth_from = row[base + 1] if base + 1 < len(row) else None
            depth_to   = row[base + 2] if base + 2 < len(row) else None
            spt_n      = row[base + 3] if base + 3 < len(row) else None

            if soil_name or depth_to:
                bh["layers"].append({
                    "soil_name":  soil_name or "",
                    "depth_from": float(depth_from) if depth_from is not None else 0.0,
                    "depth_to":   float(depth_to)   if depth_to   is not None else 0.0,
                    "spt_n":      float(spt_n)       if spt_n      is not None else None,
                })

        boreholes.append(bh)

    return boreholes


def depth_to_rl(depth_m, ground_rl):
    if depth_m is None or ground_rl is None:
        return None
    return round(ground_rl - depth_m, 3)


def populate_template(bh: dict) -> openpyxl.Workbook:
    """Load template and write one borehole's processed layers."""
    wb  = load_workbook(str(TEMPLATE_FILE))
    ws  = wb[SHEET_NAME]
    gl  = bh["ground_elevation_mRL"]

    ws[CELL_BH_ID]     = bh["borehole_id"]
    ws[CELL_GL]        = gl
    ws[CELL_PILE_TYPE] = PILE_TYPE
    ws[CELL_PILE_DIA]  = PILE_DIAMETER

    layers = process_layers(bh["layers"])

    for i, lyr in enumerate(layers):
        row = LAYER_ROW_START + i
        ws[f"{COL_LAYER_NO}{row}"]  = lyr["layer_no"]
        ws[f"{COL_SOIL_NAME}{row}"] = lyr["soil_name"]
        # Zero-friction layers write None so the ri formula returns 0
        ws[f"{COL_SPT_N}{row}"]     = lyr["spt_n"] if lyr["spt_n"] else None
        level_to = depth_to_rl(lyr["depth_to"], gl)
        if level_to is not None:
            ws[f"{COL_LEVEL_TO}{row}"] = level_to

    # Clear unused rows
    for i in range(len(layers), MAX_LAYERS):
        row = LAYER_ROW_START + i
        for col in [COL_LAYER_NO, COL_SOIL_NAME, COL_LEVEL_TO, COL_SPT_N]:
            ws[f"{col}{row}"] = None

    ws[CELL_TOE_TYPE] = bh["toe_soil_type"]
    ws[CELL_TOE_SOIL] = bh["toe_soil_name"]
    ws[CELL_TOE_N]    = bh["toe_spt_n"]

    return wb


def main():
    if not TEMPLATE_FILE.exists():
        print(f"ERROR: Template not found: {TEMPLATE_FILE}")
        sys.exit(1)
    if not MASTER_FILE.exists():
        print(f"ERROR: master_data.xlsx not found — run extract_borelogs.py first.")
        sys.exit(1)

    OUTPUT_DIR.mkdir(exist_ok=True)

    print(f"Reading: {MASTER_FILE.name}")
    boreholes = read_master_data(MASTER_FILE)
    print(f"Found {len(boreholes)} borehole(s).\n")
    print(f"Processing rules:")
    print(f"  • Depth cap:          {MAX_DEPTH_M} m")
    print(f"  • Friction exclusion: top {FRICTION_EXCL_M} m from ground surface")
    print(f"  • Merge tolerance:    ±{int(MERGE_TOLERANCE*100)}% SPT-N")
    print()

    for bh in boreholes:
        bh_id    = bh["borehole_id"] or "UNKNOWN"
        safe_id  = bh_id.replace("/", "-").replace(" ", "_")
        out_path = OUTPUT_DIR / f"{safe_id}_PileDesign.xlsx"

        processed = process_layers(bh["layers"])
        print(f"  {bh_id:<12}  GL={bh['ground_elevation_mRL']} mRL  "
              f"{len(bh['layers'])} raw → {len(processed)} processed layers")

        wb = populate_template(bh)
        wb.save(out_path)
        print(f"               → {out_path.name}")

    print(f"\n✓ Done — {len(boreholes)} file(s) saved to: {OUTPUT_DIR}/")


if __name__ == "__main__":
    main()
