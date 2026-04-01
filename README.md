# Pile Design Automation
## Automated Borelog → Pile Design Excel Generator (Fully Offline)

> **No API key required. No internet connection required. Everything runs locally on your machine.**

---

## Folder Structure

```
pile_automation/
│
├── input_pdfs/                  ← Place your combined borelog PDF here
├── output_excel/                ← Generated pile design files appear here
│
├── scripts/
│   ├── extract_borelogs.py      ← Step 1: PDF → master_data.xlsx  (OCR)
│   └── generate_pile_designs.py ← Step 2: master_data.xlsx → Excel files
│
├── DABH03_r1_TEMPLATE.xlsx      ← Pile design template (do not rename)
├── master_data.xlsx             ← Auto-generated; always review before Step 2
└── README.md
```

---

## One-Time Setup

### 1. Install Python
Download from https://python.org — version 3.9 or newer.

### 2. Install Tesseract OCR engine
Tesseract is the OCR engine that reads text from scanned PDFs. Install it once on your OS:

| OS | Command |
|----|---------|
| Windows | Download installer from https://github.com/UB-Mannheim/tesseract/wiki |
| Mac | `brew install tesseract` |
| Linux | `sudo apt install tesseract-ocr` |

After installing on Windows, note the install path (e.g. `C:\Program Files\Tesseract-OCR\tesseract.exe`).
If Tesseract is not on your system PATH, open `scripts/extract_borelogs.py` and uncomment this line near the top, updating the path:
```python
# pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
```

### 3. Install Python libraries
Open a terminal / command prompt in the `pile_automation/` folder and run:
```
pip install pytesseract Pillow openpyxl
```

---

## Daily Workflow

### Step 1 — Place your PDF
Copy the combined borelog PDF (all 24 boreholes) into the `input_pdfs/` folder.
- The script expects a single combined PDF with all boreholes.
- Multiple PDFs in the folder are also supported — they will all be processed.

### Step 2 — Extract soil data
```
python scripts/extract_borelogs.py
```
The script will:
- Rasterise each PDF page at 250 DPI
- OCR the header to extract borehole ID (`BOREHOLE NO.`) and ground elevation (`ELEVATION`)
- OCR the USCS symbol column, soil description column, and SPT table
- Classify each soil layer into the correct unit code (see classification logic below)
- Write all results to `master_data.xlsx`

Progress is printed to the terminal. Any boreholes with missing ground elevation are flagged with ⚠.

### Step 3 — Review master_data.xlsx *(do not skip)*
Open `master_data.xlsx` and verify:

| Column | What to check |
|--------|--------------|
| Ground Elevation (mRL) | Must match the `ELEVATION` field in the borelog header |
| Soil layer names | Should be one of: Fill, AC1–AC6, AS1, AS2 |
| SPT-N values | Sanity check against your printed borelog |
| Pile toe soil name & type | Deepest layer — confirm 1=Sand or 2=Clay is correct |

**Blue cells are editable** — correct any OCR errors directly in the spreadsheet.
The Notes column (col C) is free for your comments and is ignored by the generator.
The Instructions sheet inside the file has a full guide.

### Step 4 — Generate pile designs
```
python scripts/generate_pile_designs.py
```
One Excel file per borehole is saved to `output_excel/`, named `DABH-XX_PileDesign.xlsx`.

The generator applies these rules automatically:
- **50 m depth cap** — layers below 50 m are dropped
- **4 m friction exclusion** — top 4 m from ground surface contributes zero skin friction; layers are split at 4 m where needed
- **Layer merging** — consecutive same-unit layers with SPT-N within 20% of each other are merged using a thickness-weighted average
- **Soil unit matching** — any unrecognised unit is replaced with the closest match by SPT-N midpoint

---

## Fixed Design Parameters

The following are set once and apply to all 24 boreholes. To change them, open
`scripts/generate_pile_designs.py` and edit the config block near the top:

```python
PILE_TYPE     = "B"    # B = Bored pile, D = Diaphragm wall
PILE_DIAMETER = 1.5    # metres
MAX_DEPTH_M   = 50.0   # pile design depth cap (metres)
FRICTION_EXCL_M = 4.0  # no-friction zone from ground surface (metres)
```

Design loads and resistance factors (φ values) remain in the template Excel itself.

---

## Soil Classification Logic

The OCR script classifies each layer using USCS symbol, SPT-N value, and colour keywords
extracted from the soil description text. Classification priority:

| Priority | Condition | → Unit |
|----------|-----------|--------|
| 1 | Description contains `"fill"` | **Fill** |
| 2 | USCS is sand group (SM, SP, SW, SC, GW, GP, GM, GC) — first occurrence | **AS1** |
| 2 | USCS is sand group — subsequent occurrence | **AS2** |
| 3 | USCS is clay/silt group, N ≤ 10 | **AC1** |
| 4 | N > 10, description contains `"olive"` | **AC6** |
| 4 | N > 10, description contains `"brown"` | **AC3** |
| 4 | N > 10, description contains `"dark greenish"` | **AC4** |
| 5 | N 11–23, no colour match | **AC5** |
| 5 | N 24–50, no colour match | **AC2** ← default |

---

## Soil Unit Code Reference

| Code | Soil Classification | Colour | SPT-N Range | Type |
|------|--------------------|----|-------------|------|
| Fill | Fill Material | Reddish brown | 2–7 | Clay (2) |
| AC1 | Alluvium Cohesive — Very soft to medium | Dark gray | 3–10 | Clay (2) |
| AC2 | Alluvium Cohesive — Medium to hard | Greenish gray | 24–50 | Clay (2) |
| AC3 | Alluvium Cohesive — Medium stiff to hard | Strong brown | 13–45 | Clay (2) |
| AC4 | Alluvium Cohesive — Medium stiff to hard | Dark greenish gray | 24–50 | Clay (2) |
| AC5 | Alluvium Cohesive — Medium stiff to stiff | Greenish gray | 14–32 | Clay (2) |
| AC6 | Alluvium Cohesive — Medium stiff to stiff | Light olive brown | 19–33 | Clay (2) |
| AS1 | Alluvium Cohesion — Dense (Sand & Gravel) | Black / dark grayish brown | 25–50 | Sand (1) |
| AS2 | Alluvium Cohesion — Very Dense (Sand & Gravel) | Dark gray to very dark gray | 12–40 | Sand (1) |

---

## Troubleshooting

| Problem | Solution |
|---------|----------|
| `No PDF files found` | Check PDF is placed in `input_pdfs/` folder |
| `Template not found` | Ensure `DABH03_r1_TEMPLATE.xlsx` is in the root folder |
| `ModuleNotFoundError: pytesseract` | Run `pip install pytesseract Pillow openpyxl` |
| `TesseractNotFound` error | Install Tesseract (see Setup step 2) or set the path in `extract_borelogs.py` |
| Ground elevation shows `None` | Type it in manually in `master_data.xlsx` col B before running Step 4 |
| Wrong soil unit codes | Correct in `master_data.xlsx` — refer to the soil unit table above |
| Wrong SPT-N values | Correct in `master_data.xlsx` — check against printed borelog |
| Borehole ID missing | Fill in manually in `master_data.xlsx` col A |
| Output Excel shows `#REF!` errors | Check that the template file has not been modified or renamed |

---

## Privacy & Data Security

This system is **fully offline**. No data leaves your machine at any point:
- No API calls are made
- No internet connection is used after initial library installation
- All processing (OCR, classification, Excel generation) runs locally
- PDFs and extracted data never leave the `pile_automation/` folder
