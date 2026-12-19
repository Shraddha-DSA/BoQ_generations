# Design-to-BOQ Prototype (DXF → Excel)

A proof of concept that reads a CAD drawing in DXF format, extracts quantities by layer, and generates a structured Bill of Quantities (BOQ) in Excel. Built as a practical assessment for the ZYNO by EliteMindz AI Intern role.

## What it does

1. Reads a DXF file with `ezdxf`.
2. Groups entities by CAD layer (walls, floor, doors, lights, pipes).
3. Computes lengths, areas and counts with `shapely` and basic geometry.
4. Applies deductions (door openings) and derives volumes and areas.
5. Builds validated BOQ items with `pydantic`.
6. Exports an Excel workbook with live formulas for amounts and a grand total.

## Sample result

Input: `data/sample_floor_plan.dxf` (6 m x 4 m room, 230 mm walls, 1 door, 4 LED panels, 1 water pipe).

| Code | Item | Qty | Unit | Amount (INR) |
|---|---|---|---|---|
| ARC-001 | 230mm brick masonry (net of door) | 13.37 | Cu.m | 82,894.00 |
| ARC-002 | Wall plastering, both sides | 116.22 | Sq.m | 44,163.60 |
| ARC-003 | Vitrified tile flooring | 24.00 | Sq.m | 30,000.00 |
| ARC-004 | Flush door with frame | 1 | Nos. | 14,500.00 |
| MEP-001 | LED panel light 600x600 | 4 | Nos. | 8,400.00 |
| MEP-002 | CPVC cold water pipe 25mm | 5.5 | Rmt | 2,475.00 |
| | **Grand total** | | | **1,82,432.60** |

## Project structure

```
.
├── dxf_to_boq.py            # extraction + BOQ + Excel export
├── data/
│   └── sample_floor_plan.dxf
├── output/
│   └── generated_boq.xlsx
├── requirements.txt
└── README.md
```

## Setup

```bash
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

`requirements.txt`:

```
ezdxf
shapely
pydantic
pandas
openpyxl
```

## Usage

```bash
python dxf_to_boq.py data/sample_floor_plan.dxf
```

The BOQ is written to the output path set in the `__main__` block of `dxf_to_boq.py`. Change it there, or call the functions from your own code:

```python
from pathlib import Path
from dxf_to_boq import extract_boq_from_dxf, export_to_excel

items = extract_boq_from_dxf(Path("data/sample_floor_plan.dxf"),
                             unit_to_meter=0.001,   # drawing is in mm
                             wall_height_m=3.0)
export_to_excel(items, Path("output/generated_boq.xlsx"))
```

## Layer conventions

Layers are matched by substring (case-insensitive):

| Layer contains | Entity | Used for |
|---|---|---|
| `A-WALL` | LINE | Wall length → masonry volume, plaster area |
| `A-FLOOR` | closed LWPOLYLINE | Floor area |
| `A-DOOR` | INSERT (block) | Door count and opening deduction |
| `E-LIGHT` | INSERT (block) | Light fixture count |
| `M-PIPE` | LINE | Pipe run length |

## Calculation logic

- Wall length = sum of LINE lengths on `A-WALL` layers.
- Net wall area = wall length × wall height − door count × (0.9 × 2.1 m).
- Masonry volume = net wall area × 0.23 m.
- Plaster area = net wall area × 2 (both sides).
- Amount = quantity × unit rate, calculated by Excel formulas.

## Assumptions and limitations

- Wall height (3.0 m), door size (0.9 × 2.1 m), wall thickness (0.23 m) and unit rates (INR) are assumptions, not read from the drawing. Rates are shown in blue in the workbook so they can be edited.
- Drawing units are passed as `unit_to_meter`. The sample file's header says metres but its coordinates are in millimetres, so the script prints a warning when `$INSUNITS` disagrees with the value used. Always verify units on new drawings.
- Layer matching is substring-based and will miss non-standard layer names.
- Not yet covered: windows, columns, beams, slabs, reinforcement, cable runs, DWG, PDF and scanned drawings.

## Roadmap

1. LLM-assisted layer classification for non-standard layer names.
2. Extraction of schedules, title blocks and notes (materials, grades, sizes).
3. Structural quantities (concrete, formwork, steel) and window openings.
4. PDF and DWG support, then OCR and symbol detection for raster drawings.
5. Confidence scoring, a review interface for flagged items, and a configurable rate library (for example CPWD DSR).
6. REST API (FastAPI) to upload a drawing and receive a BOQ.

## Tech stack

Python, `ezdxf`, `shapely`, `pydantic`, `pandas`, `openpyxl`. Planned: PyMuPDF, PaddleOCR, YOLOv8, FastAPI, an LLM with structured output.
