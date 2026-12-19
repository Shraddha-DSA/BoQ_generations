import math
from pathlib import Path
from typing import List, Literal

import ezdxf
import pandas as pd
from pydantic import BaseModel, Field
from shapely.geometry import Polygon

# $INSUNITS code -> metres per drawing unit
INSUNITS_TO_M = {1: 0.0254, 2: 0.3048, 4: 0.001, 5: 0.01, 6: 1.0}


class BOQItem(BaseModel):
    item_code: str = Field(..., description="Unique BOQ reference code")
    discipline: Literal["Architectural", "Structural", "MEP"]
    description: str = Field(..., description="Standardized work specification")
    unit: str = Field(..., description="Measurement unit (Cu.m, Sq.m, Rmt, Nos.)")
    quantity: float = Field(..., ge=0, description="Calculated exact quantity")
    unit_rate_inr: float = Field(default=0.0, ge=0, description="Estimated unit rate in INR")
    source_layer: str = Field(..., description="Traceability link back to CAD layer")
    confidence: str = Field(default="High (Native Vector CAD)")


def extract_boq_from_dxf(filepath: Path, unit_to_meter: float = 0.001,
                         wall_height_m: float = 3.0) -> List[BOQItem]:
    if not filepath.exists():
        raise FileNotFoundError(f"DXF file not found at: {filepath}")
    doc = ezdxf.readfile(filepath)
    msp = doc.modelspace()

    hdr = doc.header.get("$INSUNITS", 0)
    if hdr in INSUNITS_TO_M and INSUNITS_TO_M[hdr] != unit_to_meter:
        print(f"[WARN] $INSUNITS={hdr} implies {INSUNITS_TO_M[hdr]} m/unit but "
              f"unit_to_meter={unit_to_meter} was used. Verify drawing units.")

    wall_length_m = pipe_length_m = floor_area_sqm = 0.0
    door_count = light_count = 0

    for entity in msp:
        layer = entity.dxf.layer.upper()
        etype = entity.dxftype()
        if etype == "LINE":
            s, e = entity.dxf.start, entity.dxf.end
            d = math.hypot(e.x - s.x, e.y - s.y) * unit_to_meter
            if "A-WALL" in layer:
                wall_length_m += d
            elif "M-PIPE" in layer:
                pipe_length_m += d
        elif etype == "LWPOLYLINE" and entity.closed and "A-FLOOR" in layer:
            pts = [(p[0] * unit_to_meter, p[1] * unit_to_meter) for p in entity.get_points()]
            floor_area_sqm += Polygon(pts).area
        elif etype == "INSERT":
            if "A-DOOR" in layer:
                door_count += 1
            elif "E-LIGHT" in layer:
                light_count += 1

    door_area_deduction = door_count * (0.9 * 2.1)
    net_wall_area = max(0.0, wall_length_m * wall_height_m - door_area_deduction)
    brickwork_volume_cum = net_wall_area * 0.23

    return [
        BOQItem(item_code="ARC-001", discipline="Architectural",
                description="230mm Brick Masonry in CM 1:6 (Net of Door Openings)",
                unit="Cu.m", quantity=round(brickwork_volume_cum, 2),
                unit_rate_inr=6200.0, source_layer="A-WALL-230MM"),
        BOQItem(item_code="ARC-002", discipline="Architectural",
                description="Interior Wall Plastering (Both Sides, Net of Openings)",
                unit="Sq.m", quantity=round(net_wall_area * 2, 2),
                unit_rate_inr=380.0, source_layer="A-WALL-230MM"),
        BOQItem(item_code="ARC-003", discipline="Architectural",
                description="Vitrified Tile Flooring (600x600mm)",
                unit="Sq.m", quantity=round(floor_area_sqm, 2),
                unit_rate_inr=1250.0, source_layer="A-FLOOR-TILE"),
        BOQItem(item_code="ARC-004", discipline="Architectural",
                description="Flush Door with Frame (900mm x 2100mm)",
                unit="Nos.", quantity=float(door_count),
                unit_rate_inr=14500.0, source_layer="A-DOOR"),
        BOQItem(item_code="MEP-001", discipline="MEP",
                description="600x600mm Recessed LED Panel Light Fixtures",
                unit="Nos.", quantity=float(light_count),
                unit_rate_inr=2100.0, source_layer="E-LIGHT"),
        BOQItem(item_code="MEP-002", discipline="MEP",
                description="CPVC Cold Water Supply Pipeline (25mm dia)",
                unit="Rmt", quantity=round(pipe_length_m, 2),
                unit_rate_inr=450.0, source_layer="M-PIPE-CW"),
    ]


def export_to_excel(items: List[BOQItem], output_path: Path) -> None:
    from openpyxl.styles import Font, PatternFill, Alignment
    output_path.parent.mkdir(parents=True, exist_ok=True)
    df = pd.DataFrame([i.model_dump() for i in items])
    df["total_amount_inr"] = ""

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Structured_BOQ", index=False)
        ws = writer.sheets["Structured_BOQ"]
        n = len(df)
        for r in range(2, n + 2):
            ws[f"I{r}"] = f"=E{r}*F{r}"
            ws[f"I{r}"].number_format = "#,##0.00"
            ws[f"F{r}"].number_format = "#,##0.00"
            ws[f"F{r}"].font = Font(name="Arial", color="0000FF")  # input (rate)
        t = n + 2
        ws[f"H{t}"] = "GRAND TOTAL (INR)"
        ws[f"I{t}"] = f"=SUM(I2:I{t-1})"
        ws[f"I{t}"].number_format = "#,##0.00"
        for c in (ws[f"H{t}"], ws[f"I{t}"]):
            c.font = Font(name="Arial", bold=True)
        for cell in ws[1]:
            cell.font = Font(name="Arial", bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F3864")
            cell.alignment = Alignment(horizontal="center")
        ws[f"A{t+2}"] = ("Notes: quantities extracted from DXF layers; blue = assumed unit rates (INR, "
                         "editable); wall height 3.0 m and door size 0.9x2.1 m are assumptions.")
        for col in ws.columns:
            w = max(len(str(c.value or "")) for c in col[:t])
            ws.column_dimensions[col[0].column_letter].width = max(w + 4, 15)
        for row in ws.iter_rows(min_row=2, max_row=t):
            for c in row:
                if c.font.name != "Arial":
                    c.font = Font(name="Arial", bold=c.font.bold, color=c.font.color)
    print(f"[SUCCESS] BOQ exported to: {output_path}")


if __name__ == "__main__":
    import sys
    src = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("data/sample_floor_plan.dxf")
    items = extract_boq_from_dxf(src)
    for i in items:
        print(i.item_code, i.quantity, i.unit)
    export_to_excel(items, Path("/mnt/user-data/outputs/generated_boq.xlsx"))
