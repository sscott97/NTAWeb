"""
Fixed Assay (fixed-dilution neutralisation) support.

Takes the same plate-reader CSV as the main NTA app (Standard or Data Only,
auto-detected), splits it into 8x12 plates, and fills one copy of
excel_templates/Fixed_Dilution_Results_Template.xlsx per plate:

    B2:M9   plate layout (sample names, duplicates side by side)
    B11:M18 raw plate-reader values
    V/W/X   Sample / % infection / %neutralisation (template formulas)

A 'Summary' sheet is added that links (live formulas) to V/W/X on every
plate sheet, skipping controls and empty layout positions.
"""
import os
import csv
from io import BytesIO, StringIO
from copy import copy

from openpyxl import load_workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from nta_utils import detect_csv_mode, load_csv_blocks_standard

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FIXED_TEMPLATE_PATH = os.path.join(
    BASE_DIR, "excel_templates", "Fixed_Dilution_Results_Template.xlsx"
)

# Template geometry
LAYOUT_TOP = 2          # B2:M9
DATA_TOP = 11           # B11:M18
FIRST_COL = 2           # column B
RESULT_TOP = 2          # V2:X49
PAIR_FIRST_COLS = ["B", "D", "F", "H", "J", "L"]   # sample name column of each duplicate pair
PCT_COLS = ["O", "P", "Q", "R", "S", "T"]          # % infection block O20:T27
PCT_TOP = 20

DEFAULT_CONTROLS = ["NSC", "-ve", "+ve"]


# ── CSV parsing ───────────────────────────────────────────────────────────────
def _to_number(v):
    if v is None:
        return None
    s = str(v).strip()
    if s == "":
        return None
    try:
        f = float(s)
        return int(f) if f.is_integer() else f
    except ValueError:
        return s


def _count_numeric(block):
    n = 0
    for row in block:
        for v in row:
            try:
                float(str(v).strip())
                n += 1
            except (ValueError, TypeError):
                pass
    return n


def _data_only_blocks(text):
    """Split a Data Only CSV into 8x12 blocks. Any run of consecutive rows
    that each hold >= 12 mostly-numeric cells is chopped into 8-row plates."""
    rows = list(csv.reader(StringIO(text)))
    blocks, run = [], []

    def flush():
        for k in range(0, len(run) - len(run) % 8, 8):
            blocks.append(run[k:k + 8])
        run.clear()

    for row in rows:
        cells = [c.strip() for c in row]
        nums = [c for c in cells if c != ""]
        numeric = 0
        for c in nums[:12]:
            try:
                float(c)
                numeric += 1
            except ValueError:
                pass
        # A data row: 12+ filled cells, mostly numeric (tolerates the odd
        # 'OVRFLW' or similar text flag from the reader)
        if len(nums) >= 12 and numeric >= 6:
            run.append(nums[:12])
        else:
            flush()
    flush()
    return blocks


def parse_plate_csv(raw_bytes):
    """Return (mode, [8x12 grid, ...]). mode is 'standard' or 'data_only'."""
    stream = BytesIO(raw_bytes)
    mode = detect_csv_mode(stream)
    text = raw_bytes.decode("utf-8-sig", errors="replace")

    if mode == "standard":
        blocks = load_csv_blocks_standard(BytesIO(raw_bytes))
    else:
        blocks = _data_only_blocks(text)
        if blocks:
            mode = "data_only"
        else:
            # Fall back to standard parsing in case detection was unsure
            blocks = load_csv_blocks_standard(BytesIO(raw_bytes))
            mode = "standard" if blocks else mode

    grids = []
    for b in blocks:
        if len(b) != 8 or _count_numeric(b) < 12:
            continue
        grid = []
        for r in range(8):
            row = list(b[r][:12]) + [""] * (12 - len(b[r][:12]))
            grid.append([_to_number(v) for v in row])
        grids.append(grid)

    if not grids:
        raise ValueError(
            "No 8x12 plate blocks were found in this file. Expected either "
            "Standard format (A-H row labels) or Data Only format (raw 8x12 numbers)."
        )
    return mode, grids


# ── Workbook building ─────────────────────────────────────────────────────────
def _clean(v):
    if v is None:
        return None
    s = str(v).strip()
    return s if s else None


def _safe_sheet_name(name, used):
    bad = '[]:*?/\\'
    # Excel also rejects names that start or end with an apostrophe
    base = "".join(c for c in (name or "") if c not in bad).strip().strip("'").strip()[:31] or "Plate"
    candidate, k = base, 2
    while candidate.lower() in used or candidate.lower() == "summary":
        suffix = f" ({k})"
        candidate = base[:31 - len(suffix)] + suffix
        k += 1
    used.add(candidate.lower())
    return candidate


def _rewrite_result_formulas(ws):
    """Replace the template's spilled/array formulas in V2:X49 with plain
    per-cell formulas (identical results, robust after sheet copying)."""
    for g in range(6):
        for i in range(8):
            r = RESULT_TOP + g * 8 + i
            ws[f"V{r}"].value = f"={PAIR_FIRST_COLS[g]}{LAYOUT_TOP + i}"
            ws[f"W{r}"].value = f"={PCT_COLS[g]}{PCT_TOP + i}"
            ws[f"X{r}"].value = f"=100-W{r}"


def _fill_plate(ws, layout, data):
    for r in range(8):
        for c in range(12):
            lv = layout[r][c] if layout and r < len(layout) and c < len(layout[r]) else None
            dv = data[r][c] if data and r < len(data) and c < len(data[r]) else None
            ws.cell(row=LAYOUT_TOP + r, column=FIRST_COL + c).value = _clean(lv)
            ws.cell(row=DATA_TOP + r, column=FIRST_COL + c).value = _to_number(dv)
    _rewrite_result_formulas(ws)


def _quote(name):
    return "'" + name.replace("'", "''") + "'"


def build_fixed_workbook(plates, controls=None, control_count=None):
    """
    plates: [{"name": str, "layout": 8x12, "data": 8x12, "pseudotype": str|None}, ...]
            One entry per output sheet. With pseudotypes, the page sends one
            entry per plate x pseudotype (e.g. "P1 A", "P1 B", ...), each
            sharing that plate's layout.
    controls: control names, excluded from the Summary sheet wherever they
              appear (case-insensitive).
    control_count: number of leading pair positions (A1+A2, B1+B2, ...) that
              hold controls; always excluded from the Summary sheet.
    """
    if not plates:
        raise ValueError("No plates to write.")
    if not os.path.exists(FIXED_TEMPLATE_PATH):
        raise FileNotFoundError(f"Template not found at {FIXED_TEMPLATE_PATH}")

    controls = [str(c).strip() for c in (controls or DEFAULT_CONTROLS) if c and str(c).strip()]
    try:
        control_count = int(control_count) if control_count is not None else len(controls)
    except (TypeError, ValueError):
        control_count = len(controls)
    control_count = max(0, min(48, control_count))
    controls = {c.lower() for c in controls}

    wb = load_workbook(FIXED_TEMPLATE_PATH)
    tmpl = wb.worksheets[0]
    header_cell = tmpl["V1"]

    used, sheets = set(), []
    for idx, p in enumerate(plates):
        ws = wb.copy_worksheet(tmpl)
        ws.title = _safe_sheet_name(p.get("name") or f"Plate {idx + 1}", used)
        ws.sheet_view.zoomScale = tmpl.sheet_view.zoomScale
        ws.freeze_panes = None
        _fill_plate(ws, p.get("layout"), p.get("data"))
        sheets.append((ws, p.get("layout") or [], _clean(p.get("pseudotype"))))
    wb.remove(tmpl)

    # ── Summary sheet ──
    # A Pseudotype column is added when any sheet belongs to a pseudotype
    # (each plate layout duplicated once per pseudotype).
    has_pt = any(pt for _, _, pt in sheets)
    ss = wb.create_sheet("Summary", 0)
    headers = ["Plate"] + (["Pseudotype"] if has_pt else []) + ["Sample", "% infection", "%neutralisation"]
    widths = (14,) + ((12,) if has_pt else ()) + (22, 14, 17)
    off = 1 if has_pt else 0
    for c, h in enumerate(headers, start=1):
        cell = ss.cell(row=1, column=c, value=h)
        cell.font = copy(header_cell.font)
        cell.border = copy(header_cell.border)
        cell.fill = copy(header_cell.fill)
        cell.alignment = Alignment(horizontal="center")

    out_r = 2
    for ws, layout, pt in sheets:
        q = _quote(ws.title)
        for g in range(6):
            for i in range(8):
                try:
                    name = _clean(layout[i][g * 2])
                except (IndexError, TypeError):
                    name = None
                if g * 8 + i < control_count:
                    continue
                if not name or name.lower() in controls:
                    continue
                src = RESULT_TOP + g * 8 + i
                ss.cell(row=out_r, column=1, value=ws.title)
                if has_pt:
                    ss.cell(row=out_r, column=2, value=pt)
                ss.cell(row=out_r, column=2 + off, value=f"={q}!V{src}")
                ss.cell(row=out_r, column=3 + off, value=f"={q}!W{src}").number_format = "0.00"
                ss.cell(row=out_r, column=4 + off, value=f"={q}!X{src}").number_format = "0.00"
                out_r += 1

    for c, w in enumerate(widths, start=1):
        ss.column_dimensions[get_column_letter(c)].width = w
    ss.freeze_panes = "A2"
    if out_r > 2:
        ss.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{out_r - 1}"

    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = False
    ss.sheet_view.tabSelected = True
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    return wb, out_r - 2
