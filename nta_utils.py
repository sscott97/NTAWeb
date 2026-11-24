import os
import json
import csv
import math
import statistics
import logging
import openpyxl
from openpyxl.styles import Alignment, PatternFill, Font, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl import load_workbook
from io import BytesIO

logger = logging.getLogger("ntaweb")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CONFIG_PATH = os.path.join(BASE_DIR, "config.json")
SETTINGS_PATH = os.path.join(BASE_DIR, "settings.json")

# ── Section / quadrant definitions by assay layout ──────────────────────────
TRIPLICATE_SECTION_DEFS = [
    {"name": "Q1", "pt_cell": "B3", "sid_cell": "B4", "cols": ["B", "C", "D"],
     "nt90_rep_cells": ["B14", "C14", "D14"], "nt50_rep_cells": ["B16", "C16", "D16"],
     "nt90_avg_cell": "C19", "nt50_avg_cell": "C21"},
    {"name": "Q2", "pt_cell": "E3", "sid_cell": "E4", "cols": ["E", "F", "G"],
     "nt90_rep_cells": ["E14", "F14", "G14"], "nt50_rep_cells": ["E16", "F16", "G16"],
     "nt90_avg_cell": "F19", "nt50_avg_cell": "F21"},
    {"name": "Q3", "pt_cell": "H3", "sid_cell": "H4", "cols": ["H", "I", "J"],
     "nt90_rep_cells": ["H14", "I14", "J14"], "nt50_rep_cells": ["H16", "I16", "J16"],
     "nt90_avg_cell": "I19", "nt50_avg_cell": "I21"},
    {"name": "Q4", "pt_cell": "K3", "sid_cell": "K4", "cols": ["K", "L", "M"],
     "nt90_rep_cells": ["K14", "L14", "M14"], "nt50_rep_cells": ["K16", "L16", "M16"],
     "nt90_avg_cell": "L19", "nt50_avg_cell": "L21"},
]

# Duplicate mode: 6 sections of 2 columns each.
# Cell positions assume the duplicate Excel template mirrors the triplicate layout
# but with 2-column sections: labels at the first column of each section pair,
# NT90/NT50 replicates at rows 14/16, averages at the last column of each pair rows 19/21.
DUPLICATE_SECTION_DEFS = [
    {"name": "S1", "pt_cell": "B3", "sid_cell": "B4", "cols": ["B", "C"],
     "nt90_rep_cells": ["B14", "C14"], "nt50_rep_cells": ["B16", "C16"],
     "nt90_avg_cell": "B19", "nt50_avg_cell": "B21"},
    {"name": "S2", "pt_cell": "D3", "sid_cell": "D4", "cols": ["D", "E"],
     "nt90_rep_cells": ["D14", "E14"], "nt50_rep_cells": ["D16", "E16"],
     "nt90_avg_cell": "D19", "nt50_avg_cell": "D21"},
    {"name": "S3", "pt_cell": "F3", "sid_cell": "F4", "cols": ["F", "G"],
     "nt90_rep_cells": ["F14", "G14"], "nt50_rep_cells": ["F16", "G16"],
     "nt90_avg_cell": "F19", "nt50_avg_cell": "F21"},
    {"name": "S4", "pt_cell": "H3", "sid_cell": "H4", "cols": ["H", "I"],
     "nt90_rep_cells": ["H14", "I14"], "nt50_rep_cells": ["H16", "I16"],
     "nt90_avg_cell": "H19", "nt50_avg_cell": "H21"},
    {"name": "S5", "pt_cell": "J3", "sid_cell": "J4", "cols": ["J", "K"],
     "nt90_rep_cells": ["J14", "K14"], "nt50_rep_cells": ["J16", "K16"],
     "nt90_avg_cell": "J19", "nt50_avg_cell": "J21"},
    {"name": "S6", "pt_cell": "L3", "sid_cell": "L4", "cols": ["L", "M"],
     "nt90_rep_cells": ["L14", "M14"], "nt50_rep_cells": ["L16", "M16"],
     "nt90_avg_cell": "L19", "nt50_avg_cell": "L21"},
]


def get_section_defs(assay_mode):
    return DUPLICATE_SECTION_DEFS if assay_mode == "duplicate" else TRIPLICATE_SECTION_DEFS

# In-memory caches to avoid repeated disk reads
_settings_cache: dict | None = None
_template_path_cache: str | None = None

def load_config():
    if os.path.exists(CONFIG_PATH):
        with open(CONFIG_PATH, "r") as f:
            return json.load(f)
    return {}

config = load_config()

def load_csv_blocks(csv_stream):
    blocks = []
    current_block = []
    csv_stream.seek(0)
    reader = csv.reader(line.decode() for line in csv_stream.readlines())
    for row in reader:
        if not any(cell.strip() for cell in row):
            if current_block:
                blocks.append(current_block)
                current_block = []
        else:
            current_block.append(row[:12])
    if current_block:
        blocks.append(current_block)
    return blocks


def detect_csv_mode(csv_stream):
    """
    Examine a CSV to determine whether it looks like Standard or Data Only format.
    Returns 'standard', 'data_only', or 'unknown'.
    Does NOT consume the stream — resets to 0 before returning.
    """
    csv_stream.seek(0)
    raw = csv_stream.read()
    csv_stream.seek(0)

    if isinstance(raw, bytes):
        text = raw.decode("utf-8-sig", errors="replace")
    else:
        text = raw

    lines = text.splitlines()

    # Standard mode signature: look for rows starting with A–H labels
    row_letters_found = set()
    for line in lines:
        cells = [c.strip() for c in line.split(",")]
        if cells and cells[0] in ("A", "B", "C", "D", "E", "F", "G", "H"):
            # Check that subsequent cells are numeric
            numeric_count = 0
            for val in cells[1:13]:
                try:
                    float(val)
                    numeric_count += 1
                except (ValueError, TypeError):
                    pass
            if numeric_count >= 6:
                row_letters_found.add(cells[0])

    has_standard_markers = len(row_letters_found) >= 4  # at least A-D found

    # Data Only signature: look for rows that are pure numeric 12-column blocks
    pure_numeric_rows = 0
    for line in lines:
        cells = [c.strip() for c in line.split(",") if c.strip()]
        if len(cells) >= 12:
            try:
                [float(c) for c in cells[:12]]
                pure_numeric_rows += 1
            except (ValueError, TypeError):
                pass

    if has_standard_markers and pure_numeric_rows < 8:
        return "standard"
    elif pure_numeric_rows >= 8 and not has_standard_markers:
        return "data_only"
    elif has_standard_markers:
        return "standard"
    else:
        return "unknown"


def validate_csv_mode(csv_stream, selected_mode):
    """
    Check whether the selected CSV mode matches what the file actually looks like.
    Returns (ok: bool, detected_mode: str, message: str).
    """
    detected = detect_csv_mode(csv_stream)
    csv_stream.seek(0)

    if detected == "unknown":
        return True, detected, ""  # Can't determine — let it proceed

    if detected == selected_mode:
        return True, detected, ""

    if selected_mode == "standard" and detected == "data_only":
        return False, detected, (
            "This CSV appears to be in Data Only format (raw numeric blocks without "
            "A–H row labels), but you selected Standard mode. Would you like to "
            "switch to Data Only mode?"
        )
    elif selected_mode == "data_only" and detected == "standard":
        return False, detected, (
            "This CSV appears to be in Standard format (with A–H row labels and "
            "machine headers), but you selected Data Only mode. Would you like to "
            "switch to Standard mode?"
        )

    return True, detected, ""


def load_csv_blocks_standard(csv_stream):
    """
    Parse a Standard Mode CSV from the plate reader.

    In Standard Mode the 8×12 data blocks are bounded by row labels A–H
    down the left side and a header row with column numbers 1–12 above.
    This function locates every such block, strips the row letters and
    column header, and returns the same list-of-blocks structure as
    load_csv_blocks() so downstream processing is identical.
    """
    csv_stream.seek(0)
    raw_bytes = csv_stream.read()
    # Handle both bytes and str
    if isinstance(raw_bytes, bytes):
        text = raw_bytes.decode("utf-8-sig")
    else:
        text = raw_bytes

    lines = text.splitlines()

    ROW_LETTERS = [chr(65 + r) for r in range(8)]  # A–H

    blocks = []
    i = 0
    while i < len(lines):
        # Strip trailing commas that the instrument sometimes adds
        line = lines[i].strip().rstrip(",")
        cells = [c.strip() for c in line.split(",")]

        # Detect the start of a block: first cell is 'A' and at least 13
        # fields (letter + 12 data columns)
        if cells and cells[0] == "A" and len(cells) >= 13:
            block = []
            valid = True
            for r in range(8):
                row_idx = i + r
                if row_idx >= len(lines):
                    valid = False
                    break
                row_line = lines[row_idx].strip().rstrip(",")
                row_cells = [c.strip() for c in row_line.split(",")]
                if row_cells[0] != ROW_LETTERS[r]:
                    valid = False
                    break
                # Take columns 1–12 (skip the letter in column 0)
                block.append(row_cells[1:13])

            if valid and len(block) == 8:
                # Validate the block contains actual numeric data, not
                # placeholder dashes or empty cells.  At least one cell
                # in the 8×12 grid must be a valid number.
                has_numeric = False
                for row in block:
                    for val in row:
                        try:
                            float(val)
                            has_numeric = True
                            break
                        except (ValueError, TypeError):
                            pass
                    if has_numeric:
                        break
                if has_numeric:
                    # Require at least 12 numeric values (one full row's worth)
                    # to filter spurious summary/stats blocks the plate reader
                    # appends at the end of the CSV.
                    numeric_count = 0
                    for row in block:
                        for val in row:
                            try:
                                float(val)
                                numeric_count += 1
                            except (ValueError, TypeError):
                                pass
                    if numeric_count >= 12:
                        blocks.append(block)
            i += 8  # skip past this block regardless
        else:
            i += 1

    return blocks


def _apply_quadrant_labels(ws, num_pseudotypes, pt_list, sid_list, sample_index,
                           assay_mode="triplicate"):
    """
    Write pseudotype and sample-ID labels into the plate worksheet header cells.
    Returns the updated sample_index.

    assay_mode='duplicate': 6 sections of 2 cols, only num_pseudotypes=1 supported
                            (6 different samples, same pseudotype).
    assay_mode='triplicate': existing 4-quadrant behaviour unchanged.
    """
    def _consume(idx):
        val = sid_list[idx] if idx < len(sid_list) else ''
        new_idx = idx + 1 if idx < len(sid_list) else idx
        return val, new_idx

    if assay_mode == "duplicate":
        # 6 sections — only 1 pseudotype supported; up to 6 samples per plate
        pt_val = pt_list[0] if pt_list else 'Unlabelled'
        for sec in DUPLICATE_SECTION_DEFS:
            ws[sec["pt_cell"]] = pt_val
            v, sample_index = _consume(sample_index)
            ws[sec["sid_cell"]] = v
        return sample_index

    # ── Triplicate mode (original logic unchanged) ────────────────────────────
    _np_count = 2 if num_pseudotypes == '2alt' else num_pseudotypes
    pt_list = list(pt_list)
    while len(pt_list) < _np_count:
        pt_list.append("Unlabelled")

    if num_pseudotypes == 1:
        val = pt_list[0] if pt_list else ''
        for cell in ['B3', 'E3', 'H3', 'K3']:
            ws[cell] = val
        for cell in ['B4', 'E4', 'H4', 'K4']:
            v, sample_index = _consume(sample_index)
            ws[cell] = v
    elif num_pseudotypes == 2:
        ws['B3'] = pt_list[0] if len(pt_list) > 0 else ''
        ws['E3'] = pt_list[0] if len(pt_list) > 0 else ''
        ws['H3'] = pt_list[1] if len(pt_list) > 1 else ''
        ws['K3'] = pt_list[1] if len(pt_list) > 1 else ''
        val1, sample_index = _consume(sample_index)
        val2, sample_index = _consume(sample_index)
        ws['B4'] = val1; ws['H4'] = val1
        ws['E4'] = val2; ws['K4'] = val2
    elif num_pseudotypes == '2alt':
        ws['B3'] = pt_list[0] if len(pt_list) > 0 else ''
        ws['E3'] = pt_list[1] if len(pt_list) > 1 else ''
        ws['H3'] = pt_list[0] if len(pt_list) > 0 else ''
        ws['K3'] = pt_list[1] if len(pt_list) > 1 else ''
        val1, sample_index = _consume(sample_index)
        val2, sample_index = _consume(sample_index)
        ws['B4'] = val1; ws['E4'] = val1
        ws['H4'] = val2; ws['K4'] = val2
    elif num_pseudotypes == 3:
        ws['B3'] = pt_list[0] if len(pt_list) > 0 else ''
        ws['E3'] = pt_list[1] if len(pt_list) > 1 else ''
        ws['H3'] = pt_list[2] if len(pt_list) > 2 else ''
        ws['K3'] = ''
        val, sample_index = _consume(sample_index)
        ws['B4'] = val; ws['E4'] = val; ws['H4'] = val; ws['K4'] = ''
        for row in range(5, 13):
            for col in ['K', 'L', 'M']:
                ws[f'{col}{row}'] = ''
    elif num_pseudotypes == 4:
        for idx, cell in enumerate(['B3', 'E3', 'H3', 'K3']):
            ws[cell] = pt_list[idx] if idx < len(pt_list) else ''
        val, sample_index = _consume(sample_index)
        for cell in ['B4', 'E4', 'H4', 'K4']:
            ws[cell] = val
    else:
        for cell in ['B3', 'E3', 'H3', 'K3', 'B4', 'E4', 'H4', 'K4']:
            ws[cell] = ''

    return sample_index


def process_csv_to_template(
    csv_path,
    template_path,
    output_path,
    num_pseudotypes,
    pseudotype_texts,
    assay_title_text,
    sample_id_text,
    data_mode="data_only",
    plate_configs=None,
    assay_mode="triplicate",
):
    """
    plate_configs – optional list of per-plate dicts:
        [{"num_pseudotypes": 4, "pseudotypes": ["A","B","C","D"], "sample_ids": ["P1"]}, ...]
    When provided, each plate uses its own config instead of the global values.
    sample_ids within a plate config resets the index for that plate only.
    If a plate config omits sample_ids, the global sample_id_list with a
    continuing counter is used instead.

    assay_mode – 'triplicate' (default) or 'duplicate'. Duplicate mode writes
    labels to 6 two-column sections (S1–S6) instead of 4 three-column quadrants.
    """
    if data_mode == "standard":
        blocks = load_csv_blocks_standard(csv_path)
    else:
        blocks = load_csv_blocks(csv_path)

    logger.info("PLATES   %d plate(s) detected in CSV", len(blocks))

    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Template not found at {template_path}")

    wb = openpyxl.load_workbook(template_path)
    template_sheet = wb.active

    # Global fallback lists (used when plate_configs is None or a plate config
    # does not supply its own sample_ids)
    global_pt_list = [pt.strip() for line in pseudotype_texts.splitlines() for pt in line.split(",") if pt.strip()]
    _np_count = 2 if num_pseudotypes == '2alt' else num_pseudotypes
    while len(global_pt_list) < _np_count:
        global_pt_list.append("Unlabelled")

    global_sid_list = [sid.strip() for line in sample_id_text.splitlines() for sid in line.split(",") if sid.strip()]

    global_sample_index = 0

    for i, block in enumerate(blocks):
        sheet_title = f"Plate{i+1}"
        new_sheet = wb.copy_worksheet(template_sheet)
        new_sheet.title = sheet_title

        for r in range(8):
            for c in range(12):
                cell = new_sheet.cell(row=5 + r, column=2 + c)
                try:
                    val = block[r][c]
                    cell.value = float(val) if val.replace('.', '', 1).isdigit() else val
                except IndexError:
                    cell.value = ""

        ws = new_sheet
        ws['B2'] = assay_title_text

        # Resolve per-plate config
        if plate_configs and i < len(plate_configs):
            pc = plate_configs[i]
            np_val = pc.get('num_pseudotypes', num_pseudotypes)
            if np_val != '2alt':
                try:
                    np_val = int(np_val)
                except (ValueError, TypeError):
                    np_val = num_pseudotypes
            pt_list = [p.strip() for p in pc.get('pseudotypes', global_pt_list)]
            if 'sample_ids' in pc and pc['sample_ids']:
                # Per-plate sample list — reset index to 0 for this plate
                sid_list = [s.strip() for s in pc['sample_ids']]
                local_index = 0
                local_index = _apply_quadrant_labels(ws, np_val, pt_list, sid_list, local_index)
                # global_sample_index unchanged — per-plate IDs don't consume it
            else:
                global_sample_index = _apply_quadrant_labels(ws, np_val, pt_list, global_sid_list, global_sample_index, assay_mode=assay_mode)
        else:
            global_sample_index = _apply_quadrant_labels(ws, num_pseudotypes, global_pt_list, global_sid_list, global_sample_index, assay_mode=assay_mode)

        # Determine how many sections are filled for logging
        _np_used = plate_configs[i].get('num_pseudotypes', num_pseudotypes) if plate_configs and i < len(plate_configs) else num_pseudotypes
        if assay_mode == "duplicate":
            _sections_used = 6
        else:
            _np_count_used = 2 if _np_used == '2alt' else int(_np_used) if str(_np_used).isdigit() else num_pseudotypes
            _sections_used = min(_np_count_used, 4)
        logger.info("  Plate %d  loaded (%d section(s))", i + 1, _sections_used)

    wb.remove(template_sheet)

    if isinstance(output_path, BytesIO):
        wb.save(output_path)
    else:
        wb.save(output_path)

def extract_final_titres_openpyxl(output_path, assay_mode="triplicate"):
    wb = load_workbook(output_path)

    if "Data Summary" in wb.sheetnames:
        wb.remove(wb["Data Summary"])

    summary_ws = wb.create_sheet("Data Summary", 0)

    light_green = PatternFill(start_color="AFE1AF", end_color="AFE1AF", fill_type="solid")
    dark_green  = PatternFill(start_color="89D289", end_color="89D289", fill_type="solid")
    light_blue  = PatternFill(start_color="7CAFB1", end_color="7CAFB1", fill_type="solid")
    dark_blue   = PatternFill(start_color="5F9EA0", end_color="5F9EA0", fill_type="solid")
    bold_font   = Font(bold=True)
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin")
    )

    section_defs = get_section_defs(assay_mode)

    if assay_mode == "duplicate":
        headers = [
            "Plate", "Pseudotype", "Sample ID",
            "NT 90% Replicate 1", "NT 90% Replicate 2", "NT 90%",
            "NT 50% Replicate 1", "NT 50% Replicate 2", "NT 50%",
        ]
        n_cols = 9
        # col index → fill  (1-based, cols 4 onward)
        col_fills = {4: light_blue, 5: light_blue, 6: dark_blue,
                     7: light_green, 8: light_green, 9: dark_green}
    else:
        headers = [
            "Plate", "Pseudotype", "Sample ID",
            "NT 90% Replicate 1", "NT 90% Replicate 2", "NT 90% Replicate 3", "NT 90%",
            "NT 50% Replicate 1", "NT 50% Replicate 2", "NT 50% Replicate 3", "NT 50%",
        ]
        n_cols = 11
        col_fills = {4: light_blue, 5: light_blue, 6: light_blue, 7: dark_blue,
                     8: light_green, 9: light_green, 10: light_green, 11: dark_green}

    summary_ws.append(headers)

    for col in range(1, n_cols + 1):
        cell = summary_ws.cell(row=1, column=col)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.font = bold_font
        cell.border = thin_border
        if col in col_fills:
            cell.fill = col_fills[col]

    for sheet_name in wb.sheetnames:
        if not sheet_name.startswith("Plate"):
            continue

        ws = wb[sheet_name]

        for sec in section_defs:
            pt_val = ws[sec["pt_cell"]].value
            if not pt_val or not str(pt_val).strip():
                continue

            pt_formula  = f'=IF(TRIM({sheet_name}!{sec["pt_cell"]})="", "Unlabelled", {sheet_name}!{sec["pt_cell"]})'
            sid_formula = f'=IF(TRIM({sheet_name}!{sec["sid_cell"]})="", "Unlabelled", {sheet_name}!{sec["sid_cell"]})'
            nt90_reps   = [f"={sheet_name}!{c}" for c in sec["nt90_rep_cells"]]
            nt90_avg    = f"={sheet_name}!{sec['nt90_avg_cell']}"
            nt50_reps   = [f"={sheet_name}!{c}" for c in sec["nt50_rep_cells"]]
            nt50_avg    = f"={sheet_name}!{sec['nt50_avg_cell']}"

            summary_ws.append([sheet_name, pt_formula, sid_formula,
                                *nt90_reps, nt90_avg, *nt50_reps, nt50_avg])

            last_row = summary_ws.max_row
            for col in range(4, n_cols + 1):
                cell = summary_ws.cell(row=last_row, column=col)
                cell.number_format = '0'

    # Colour data rows
    for row in summary_ws.iter_rows(min_row=2, max_row=summary_ws.max_row,
                                     min_col=4, max_col=n_cols):
        for cell in row:
            fill = col_fills.get(cell.column)
            if fill:
                cell.fill = fill

    if isinstance(output_path, BytesIO):
        output_path.seek(0)
        wb.save(output_path)
    else:
        wb.save(output_path)

    add_default_to_final_titres(output_path, assay_mode=assay_mode)


def add_default_to_final_titres(output_path, assay_mode="triplicate"):
    wb = openpyxl.load_workbook(output_path)
    summary = wb["Data Summary"]
    plate1 = wb["Plate1"]

    a5_val = plate1["A5"].value
    a11_val = plate1["A11"].value

    try:
        a5_val = round(float(a5_val))
    except Exception:
        a5_val = ""

    try:
        a11_val = round(float(a11_val))
    except Exception:
        a11_val = ""

    # duplicate: 9 cols (1-3 labels, 4-5 NT90 reps, 6 NT90 avg, 7-8 NT50 reps, 9 NT50 avg)
    # triplicate: 11 cols (1-3 labels, 4-6 NT90 reps, 7 NT90 avg, 8-10 NT50 reps, 11 NT50 avg)
    # Apply boundary substitution to replicate cols only (not the avg col at the end)
    rep_max_col = 8 if assay_mode == "duplicate" else 10
    total_cols  = 9 if assay_mode == "duplicate" else 11

    for row in summary.iter_rows(min_row=2, max_row=summary.max_row, min_col=4, max_col=rep_max_col):
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                continue
            if (cell.value in (None, "")) and a5_val:
                cell.value = f"≤{a5_val}"
            elif isinstance(cell.value, (float, int)) and a11_val and cell.value > a11_val:
                cell.value = f"≥{a11_val}"

    for row in summary.iter_rows(min_row=2, max_row=summary.max_row, min_col=1, max_col=total_cols):
        for cell in row:
            try:
                if isinstance(cell.value, (float, int)):
                    cell.value = int(round(cell.value))
            except Exception:
                pass
            cell.alignment = Alignment(horizontal="center", vertical="center")

    for col in range(1, total_cols + 1):
        summary.column_dimensions[get_column_letter(col)].width = 15

    if isinstance(output_path, BytesIO):
        output_path.seek(0)
        wb.save(output_path)
    else:
        wb.save(output_path)


# ════════════════════════════════════════════════════════════════
# Error Flagging — replicate coefficient of variation (CV) checks
# ════════════════════════════════════════════════════════════════

# Replicates (raw luminescence or titres) whose %CV exceeds this are flagged.
# Also used for NT50 vs IC50 agreement on the Titre Comparison page.
CV_THRESHOLD_PCT = 15.0

# NSC plateau check: dilutions 6 & 7 are flagged when their mean exceeds the
# NSC mean by more than this (log2 scale — 1.0 = 2-fold). Not CV-based.
NSC_PLATEAU_THRESHOLD_LOG2 = 1.0

# Errors sheet: NSC Plateau rows record "<fold><suffix>" in the last column,
# and a sheet with nothing flagged holds one note starting with this prefix.
NSC_FOLD_SUFFIX = "× NSC"
NO_ERRORS_PREFIX = "No errors detected"


def _to_float(value):
    """Return value as a float, or None if it is blank / non-numeric."""
    if value is None or isinstance(value, bool):
        return None
    try:
        num = float(value)
    except (ValueError, TypeError):
        return None
    return None if math.isnan(num) else num


def compute_cv_pct(values):
    """
    Coefficient of variation as a percentage: sample SD (n-1) / mean × 100.
    Non-numeric values are ignored. Returns None when fewer than 2 numeric
    values remain or the mean is not positive.
    """
    nums = [n for n in (_to_float(v) for v in values) if n is not None]
    if len(nums) < 2:
        return None
    mean = sum(nums) / len(nums)
    if mean <= 0:
        return None
    variance = sum((n - mean) ** 2 for n in nums) / (len(nums) - 1)
    return math.sqrt(variance) / mean * 100


def _furthest_from_median(nums):
    """
    Given replicate values (None = not usable), return the indices of the
    replicate(s) furthest from the median. With only 2 usable values neither
    can be singled out, so both are returned.
    """
    valid = [(i, n) for i, n in enumerate(nums) if n is not None]
    if len(valid) < 3:
        return [i for i, _ in valid]
    median = statistics.median(n for _, n in valid)
    max_dev = max(abs(n - median) for _, n in valid)
    return [i for i, n in valid if abs(n - median) == max_dev]


def compute_replicate_titre(lum, dilutions, threshold_pct):
    """
    Titre for one replicate column by linear interpolation, using the same
    formula as the Excel template.

      lum       — 8 luminescence values, rows 5–12 (index 7 = NSC)
      dilutions — 8 dilution values, A5:A12

      target = NSC × (1 - threshold_pct/100)   e.g. NT50 → NSC × 0.5
      first  = first index (0–6), lowest dilution upwards, where lum > target
               (the first crossing; later dips back below target are ignored)
      NT     = (target - lum[first-1]) / (lum[first] - lum[first-1])
               × (dil[first] - dil[first-1]) + dil[first-1]

    Matches the template's P14/P16 cells, which hold first (1-based: the
    last point before the crossing); 0 → ≤A5 and 7 → ≥A11.

    Returns (nt, boundary_flag):
      (value, None)  — valid interpolated titre
      (None, "low")  — lowest dilution is already above target → titre ≤ A5
      (None, "high") — no dilution rises above target → titre ≥ A11
      (None, None)   — could not be calculated
    """
    nsc = lum[7]
    if nsc is None or nsc <= 0:
        return None, None

    target = nsc * ((100 - threshold_pct) / 100)

    # First crossing in rows 5-11 (not NSC); a missing value counts as not
    # above target, matching N() in the template.
    first = next((i for i in range(7) if lum[i] is not None and lum[i] > target), None)

    if first is None:
        return None, "high"
    if first == 0:
        return None, "low"

    y1, y2 = lum[first - 1], lum[first]
    x1, x2 = dilutions[first - 1], dilutions[first]
    if None in (y1, y2, x1, x2) or y2 == y1:
        return None, None

    nt_val = (target - y1) / (y2 - y1) * (x2 - x1) + x1
    return (nt_val if nt_val > 0 else None), None


def flag_triplicate_errors(output_path, assay_mode="triplicate"):
    """
    Scan all Plate sheets for replicate disagreement and create an 'Errors' sheet.
    Works for both triplicate (3-rep) and duplicate (2-rep) assay modes.

    A row is added when the coefficient of variation across replicates exceeds
    CV_THRESHOLD_PCT for:
      • raw luminescence at each dilution (rows 5-12)
      • NT90 / NT50 replicate titres (in-range replicates only)
    plus the NSC plateau check, which stays on a fixed fold threshold.

    Returns the number of errors found.
    """
    wb = openpyxl.load_workbook(output_path)

    if "Errors" in wb.sheetnames:
        wb.remove(wb["Errors"])

    errors_ws = wb.create_sheet("Errors")

    header_font  = Font(bold=True, color="FFFFFF")
    header_fill  = PatternFill(start_color="C0392B", end_color="C0392B", fill_type="solid")
    warn_fill    = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
    nt_fill      = PatternFill(start_color="F5B7B1", end_color="F5B7B1", fill_type="solid")
    plateau_fill = PatternFill(start_color="FCE5CD", end_color="FCE5CD", fill_type="solid")
    center_align = Alignment(horizontal="center", vertical="center")
    thin_border  = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin")
    )

    rep_label = "Duplicate" if assay_mode == "duplicate" else "Triplicate"
    headers = [
        "Error Type", "Plate", "Section", "Pseudotype", "Sample ID",
        "Dilution / Metric", "Rep 1", "Rep 2", "Rep 3",
        "Flagged Replicate(s)", "CV (%)"
    ]
    errors_ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = errors_ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border

    col_widths = [18, 10, 10, 18, 18, 18, 12, 12, 12, 20, 14]
    for i, w in enumerate(col_widths, 1):
        errors_ws.column_dimensions[get_column_letter(i)].width = w

    section_defs = get_section_defs(assay_mode)

    def _dilution_label(val, excel_row):
        num_val = _to_float(val)
        if num_val is None:
            return str(val) if val else f"Row {excel_row}"
        if num_val == 0:
            return "NSC"
        if num_val >= 1000:
            return f"1:{int(num_val):,}"
        if num_val == int(num_val):
            return f"1:{int(num_val)}"
        return str(num_val)

    def _fmt(num):
        return round(num) if num is not None else "—"

    error_count = 0

    def _append_error(error_type, sheet_name, sec_name, pseudotype, sample_id,
                      metric, display_vals, flagged, deviation):
        nonlocal error_count
        display_vals = list(display_vals)
        # Pad to 3 columns (Rep 3 is empty for duplicate)
        while len(display_vals) < 3:
            display_vals.append("")
        errors_ws.append([
            error_type, sheet_name, sec_name, pseudotype, sample_id,
            metric, display_vals[0], display_vals[1], display_vals[2],
            flagged, deviation
        ])
        error_count += 1

    def _rep_names(idxs):
        return ", ".join(f"Rep {i + 1}" for i in idxs)

    for sheet_name in wb.sheetnames:
        if not sheet_name.startswith("Plate"):
            continue

        ws = wb[sheet_name]

        # Dilutions A5:A12 for this plate (index 7 = NSC slot)
        dil_cells = [ws[f"A{row}"].value for row in range(5, 13)]
        dilutions = [_to_float(v) for v in dil_cells]
        dilution_labels = [_dilution_label(v, row) for v, row in zip(dil_cells, range(5, 13))]

        for sec in section_defs:
            pt_val = ws[sec["pt_cell"]].value
            if not pt_val or not str(pt_val).strip():
                continue

            pseudotype = str(pt_val).strip()
            sid_val = ws[sec["sid_cell"]].value
            sample_id = str(sid_val).strip() if sid_val and str(sid_val).strip() else "Unlabelled"

            # lum[col_idx][row_idx] — luminescence per replicate column, rows 5-12
            lum = [[_to_float(ws[f"{col}{row}"].value) for row in range(5, 13)]
                   for col in sec["cols"]]

            # Raw luminescence replicates at each dilution (rows 5-12)
            for row_idx in range(8):
                values = [col_vals[row_idx] for col_vals in lum]
                cv = compute_cv_pct(values)
                if cv is not None and cv > CV_THRESHOLD_PCT:
                    _append_error(f"Raw {rep_label}", sheet_name, sec["name"],
                                  pseudotype, sample_id, dilution_labels[row_idx],
                                  [_fmt(v) for v in values],
                                  _rep_names(_furthest_from_median(values)),
                                  round(cv, 1))

            # NT90 / NT50 replicate titres. Replicates outside the dilution
            # range have no numeric titre, so the CV uses in-range replicates.
            for threshold_pct in (90, 50):
                reps = [compute_replicate_titre(col_vals, dilutions, threshold_pct)
                        for col_vals in lum]
                in_range = [nt if flag is None else None for nt, flag in reps]
                cv = compute_cv_pct(in_range)
                if cv is not None and cv > CV_THRESHOLD_PCT:
                    display_vals = []
                    for nt, flag in reps:
                        if flag == "low" and dilutions[0] is not None:
                            display_vals.append(f"≤{round(dilutions[0])}")
                        elif flag == "high" and dilutions[6] is not None:
                            display_vals.append(f"≥{round(dilutions[6])}")
                        else:
                            display_vals.append(_fmt(nt))
                    _append_error(f"NT{threshold_pct} Replicate", sheet_name, sec["name"],
                                  pseudotype, sample_id, f"NT{threshold_pct}",
                                  display_vals,
                                  _rep_names(_furthest_from_median(in_range)),
                                  round(cv, 1))

            # NSC plateau check — dilutions 6 & 7 (Excel rows 10 & 11) should not
            # significantly exceed the NSC (row 12). Flags the dilution row if its
            # mean across replicates is above the NSC mean by more than the fixed
            # NSC_PLATEAU_THRESHOLD_LOG2 (2-fold).
            nsc_nums = [col_vals[7] for col_vals in lum if col_vals[7] is not None]
            mean_nsc = sum(nsc_nums) / len(nsc_nums) if nsc_nums else None

            if mean_nsc and mean_nsc > 0:
                for row_idx in (5, 6):  # dilutions 6 and 7
                    dil_vals = [col_vals[row_idx] for col_vals in lum]
                    dil_nums = [v for v in dil_vals if v is not None]
                    if not dil_nums:
                        continue
                    mean_dil = sum(dil_nums) / len(dil_nums)
                    if mean_dil <= mean_nsc:
                        continue
                    if math.log2(mean_dil / mean_nsc) <= NSC_PLATEAU_THRESHOLD_LOG2:
                        continue
                    _append_error("NSC Plateau", sheet_name, sec["name"],
                                  pseudotype, sample_id, dilution_labels[row_idx],
                                  [_fmt(v) for v in dil_vals],
                                  f"Mean vs NSC ({round(mean_nsc)})",
                                  f"{mean_dil / mean_nsc:.2f}{NSC_FOLD_SUFFIX}")

    # Style data rows
    for row in errors_ws.iter_rows(min_row=2, max_row=errors_ws.max_row, min_col=1, max_col=len(headers)):
        error_type = row[0].value
        for cell in row:
            cell.alignment = center_align
            cell.border = thin_border
        if error_type and "Raw" in str(error_type):
            row[0].fill = warn_fill
        elif error_type in ("NT90 Replicate", "NT50 Replicate"):
            row[0].fill = nt_fill
        elif error_type == "NSC Plateau":
            row[0].fill = plateau_fill

    if error_count == 0:
        msg = (f"{NO_ERRORS_PREFIX} — all {rep_label.lower()}s within "
               f"{CV_THRESHOLD_PCT:g}% CV and NSC plateau checks passed")
        errors_ws.append([msg])
        errors_ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
        cell = errors_ws.cell(row=2, column=1)
        cell.font = Font(italic=True, color="28A745")
        cell.alignment = Alignment(horizontal="center", vertical="center")

    if isinstance(output_path, BytesIO):
        output_path.seek(0)
        wb.save(output_path)
    else:
        wb.save(output_path)

    return error_count


def is_error_row(first_cell_value):
    """True if an Errors-sheet row holds a flagged error (not blank / the 'no errors' note)."""
    return bool(first_cell_value) and not str(first_cell_value).startswith(NO_ERRORS_PREFIX)


def count_errors_from_workbook(file_bytes):
    """
    Count the number of error rows in the Errors sheet without modifying the file.
    Returns (error_count, has_errors_sheet).
    """
    try:
        wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)
        if "Errors" not in wb.sheetnames:
            return 0, False

        ws = wb["Errors"]
        # Count data rows (skip header row 1)
        error_count = 0
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=1):
            if is_error_row(row[0].value):
                error_count += 1

        return error_count, True
    except Exception:
        return 0, False


_duplicate_template_path_cache: str | None = None


def save_template_path(path, config_file=CONFIG_PATH):
    global _template_path_cache
    config = load_config()
    config["template_path"] = path
    with open(config_file, "w") as f:
        json.dump(config, f, indent=4)
    _template_path_cache = path if os.path.exists(path) else None


def load_template_path(config_file=CONFIG_PATH):
    global _template_path_cache
    if _template_path_cache and os.path.exists(_template_path_cache):
        return _template_path_cache
    config = load_config()
    template_path = config.get("template_path")
    if not template_path or not os.path.exists(template_path):
        raise FileNotFoundError("Saved template path not found or does not exist.")
    _template_path_cache = template_path
    return template_path


def save_duplicate_template_path(path, config_file=CONFIG_PATH):
    global _duplicate_template_path_cache
    config = load_config()
    config["duplicate_template_path"] = path
    with open(config_file, "w") as f:
        json.dump(config, f, indent=4)
    _duplicate_template_path_cache = path if os.path.exists(path) else None


def load_duplicate_template_path(config_file=CONFIG_PATH):
    global _duplicate_template_path_cache
    if _duplicate_template_path_cache and os.path.exists(_duplicate_template_path_cache):
        return _duplicate_template_path_cache
    config = load_config()
    path = config.get("duplicate_template_path")
    if not path or not os.path.exists(path):
        raise FileNotFoundError(
            "No duplicate assay template is configured. "
            "Please upload one in Settings → Templates."
        )
    _duplicate_template_path_cache = path
    return path

DEFAULT_SETTINGS = {
    "timestamp_in_filename": False,
    "error_flagging": False,
    "default_data_mode": "standard",
    "default_num_pseudotypes": 1,
    "default_assay_layout": "triplicate",
    "sigmoid_r2_threshold": 0.5,
    "lod_censor_include": False,
    "custom_templates": {},
    "presets": {
        "default": {
            "Q1": "#ff7e79",
            "Q2": "#ffd479",
            "Q3": "#009193",
            "Q4": "#d783ff",
            "S5": "#6aa84f",
            "S6": "#c27ba0"
        },
    },
    "selected_preset": "default",
    "quadrants": {"Q1": True, "Q2": True, "Q3": True, "Q4": True},
}

OBSOLETE_SETTINGS = ("outlier_threshold_log2", "comparison_disagreement_threshold")


def load_settings():
    global _settings_cache
    if _settings_cache is not None:
        return dict(_settings_cache)
    if os.path.exists(SETTINGS_PATH):
        with open(SETTINGS_PATH, "r") as f:
            settings = json.load(f)
        # Migrate: ensure all default keys are present
        for key, value in DEFAULT_SETTINGS.items():
            if key not in settings:
                settings[key] = value
        # Migrate: drop fold-threshold settings replaced by the fixed 15% CV rule
        for key in OBSOLETE_SETTINGS:
            settings.pop(key, None)
        # Migrate: ensure all presets have S5/S6 keys
        preset_defaults = DEFAULT_SETTINGS["presets"]["default"]
        for preset in settings.get("presets", {}).values():
            for k in ("S5", "S6"):
                if k not in preset:
                    preset[k] = preset_defaults[k]
    else:
        settings = DEFAULT_SETTINGS.copy()
    _settings_cache = settings
    return dict(_settings_cache)

def save_settings(settings):
    global _settings_cache
    with open(SETTINGS_PATH, "w") as f:
        json.dump(settings, f, indent=4)
    _settings_cache = dict(settings)


def generate_sigmoid_csv(excel_path_or_bytes, output_csv_path, assay_mode="triplicate"):
    """
    Generate sigmoidData.csv from processed Excel workbook.
    assay_mode='duplicate' uses 6 two-column sections (S1–S6).
    """
    import tempfile

    if isinstance(excel_path_or_bytes, BytesIO):
        excel_path_or_bytes.seek(0)
        with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
            tmp.write(excel_path_or_bytes.read())
            temp_path = tmp.name
        wb = load_workbook(temp_path)
        os.remove(temp_path)
    else:
        wb = load_workbook(excel_path_or_bytes)

    section_defs = get_section_defs(assay_mode)
    all_rows = []
    debug_info = []
    sample_counter = 1

    for sheet_name in wb.sheetnames:
        if not sheet_name.startswith("Plate"):
            continue

        ws = wb[sheet_name]
        debug_info.append(f"Processing sheet: {sheet_name}")

        dilutions = []
        for row in range(5, 12):
            val = ws[f'A{row}'].value
            try:
                dilutions.append(float(val))
            except (ValueError, TypeError):
                dilutions.append(None)

        dilution_log2 = []
        for d in dilutions:
            if d and d > 0:
                dilution_log2.append(-math.log2(d))
            else:
                dilution_log2.append(None)

        for sec_idx, sec in enumerate(section_defs):
            virus  = ws[sec["pt_cell"]].value
            sample = ws[sec["sid_cell"]].value
            data_cols = sec["cols"]

            virus_empty  = not virus  or not str(virus).strip()
            sample_empty = not sample or not str(sample).strip()
            if virus_empty and sample_empty:
                continue

            nsc_values = []
            for col in data_cols:
                val = ws[f"{col}12"].value
                try:
                    nsc_values.append(float(val))
                except (ValueError, TypeError):
                    pass

            if not nsc_values:
                continue

            nsc_mean = sum(nsc_values) / len(nsc_values)
            if nsc_mean == 0:
                continue

            has_data = False
            for row in range(5, 12):
                for col in data_cols:
                    try:
                        float(ws[f"{col}{row}"].value)
                        has_data = True
                        break
                    except (ValueError, TypeError):
                        pass
                if has_data:
                    break

            if not has_data:
                continue

            virus_str  = str(virus).strip()  if virus  and str(virus).strip()  else 'Unlabelled'
            if not sample or not str(sample).strip():
                sample_str = f'Unlabelled{sample_counter}'
                sample_counter += 1
            else:
                sample_str = str(sample).strip()

            for i, row in enumerate(range(5, 12)):
                rep_values = []
                for col in data_cols:
                    try:
                        rep_values.append(float(ws[f"{col}{row}"].value))
                    except (ValueError, TypeError):
                        rep_values.append(None)

                valid_values = [v for v in rep_values if v is not None]
                if not valid_values:
                    continue

                rep_mean = sum(valid_values) / len(valid_values)
                neutralisation = 100 * (1 - (rep_mean / nsc_mean))

                if dilution_log2[i] is not None:
                    all_rows.append({
                        'Plate':         sheet_name,
                        'Quadrant':      sec["name"],
                        'Virus':         virus_str,
                        'Sample':        sample_str,
                        'Dilution':      dilutions[i],
                        'DilutionLog2':  dilution_log2[i],
                        'Rep1':          rep_values[0] if len(rep_values) > 0 and rep_values[0] is not None else '',
                        'Rep2':          rep_values[1] if len(rep_values) > 1 and rep_values[1] is not None else '',
                        'Rep3':          rep_values[2] if len(rep_values) > 2 and rep_values[2] is not None else '',
                        'Rep_Mean':      round(rep_mean, 4),
                        'NSC_Mean':      round(nsc_mean, 4),
                        'Neutralisation': round(neutralisation, 4),
                    })

    if all_rows:
        fieldnames = ['Plate', 'Quadrant', 'Virus', 'Sample', 'Dilution', 'DilutionLog2',
                      'Rep1', 'Rep2', 'Rep3', 'Rep_Mean', 'NSC_Mean', 'Neutralisation']
        with open(output_csv_path, 'w', newline='') as csvfile:
            writer = csv.DictWriter(csvfile, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(all_rows)
        logger.info("SIGMOID  CSV generated — %d data points", len(all_rows))
    else:
        debug_str = "\n".join(debug_info)
        raise ValueError(f"No valid data found in Plate sheets to generate sigmoid CSV.\n\nDebug info:\n{debug_str}")

    return output_csv_path



def extract_nt50_titres_to_csv(excel_path, output_csv_path):
    """
    Directly reads the source values from Plate sheets (C21, F21, I21, L21)
    and saves them to a CSV so R doesn't have to deal with Excel formulas.
    """
    from openpyxl import load_workbook
    import csv

    wb = load_workbook(excel_path, data_only=True)
    
    nt50_avg_cells = ["C21", "F21", "I21", "L21"]
    pseudotype_cells = ["B3", "E3", "H3", "K3"]
    sample_id_cells = ["B4", "E4", "H4", "K4"]

    data_for_r = []

    for sheet_name in wb.sheetnames:
        if not sheet_name.startswith("Plate"):
            continue
        
        ws = wb[sheet_name]
        
        for i in range(4):
            pt_val = ws[pseudotype_cells[i]].value
            if pt_val and str(pt_val).strip():
                data_for_r.append({
                    'Pseudotype': str(pt_val).strip(),
                    'Sample_ID': str(ws[sample_id_cells[i]].value or "Unlabelled").strip(),
                    'NT50': ws[nt50_avg_cells[i]].value
                })

    with open(output_csv_path, 'w', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=['Pseudotype', 'Sample_ID', 'NT50'])
        writer.writeheader()
        writer.writerows(data_for_r)
    
    return output_csv_path