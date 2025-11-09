from pathlib import Path
from typing import List, Optional, Dict, Any
from copy import copy
from datetime import datetime
import tempfile

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Side, Font
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.worksheet.cell_range import CellRange


# === USER CONFIG ===
INPUT_PATH = r"C:\Users\rajta\Desktop\Master's Thesis Materials\Experimental Data\Pure Water Flux Analysis.xlsx"
OUTPUT_SUFFIX = "_with_RcRf.xlsx"
RM_SCALED_FALLBACK = 2.7119  # ×1e11 m^-1

CONSEC_EMPTY_THRESHOLD = 2  # relaxation = two consecutive empties in Qty col
MIN_FILTRATION_POINTS = 8
EPS = 1e-12


def cell_to_float(val) -> Optional[float]:
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if s == "" or s.lower().startswith("relax"):
        return None
    s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return None


def parse_rm_cell(val) -> Optional[float]:
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", ".")
    try:
        return float(s)
    except Exception:
        return None


def is_relaxation_marker(val) -> bool:
    if val is None:
        return False
    try:
        s = str(val).lower()
    except Exception:
        return False
    return "relax" in s


def is_empty_cell(val) -> bool:
    return (val is None) or (isinstance(val, str) and val.strip() == "")


def last_data_row(ws: Worksheet, cols: List[int], start_row: int = 2) -> int:
    last = start_row - 1
    max_row = ws.max_row
    for r in range(start_row, max_row + 1):
        for c in cols:
            v = ws.cell(row=r, column=c).value
            if v not in (None, ""):
                last = r
                break
    if last < start_row:
        last = max_row
    return last


def segment_cycles(ws: Worksheet, qty_col: int, rt_col: int, start_row: int = 2):
    """
    NEW detection rules:
    - Qty column (C for FP1, G for FP2): two consecutive EMPTY cells => relaxation
    - Rt column (J for FP1, K for FP2): two consecutive 'Relaxation' => relaxation
    """
    r = start_row
    last_row = last_data_row(ws, [qty_col, rt_col], start_row=start_row)

    # Move to first filtration row: qty non-empty AND Rt numeric (not 'Relaxation')
    while r <= last_row:
        qty_raw = ws.cell(row=r, column=qty_col).value
        rt_val = ws.cell(row=r, column=rt_col).value
        if (not is_empty_cell(qty_raw)) and not is_relaxation_marker(rt_val) and (cell_to_float(rt_val) is not None):
            break
        r += 1
    if r > last_row:
        return

    while r <= last_row:
        cy_start = r
        last_filtration_row = cy_start
        empty_streak = 0
        in_relax = False
        filt_rows: List[int] = []

        # Filtration block
        while r <= last_row:
            qty_raw = ws.cell(row=r, column=qty_col).value
            rt_val = ws.cell(row=r, column=rt_col).value
            relax_hit = is_relaxation_marker(rt_val)

            if (not is_empty_cell(qty_raw)) and not relax_hit and (cell_to_float(rt_val) is not None):
                last_filtration_row = r
                empty_streak = 0
                filt_rows.append(r)
                r += 1
                continue

            # Potential relaxation
            if is_empty_cell(qty_raw) or relax_hit:
                if is_empty_cell(qty_raw):
                    empty_streak += 1
                if relax_hit:
                    # count as full break (equivalent to two empties)
                    empty_streak = max(empty_streak, CONSEC_EMPTY_THRESHOLD)
                if empty_streak >= CONSEC_EMPTY_THRESHOLD:
                    in_relax = True
                    break
            r += 1

        if not in_relax:
            cy_end = min(last_row, max(r - 1, last_filtration_row))
            yield {"start_row": cy_start, "end_row": cy_end, "filtration_rows": filt_rows}
            break

        relax_last = r
        # Relaxation until next filtration
        while r <= last_row:
            qty_raw = ws.cell(row=r, column=qty_col).value
            rt_val = ws.cell(row=r, column=rt_col).value
            if (not is_empty_cell(qty_raw)) and not is_relaxation_marker(rt_val) and (cell_to_float(rt_val) is not None):
                cy_end = r - 1
                yield {"start_row": cy_start, "end_row": cy_end, "filtration_rows": filt_rows}
                break
            relax_last = r
            r += 1

        if r > last_row:
            cy_end = relax_last
            yield {"start_row": cy_start, "end_row": cy_end, "filtration_rows": filt_rows}
            break


def ranges_overlap(a: CellRange, b: CellRange) -> bool:
    return not (a.max_col < b.min_col or a.min_col > b.max_col or
                a.max_row < b.min_row or a.min_row > b.max_row)

def ranges_equal(a: CellRange, b: CellRange) -> bool:
    return (a.min_col == b.min_col and a.max_col == b.max_col and
            a.min_row == b.min_row and a.max_row == b.max_row)

def unmerge_overlaps(ws: Worksheet, start_row: int, start_col: int, end_row: int, end_col: int):
    target = CellRange(min_col=start_col, min_row=start_row, max_col=end_col, max_row=end_row)
    to_unmerge = []
    for mr in list(ws.merged_cells.ranges):
        if ranges_overlap(mr, target) and not ranges_equal(mr, target):
            to_unmerge.append(mr)
    for mr in to_unmerge:
        ws.unmerge_cells(str(mr))


def safe_copy_style(src_cell, dst_cell):
    try:
        if src_cell.font:        dst_cell.font = copy(src_cell.font)
        if src_cell.alignment:   dst_cell.alignment = copy(src_cell.alignment)
        if src_cell.fill:        dst_cell.fill = copy(src_cell.fill)
        if src_cell.border:      dst_cell.border = copy(src_cell.border)
        if src_cell.number_format:
            dst_cell.number_format = src_cell.number_format
    except Exception:
        dst_cell.font = Font(bold=True)


def ensure_headers_like_rt(ws: Worksheet,
                           rt_col: int,
                           rc_col: int, rf_col: int, rm_col: int,
                           rc_title: str, rf_title: str, rm_title: str,
                           header_row: int = 1):
    rt_header = ws.cell(row=header_row, column=rt_col)
    rc_header = ws.cell(row=header_row, column=rc_col)
    rf_header = ws.cell(row=header_row, column=rf_col)
    rm_header = ws.cell(row=header_row, column=rm_col)

    if not rc_header.value:
        rc_header.value = rc_title
    if not rf_header.value:
        rf_header.value = rf_title
    if not rm_header.value:
        rm_header.value = rm_title

    if rt_header.value is not None:
        safe_copy_style(rt_header, rc_header)
        safe_copy_style(rt_header, rf_header)
        safe_copy_style(rt_header, rm_header)
    else:
        rc_header.font = Font(bold=True)
        rf_header.font = Font(bold=True)
        rm_header.font = Font(bold=True)


def write_merged_value(ws: Worksheet, col: int, r1: int, r2: int, value: Optional[float], number_format: str = "0.00"):
    unmerge_overlaps(ws, r1, col, r2, col)
    target = CellRange(min_col=col, min_row=r1, max_col=col, max_row=r2)
    already_merged = any(ranges_equal(mr, target) for mr in ws.merged_cells.ranges)
    if r2 > r1 and not already_merged:
        ws.merge_cells(start_row=r1, start_column=col, end_row=r2, end_column=col)
    cell = ws.cell(row=r1, column=col)
    cell.value = value if value is not None else None
    cell.number_format = number_format
    cell.alignment = Alignment(horizontal="center", vertical="center")
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for rr in range(r1, r2 + 1):
        ws.cell(row=rr, column=col).border = border


def first_three_min_rt(ws: Worksheet, rows: List[int], rt_col: int) -> Optional[float]:
    vals = []
    for r in rows[:3]:
        v = cell_to_float(ws.cell(row=r, column=rt_col).value)
        if v is not None:
            vals.append(v)
    return min(vals) if vals else None

def last_three_max_rt(ws: Worksheet, rows: List[int], rt_col: int) -> Optional[float]:
    vals = []
    for r in rows[-3:]:
        v = cell_to_float(ws.cell(row=r, column=rt_col).value)
        if v is not None:
            vals.append(v)
    return max(vals) if vals else None


def process_one_pump(ws: Worksheet,
                     flow_col: int, rt_col: int,
                     rc_col: int, rf_col: int, rm_col: int,
                     summaries: List[List[Any]],
                     pump_label: str,
                     rm0: float):
    # Headers
    ensure_headers_like_rt(ws, rt_col, rc_col, rf_col, rm_col,
                           rc_title=f"Rc ({pump_label}) [×1e11 m⁻¹]",
                           rf_title=f"Rf ({pump_label}) [×1e11 m⁻¹]",
                           rm_title=f"Rm_base ({pump_label}) [×1e11 m⁻¹]")

    cycles = list(segment_cycles(ws, flow_col, rt_col, start_row=2))

    # Endpoints per valid cycle
    r_start, r_end, npts = [], [], []
    Rt_i, Rt_f, Rt_i_next = [], [], []
    valid = []
    for idx, c in enumerate(cycles):
        filt = c["filtration_rows"]
        if len(filt) < MIN_FILTRATION_POINTS:
            continue
        valid.append(idx)
        r_start.append(c["start_row"])
        r_end.append(c["end_row"])
        npts.append(len(filt))
        Rt_i.append(first_three_min_rt(ws, filt, rt_col))
        Rt_f.append(last_three_max_rt(ws, filt, rt_col))
    for k in range(len(valid)):
        if k < len(valid) - 1:
            Rt_i_next.append(Rt_i[k+1])
        else:
            Rt_i_next.append(None)

    # Rc provisional
    Rc = []
    for k in range(len(valid)):
        if Rt_f[k] is not None and Rt_i_next[k] is not None:
            Rc.append(Rt_f[k] - Rt_i_next[k])
        else:
            Rc.append(0.0)

    K = len(valid)
    if K == 0:
        return

    # Prepare containers
    Rm = [None] * K
    Rf = [0.0] * K
    back_delta = [0.0] * K  # amount moved back into Rc[k-1] and out of Rf[k-1]

    # Iterate cycles sequentially
    for k in range(K):
        # Base Rm_k = Rm_{k-1} + Rf_{k-1}(final); with Rm_0 = rm0
        if k == 0:
            Rm[k] = rm0
        else:
            Rm[k] = Rm[k-1] + Rf[k-1]

        # Provisional irreversible for this very cycle
        rf_prov = (Rt_f[k] - Rc[k] - Rm[k]) if (Rt_f[k] is not None) else 0.0

        if rf_prov >= -EPS:
            Rf[k] = max(rf_prov, 0.0)
        else:
            # Single-step back-allocation to PREVIOUS cycle ONLY
            if k == 0:
                Rf[k] = 0.0
            else:
                delta = -rf_prov
                back_delta[k-1] += delta
                Rc[k-1] = (Rc[k-1] or 0.0) + delta
                Rf[k-1] = (Rf[k-1] or 0.0) - delta
                # Recompute base for current cycle with updated previous Rf
                Rm[k] = Rm[k-1] + Rf[k-1]
                # Recompute current cycle irreversible (will be zero by construction)
                Rf[k] = max(Rt_f[k] - Rc[k] - Rm[k], 0.0)

        # Summary row
        summaries.append([
            ws.title, pump_label, k+1, r_start[k], r_end[k], npts[k],
            Rt_i[k], Rt_f[k], Rt_i_next[k], Rc[k], Rm[k], Rf[k], back_delta[k-1] if k>0 and back_delta[k-1] else None
        ])

    # Write per-cycle merged values to sheet
    for k in range(K):
        write_merged_value(ws, rc_col, r_start[k], r_end[k], Rc[k], "0.00")
        write_merged_value(ws, rf_col, r_start[k], r_end[k], Rf[k], "0.00")
        # Rm only from cycle 2 onward -> k>=1
        rm_to_write = Rm[k] if k >= 1 else None
        write_merged_value(ws, rm_col, r_start[k], r_end[k], rm_to_write, "0.00")


def process_sheet(ws: Worksheet, summaries_by_sheet: Dict[str, List[List[Any]]]):
    # Virgin Rm now in O2
    rm_val = parse_rm_cell(ws["O2"].value)
    if rm_val is None:
        rm_val = RM_SCALED_FALLBACK

    sheet_summaries: List[List[Any]] = []
    # NEW COLUMN MAP:
    # FP1: Qty C(3), Rt J(10) -> outputs Q(17)=Rc, R(18)=Rf, S(19)=Rm
    process_one_pump(ws, flow_col=3, rt_col=10, rc_col=17, rf_col=18, rm_col=19,
                     summaries=sheet_summaries, pump_label="FP1", rm0=rm_val)
    # FP2: Qty G(7), Rt K(11) -> outputs T(20)=Rc, U(21)=Rf, V(22)=Rm
    process_one_pump(ws, flow_col=7, rt_col=11, rc_col=20, rf_col=21, rm_col=22,
                     summaries=sheet_summaries, pump_label="FP2", rm0=rm_val)

    summaries_by_sheet[ws.title] = sheet_summaries


def safe_save(wb, preferred_path: Path) -> Path:
    try:
        wb.save(preferred_path)
        return preferred_path
    except PermissionError:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        fallback = preferred_path.with_name(f"{preferred_path.stem}_{ts}{preferred_path.suffix}")
        try:
            wb.save(fallback)
            return fallback
        except Exception:
            temp_dir = Path(tempfile.gettempdir())
            temp_path = temp_dir / f"{preferred_path.stem}_{ts}{preferred_path.suffix}"
            wb.save(temp_path)
            return temp_path


def add_summary_sheet(wb, summaries_by_sheet: Dict[str, List[List[Any]]]):
    title = "Summary_Rt_Rc_Rf"
    if title in wb.sheetnames:
        del wb[title]
    ws = wb.create_sheet(title=title)

    headers = ["Sheet", "Pump", "Cycle#", "RowStart", "RowEnd", "FiltrationPts",
               "Rt_i", "Rt_f", "Rt_i_next", "Rc_final", "Rm_used", "Rf_final", "Backalloc_Delta"]
    block_w = len(headers)  # 13
    gap = 1

    thin = Side(style="thin")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    ordered = [sn for sn in wb.sheetnames if sn.lower().startswith("resistance")]
    ordered = [sn for sn in ordered if sn in summaries_by_sheet]

    for idx, sname in enumerate(ordered):
        start_col = 1 + idx * (block_w + gap)
        # headers
        for c_off, h in enumerate(headers):
            cell = ws.cell(row=1, column=start_col + c_off)
            cell.value = h
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border_all
        # data
        rows = summaries_by_sheet[sname]
        for r_off, data in enumerate(rows, start=2):
            for c_off, val in enumerate(data):
                cell = ws.cell(row=r_off, column=start_col + c_off)
                cell.value = val
                cell.border = border_all
        # borders fill
        used_h = 1 + max(1, len(rows))
        for r in range(1, used_h + 1):
            for c_off in range(block_w):
                cell = ws.cell(row=r, column=start_col + c_off)
                if cell.border != border_all:
                    cell.border = border_all


def main():
    src = Path(INPUT_PATH)
    if not src.exists():
        raise FileNotFoundError(f"Source workbook not found: {src}")

    wb = load_workbook(src, data_only=True)
    summaries_by_sheet: Dict[str, List[List[Any]]] = {}

    processed = 0
    for ws in wb.worksheets:
        if ws.title.strip().lower().startswith("resistance"):
            process_sheet(ws, summaries_by_sheet)
            processed += 1

    add_summary_sheet(wb, summaries_by_sheet)
    out_path = safe_save(wb, src.with_name(src.stem + OUTPUT_SUFFIX))
    print(f"Processed {processed} 'Resistance*' sheet(s). Saved to: {out_path}")


# ===============================
# Sync Summary back into Resistance sheets (Q–V NEW)
# ===============================
from openpyxl import load_workbook as _load_workbook
from openpyxl.styles import Alignment as _Alignment, Border as _Border, Side as _Side
from openpyxl.worksheet.cell_range import CellRange as _CellRange

SUMMARY_TITLE = "Summary_Rt_Rc_Rf"
_EXPECTED_HEADERS = ["Sheet","Pump","Cycle#","RowStart","RowEnd","FiltrationPts",
                     "Rt_i","Rt_f","Rt_i_next","Rc_final","Rm_used","Rf_final","Backalloc_Delta"]

# NEW pump -> (Rc_col, Rf_col, Rm_col)
_COL_MAP = {
    "FP1": (17, 18, 19),  # Q, R, S
    "FP2": (20, 21, 22),  # T, U, V
}

def _find_summary_blocks(ws):
    header_row = 1
    max_col = ws.max_column
    starts = []
    c = 1
    while c <= max_col:
        if (ws.cell(row=header_row, column=c).value or "").strip() == "Sheet":
            ok = True
            idx_map = {}
            for i, name in enumerate(_EXPECTED_HEADERS):
                if (ws.cell(row=header_row, column=c+i).value or "").strip() != name:
                    ok = False
                    break
                idx_map[name] = c+i
            if ok:
                starts.append((c, idx_map))
                c += len(_EXPECTED_HEADERS) + 1  # skip gap
                continue
        c += 1
    return starts

def _read_block_rows(ws, header_map):
    rows = []
    r = 2
    while True:
        v_sheet = ws.cell(row=r, column=header_map["Sheet"]).value
        v_pump  = ws.cell(row=r, column=header_map["Pump"]).value
        if (v_sheet in (None,"")) and (v_pump in (None,"")):
            empty_streak = True
            for rr in range(r, r+5):
                if any(ws.cell(row=rr, column=header_map[h]).value not in (None,"") for h in ("Sheet","Pump","Cycle#")):
                    empty_streak = False
                    break
            if empty_streak:
                break
        row = {}
        for name, col in header_map.items():
            row[name] = ws.cell(row=r, column=col).value
        rows.append(row)
        r += 1
        if r > ws.max_row + 1:
            break
    return rows

def _unmerge_overlaps(ws, start_row: int, start_col: int, end_row: int, end_col: int):
    target = _CellRange(min_col=start_col, min_row=start_row, max_col=end_col, max_row=end_row)
    to_unmerge = []
    for mr in list(ws.merged_cells.ranges):
        overlap = not (mr.max_col < target.min_col or mr.min_col > target.max_col or
                       mr.max_row < target.min_row or mr.min_row > target.max_row)
        equal = (mr.min_col == target.min_col and mr.max_col == target.max_col and
                 mr.min_row == target.min_row and mr.max_row == target.max_row)
        if overlap and not equal:
            to_unmerge.append(mr)
    for mr in to_unmerge:
        ws.unmerge_cells(str(mr))

def _to_float(val):
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", ".")
    try:
        return float(s)
    except Exception:
        return None

def sync_summary_back_to_resistance_inplace(out_path: str):
    """Open the workbook at out_path and overwrite Q–V on each Resistance sheet
       so they exactly match Summary_Rt_Rc_Rf."""
    wb = _load_workbook(out_path, data_only=True)
    if SUMMARY_TITLE not in wb.sheetnames:
        raise RuntimeError(f"'{SUMMARY_TITLE}' not found in {out_path}")

    ws_sum = wb[SUMMARY_TITLE]
    blocks = _find_summary_blocks(ws_sum)
    if not blocks:
        raise RuntimeError("No Summary blocks detected — headers may not match expected layout.")

    thin = _Side(style="thin")
    border = _Border(left=thin, right=thin, top=thin, bottom=thin)

    for start_col, hmap in blocks:
        rows = _read_block_rows(ws_sum, hmap)
        for rec in rows:
            sheet_name = rec.get("Sheet")
            pump = rec.get("Pump")
            r1 = rec.get("RowStart")
            r2 = rec.get("RowEnd")
            Rc_val = _to_float(rec.get("Rc_final"))
            Rm_val = _to_float(rec.get("Rm_used"))
            Rf_val = _to_float(rec.get("Rf_final"))
            if not sheet_name or not pump or r1 in (None,"") or r2 in (None,""):
                continue
            if sheet_name not in wb.sheetnames or pump not in _COL_MAP:
                continue
            Rc_col, Rf_col, Rm_col = _COL_MAP[pump]
            ws = wb[sheet_name]
            r1 = int(r1); r2 = int(r2)

            # Rc
            _unmerge_overlaps(ws, r1, Rc_col, r2, Rc_col)
            if r2 > r1:
                ws.merge_cells(start_row=r1, start_column=Rc_col, end_row=r2, end_column=Rc_col)
            c = ws.cell(row=r1, column=Rc_col); c.value = Rc_val; c.number_format = "0.00"
            c.alignment = _Alignment(horizontal="center", vertical="center")
            for rr in range(r1, r2 + 1): ws.cell(row=rr, column=Rc_col).border = border

            # Rf
            _unmerge_overlaps(ws, r1, Rf_col, r2, Rf_col)
            if r2 > r1:
                ws.merge_cells(start_row=r1, start_column=Rf_col, end_row=r2, end_column=Rf_col)
            c = ws.cell(row=r1, column=Rf_col); c.value = Rf_val; c.number_format = "0.00"
            c.alignment = _Alignment(horizontal="center", vertical="center")
            for rr in range(r1, r2 + 1): ws.cell(row=rr, column=Rf_col).border = border

            # Rm
            _unmerge_overlaps(ws, r1, Rm_col, r2, Rm_col)
            if r2 > r1:
                ws.merge_cells(start_row=r1, start_column=Rm_col, end_row=r2, end_column=Rm_col)
            c = ws.cell(row=r1, column=Rm_col); c.value = Rm_val; c.number_format = "0.00"
            c.alignment = _Alignment(horizontal="center", vertical="center")
            for rr in range(r1, r2 + 1): ws.cell(row=rr, column=Rm_col).border = border

    wb.save(out_path)


# ===============================
# Wrapper to run analysis first, then sync
# ===============================
if __name__ == "__main__":
    # Run the original script's main() to produce the workbook with Summary_Rt_Rc_Rf
    main()

    # Compute the output path exactly as main() does
    try:
        src = Path(INPUT_PATH)
        out_path = src.with_name(src.stem + OUTPUT_SUFFIX)
    except Exception:
        src = Path(INPUT_PATH)
        out_path = src.with_name(src.stem + "_with_RcRf.xlsx")

    # Sync Summary back into Resistance sheets IN PLACE to Q–V
    sync_summary_back_to_resistance_inplace(str(out_path))
    print(f"Synchronized Resistance sheets from Summary successfully: {out_path}")
