from pathlib import Path
from typing import Dict, List, Any, Optional, Tuple
import re
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.chart import ScatterChart, Reference, Series
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import SeriesLabel
from openpyxl.chart.legend import Legend, LegendEntry
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties

# --- CONFIG ---
INPUT_PATH = r"C:\Users\rajta\Desktop\Master's Thesis Materials\Experimental Data\Pure Water Flux Analysis_with_RcRf.xlsx"
OUTPUT_SUFFIX = "_graphs.xlsx"
SUMMARY_TITLE = "Summary_Rt_Rc_Rf"
TIME_PER_POINT_MIN = 2  # minutes per data point
MIN_TO_HOUR = 1.0 / 60.0

EXPECTED_HEADERS = ["Sheet", "Pump", "Cycle#", "RowStart", "RowEnd", "FiltrationPts",
                    "Rt_i", "Rt_f", "Rt_i_next", "Rc_final", "Rm_used", "Rf_final", "Backalloc_Delta"]


# ---------------------- helpers ----------------------

def to_float(val: Any) -> Optional[float]:
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", ".")
    try:
        return float(s)
    except Exception:
        return None


def find_summary_blocks(ws):
    """Find all horizontal 'Summary' tables and return list of (start_col, header_map)."""
    header_row = 1
    max_col = ws.max_column
    starts = []
    c = 1
    while c <= max_col:
        if (ws.cell(row=header_row, column=c).value or "").strip() == "Sheet":
            ok = True
            idx_map = {}
            for i, name in enumerate(EXPECTED_HEADERS):
                if (ws.cell(row=header_row, column=c + i).value or "").strip() != name:
                    ok = False
                    break
                idx_map[name] = c + i
            if ok:
                starts.append((c, idx_map))
                c += len(EXPECTED_HEADERS) + 1  # skip gap
                continue
        c += 1
    return starts


def read_block_rows(ws, header_map):
    """Read all rows from a single horizontal 'Summary' block."""
    rows = []
    r = 2
    while True:
        v_sheet = ws.cell(row=r, column=header_map["Sheet"]).value
        v_pump = ws.cell(row=r, column=header_map["Pump"]).value
        if (v_sheet in (None, "")) and (v_pump in (None, "")):
            empty_streak = True
            for rr in range(r, r + 5):
                if any(ws.cell(row=rr, column=header_map[h]).value not in (None, "") for h in
                       ("Sheet", "Pump", "Cycle#")):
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


def strip_resistance_prefix(name: str) -> str:
    cleaned = re.sub(r'^\s*resistance[\s\-\:_]*', '', name or '', flags=re.I).strip()
    return cleaned.replace('.', ':')


def short_ratio(label_txt: str) -> str:
    """
    From 'Air cycling 1:6' or 'Air cycling 1.6' -> '1:6'.
    If no ratio found, fall back to original cleaned name.
    """
    s = (label_txt or "").strip()
    s = s.replace('.', ':')
    m = re.search(r'(\d+\s*:\s*\d+)', s)
    return m.group(1).replace(' ', '') if m else s


def extract_series(rows, pump: str, field: str, clamp_nonneg: bool = True):
    vals = []
    for row in rows:
        if (str(row.get("Pump") or "")).strip() != pump:
            continue
        v = to_float(row.get(field))
        if clamp_nonneg and v is not None and v < 0:
            v = 0.0
        vals.append(v)
    return vals


def build_time_vector_hours(rows, pump: str):
    t = []
    acc_min = 0.0
    for row in rows:
        if (str(row.get("Pump") or "")).strip() != pump:
            continue
        pts = to_float(row.get("FiltrationPts")) or 0.0
        acc_min += pts * TIME_PER_POINT_MIN
        t.append(acc_min * MIN_TO_HOUR)
    return t


def set_tight_x_bounds(chart: ScatterChart, xref: Reference, ws):
    last_x = ws.cell(row=xref.max_row, column=xref.min_col).value
    try:
        last_x = float(last_x) if last_x is not None else 0.0
    except Exception:
        last_x = 0.0
    chart.x_axis.scaling.min = 0
    chart.x_axis.scaling.max = last_x


def build_trend_arrays(ws_sum, blocks, pump: str):
    """
    Stitch time and resistance arrays across all horizontal summary blocks for a given pump.
    Returns (t_hours, rt, rm, rc, rf, segments_for_labels).
    """
    t_hours = []
    rt = []
    rm = []
    rc = []
    rf = []
    segments: List[Tuple[float, float, str]] = []
    acc_min = 0.0

    for start_col, hmap in blocks:
        rows = read_block_rows(ws_sum, hmap)
        sheet_label = ""
        for r in rows:
            sname = r.get("Sheet")
            if sname:
                sheet_label = strip_resistance_prefix(str(sname))
                break

        skipped_first_rm = False
        skipped_first_rf = False
        x_start = acc_min * MIN_TO_HOUR
        added_any = False

        for row in rows:
            if (str(row.get("Pump") or "")).strip() != pump:
                continue

            pts = to_float(row.get("FiltrationPts")) or 0.0
            acc_min += pts * TIME_PER_POINT_MIN
            t_hours.append(acc_min * MIN_TO_HOUR)

            rt_val = to_float(row.get("Rt_f"))
            rm_val = to_float(row.get("Rm_used"))
            rc_val = to_float(row.get("Rc_final"))
            rf_val = to_float(row.get("Rf_final"))

            if rt_val is not None and rt_val < 0: rt_val = 0.0
            if rm_val is not None and rm_val < 0: rm_val = 0.0
            if rc_val is not None and rc_val < 0: rc_val = 0.0
            if rf_val is not None and rf_val < 0: rf_val = 0.0

            if not skipped_first_rm:
                rm_val = None
                skipped_first_rm = True
            if not skipped_first_rf:
                rf_val = None
                skipped_first_rf = True

            rt.append(rt_val)
            rm.append(rm_val)
            rc.append(rc_val)
            rf.append(rf_val)
            added_any = True

        if added_any:
            x_end = acc_min * MIN_TO_HOUR
            segments.append((x_start, x_end, sheet_label))

    return t_hours, rt, rm, rc, rf, segments


# ---------------- chart builders ----------------

def add_combo_chart_with_table(
        ws, *, sheet_label_full: str, start_col: int, start_row: int,
        time_vals, rt_vals, rm_vals, rc_vals, rf_vals,
        fp_label: str, chart_anchor: str, trend_mode: bool = False,
        label_points: Optional[List[Tuple[float, float, str]]] = None
):
    """
    Writes the data table (Time, Rt, Rm, Rc, Rf) and inserts ONE combo scatter chart
    with primary (Rt, Rirr) and secondary (Rc, Rf) axes. No intermediate charts are left.
    """
    headers = ["Time_hr", "Rt_f", "Rm_used", "Rc_final", "Rf_final"]
    for i, h in enumerate(headers):
        cell = ws.cell(row=start_row, column=start_col + i)
        cell.value = h
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    # drop first point to avoid Rm/Rf first-point artifacts
    time_vals = time_vals[1:]
    rt_vals = rt_vals[1:]
    rm_vals = rm_vals[1:]
    rc_vals = rc_vals[1:]
    rf_vals = rf_vals[1:]

    n = min(len(time_vals), len(rt_vals), len(rm_vals), len(rc_vals), len(rf_vals))
    if n <= 0:
        return

    def nz(v):
        return None if v is None else (v if v >= 0 else 0.0)

    for i in range(n):
        ws.cell(row=start_row + 1 + i, column=start_col + 0).value = time_vals[i]
        ws.cell(row=start_row + 1 + i, column=start_col + 1).value = nz(rt_vals[i])
        ws.cell(row=start_row + 1 + i, column=start_col + 2).value = nz(rm_vals[i])
        ws.cell(row=start_row + 1 + i, column=start_col + 3).value = nz(rc_vals[i])
        ws.cell(row=start_row + 1 + i, column=start_col + 4).value = nz(rf_vals[i])

    min_row = start_row
    max_row = start_row + n
    data_first_row = start_row + 1

    sheet_label = strip_resistance_prefix(sheet_label_full)
    chart_title = (
        f"Resistance development trend for {fp_label}" if trend_mode
        else f"Resistance development with time for {sheet_label} - {fp_label}"
    )

    # --- Primary chart (Rt, Rirr) ---
    chart = ScatterChart()
    chart.title = chart_title
    chart.x_axis.title = "Time [h]"
    chart.y_axis.title = "Rt, Rirr [×1e11 m⁻¹]"
    chart.x_axis.tickLblPos = "low"
    chart.x_axis.number_format = "0"
    chart.x_axis.majorGridlines = None
    chart.y_axis.majorGridlines = None
    chart.scatterStyle = "line"  # straight lines, no markers

    xref = Reference(ws, min_col=start_col + 0, min_row=data_first_row, max_row=max_row)
    y_rt = Reference(ws, min_col=start_col + 1, min_row=data_first_row, max_row=max_row)
    y_rm = Reference(ws, min_col=start_col + 2, min_row=data_first_row, max_row=max_row)

    s_rt = Series(y_rt, xvalues=xref, title="Rt")
    s_rm = Series(y_rm, xvalues=xref, title="Rirr")
    chart.series.append(s_rt)
    chart.series.append(s_rm)

    # --- Secondary axis chart (Rc, Rf) to be combined ---
    chart2 = ScatterChart()
    chart2.y_axis.title = "Rc, Rf [×1e11 m⁻¹]"
    chart2.y_axis.axId = 200
    chart2.y_axis.crosses = "max"
    chart2.y_axis.majorGridlines = ChartLines()
    chart2.y_axis.scaling.min = -0.2
    chart2.x_axis.tickLblPos = "low"
    chart2.x_axis.number_format = "0"
    chart2.x_axis.majorGridlines = None
    chart2.legend = None
    chart2.scatterStyle = "line"

    y_rc = Reference(ws, min_col=start_col + 3, min_row=data_first_row, max_row=max_row)
    y_rf = Reference(ws, min_col=start_col + 4, min_row=data_first_row, max_row=max_row)
    s_rc = Series(y_rc, xvalues=xref, title="Rc")
    s_rf = Series(y_rf, xvalues=xref, title="Rf")
    chart2.series.append(s_rc)
    chart2.series.append(s_rf)

    # Optional ratio labels along secondary axis
    label_series_count = 0
    guideline_series_count = 0
    if trend_mode and label_points:
        sec_vals = [v for v in rc_vals if v is not None] + [v for v in rf_vals if v is not None]
        if sec_vals:
            y2_min = min(sec_vals)
            y2_max = max(sec_vals)
            y2_lab = (y2_min + (y2_max - y2_min) * 0.97) if (y2_max is not None and y2_min is not None) else y2_max
        else:
            # sensible fallbacks if secondary values are empty
            y2_min, y2_max, y2_lab = 0.0, 1.0, 0.95
        # Force the secondary axis to these bounds so guideline lines span the full plot height
        chart2.y_axis.scaling.min = y2_min
        chart2.y_axis.scaling.max = y2_max

        # --- Label helpers ---
        helper_start_r = max_row + 2
        ws.cell(row=helper_start_r, column=start_col + 6, value="X_lab").font = Font(bold=True)
        ws.cell(row=helper_start_r, column=start_col + 7, value="Y2_lab").font = Font(bold=True)

        for i, (x0, x1, raw_label) in enumerate(label_points):
            x_mid = x0 + (x1 - x0) * 0.5
            label_txt = short_ratio(raw_label)

            rr = helper_start_r + 1 + i
            ws.cell(row=rr, column=start_col + 6, value=x_mid)
            ws.cell(row=rr, column=start_col + 7, value=y2_lab)

            x_ref = Reference(ws, min_col=start_col + 6, min_row=rr, max_row=rr)
            y_ref = Reference(ws, min_col=start_col + 7, min_row=rr, max_row=rr)
            s_lab = Series(y_ref, xvalues=x_ref)
            s_lab.title = SeriesLabel();
            s_lab.title.v = label_txt
            s_lab.dLbls = DataLabelList()
            s_lab.dLbls.showLegendKey = False
            s_lab.dLbls.showVal = False
            s_lab.dLbls.showSerName = True
            chart2.series.append(s_lab)
            label_series_count += 1

        # --- Grey vertical guidelines at segment boundaries ---
        # boundaries are the end of each segment (except the last)
        boundaries = [x1 for (_, x1, _) in label_points[:-1]] if len(label_points) > 1 else []
        if boundaries:
            guide_col_x = start_col + 9  # separate helper columns for guidelines
            guide_col_y = start_col + 10
            ws.cell(row=helper_start_r, column=guide_col_x, value="X_guid").font = Font(bold=True)
            ws.cell(row=helper_start_r, column=guide_col_y, value="Y2_guid").font = Font(bold=True)

            rr = helper_start_r + 1 + len(label_points)  # start after label helper rows
            for xb in boundaries:
                # write two rows to draw a vertical line from y2_min to y2_max at x = xb
                ws.cell(row=rr, column=guide_col_x, value=xb)
                ws.cell(row=rr, column=guide_col_y, value=y2_min)
                ws.cell(row=rr + 1, column=guide_col_x, value=xb)
                ws.cell(row=rr + 1, column=guide_col_y, value=y2_max)

                x_ref_g = Reference(ws, min_col=guide_col_x, min_row=rr, max_row=rr + 1)
                y_ref_g = Reference(ws, min_col=guide_col_y, min_row=rr, max_row=rr + 1)
                s_guid = Series(y_ref_g, xvalues=x_ref_g)
                # simple grey line; hide from legend
                try:
                    s_guid.graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill="B3B3B3", w=12700))
                except Exception:
                    # Fallback for environments without GraphicalProperties
                    pass
                chart2.series.append(s_guid)
                guideline_series_count += 1
                rr += 2  # advance for next guideline pair

    # Combine primary + secondary into ONE visible chart
    chart += chart2

    # Robust legend pruning: keep only first 4 (Rt, Rirr, Rc, Rf)
    try:
        total_series = len(chart.series)
        lg = Legend()
        lg.legendEntry = [LegendEntry(idx=i, delete=True) for i in range(4, total_series)]
        chart.legend = lg
    except Exception:
        pass

    set_tight_x_bounds(chart, xref, ws)
    set_tight_x_bounds(chart2, xref, ws)

    ws.add_chart(chart, chart_anchor)


# ---------------- workbook build ----------------

def add_single_sheet_graphs(wb_out, rows, rsheet_name: str):
    """Per-resistance-sheet graphs for FP1 and FP2 (each as one combo chart)."""
    out_name = f"Graphs - {rsheet_name}"
    out_name = re.sub(r'[:\\/?*\[\]]', '-', out_name).strip()
    if len(out_name) > 31: out_name = out_name[:31]
    base = out_name;
    i = 2
    while out_name in wb_out.sheetnames:
        suf = f" ({i})"
        out_name = (base[:31 - len(suf)] + suf) if len(base) + len(suf) > 31 else base + suf
        i += 1

    ws_out = wb_out.create_sheet(out_name)
    ws_out["A1"].value = f"Graphs for {rsheet_name}"
    ws_out["A1"].font = Font(bold=True)

    # FP1
    t1 = build_time_vector_hours(rows, "FP1")
    rt1 = extract_series(rows, "FP1", "Rt_f", clamp_nonneg=True)
    rm1 = extract_series(rows, "FP1", "Rm_used", clamp_nonneg=True)
    rc1 = extract_series(rows, "FP1", "Rc_final", clamp_nonneg=True)
    rf1 = extract_series(rows, "FP1", "Rf_final", clamp_nonneg=True)
    add_combo_chart_with_table(ws_out, sheet_label_full=rsheet_name, start_col=1, start_row=3,
                               time_vals=t1, rt_vals=rt1, rm_vals=rm1, rc_vals=rc1, rf_vals=rf1,
                               fp_label="FP1", chart_anchor="N3")

    # FP2
    t2 = build_time_vector_hours(rows, "FP2")
    rt2 = extract_series(rows, "FP2", "Rt_f", clamp_nonneg=True)
    rm2 = extract_series(rows, "FP2", "Rm_used", clamp_nonneg=True)
    rc2 = extract_series(rows, "FP2", "Rc_final", clamp_nonneg=True)
    rf2 = extract_series(rows, "FP2", "Rf_final", clamp_nonneg=True)
    add_combo_chart_with_table(ws_out, sheet_label_full=rsheet_name, start_col=8, start_row=3,
                               time_vals=t2, rt_vals=rt2, rm_vals=rm2, rc_vals=rc2, rf_vals=rf2,
                               fp_label="FP2", chart_anchor="V3")


def add_trend_sheet(wb_out, ws_sum, blocks):
    """Add 'trend_Rt_Rm_Rc_Rf' sheet with one combo chart per FP (no temporary charts)."""
    trend_name = "trend_Rt_Rm_Rc_Rf"
    if trend_name in wb_out.sheetnames:
        del wb_out[trend_name]
    ws_out = wb_out.create_sheet(trend_name)
    ws_out[
        "A1"].value = "Stitched trend of Rt (Rt_f), Rirr (Rm_used) on primary and Rc/Rf on secondary across all Resistance sheets"
    ws_out["A1"].font = Font(bold=True)

    # FP1 trend
    t1, rt1, rm1, rc1, rf1, seg1 = build_trend_arrays(ws_sum, blocks, pump="FP1")
    add_combo_chart_with_table(ws_out, sheet_label_full="Trend", start_col=1, start_row=3,
                               time_vals=t1, rt_vals=rt1, rm_vals=rm1, rc_vals=rc1, rf_vals=rf1,
                               fp_label="FP1", chart_anchor="N3", trend_mode=True,
                               label_points=seg1)

    # FP2 trend
    t2, rt2, rm2, rc2, rf2, seg2 = build_trend_arrays(ws_sum, blocks, pump="FP2")
    add_combo_chart_with_table(ws_out, sheet_label_full="Trend", start_col=8, start_row=3,
                               time_vals=t2, rt_vals=rt2, rm_vals=rm2, rc_vals=rc2, rf_vals=rf2,
                               fp_label="FP2", chart_anchor="V3", trend_mode=True,
                               label_points=seg2)


def main():
    src = Path(INPUT_PATH)
    if not src.exists():
        raise FileNotFoundError(f"Input workbook not found: {src}")

    wb_src = load_workbook(src, data_only=True)
    if SUMMARY_TITLE not in wb_src.sheetnames:
        raise RuntimeError(f"'{SUMMARY_TITLE}' not found. Run your analysis script first.")

    ws_sum = wb_src[SUMMARY_TITLE]
    blocks = find_summary_blocks(ws_sum)
    if not blocks:
        raise RuntimeError("No summary blocks detected (headers might not match).")

    wb_out = Workbook()
    wb_out.remove(wb_out.active)

    # Per-resistance-sheet pages
    for start_col, hmap in blocks:
        rows = read_block_rows(ws_sum, hmap)
        if not rows:
            continue
        rsheet = None
        for r in rows:
            if r.get("Sheet"):
                rsheet = str(r["Sheet"]).strip()
                break
        if not rsheet:
            continue
        add_single_sheet_graphs(wb_out, rows, rsheet)

    # Stitched trend page
    add_trend_sheet(wb_out, ws_sum, blocks)

    out_path = src.with_name(src.stem + OUTPUT_SUFFIX)
    wb_out.save(out_path)
    print(f"Graphs workbook saved: {out_path}")


if __name__ == "__main__":
    main()
