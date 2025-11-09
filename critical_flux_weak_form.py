import argparse
import os
from typing import List, Optional, Tuple, Dict

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import PatternFill, Border, Side, Font, Alignment

# ---------- Defaults ----------
DEFAULT_INPUT = r"C:\Users\rajta\Desktop\Master's Thesis Materials\Experimental Data\Critical_Flux_Weakform_Analysis.xlsx"
DEFAULT_OUTPUT = r"C:\Users\rajta\Desktop\Master's Thesis Materials\Experimental Data\Critical_Flux_Simple_Results_v12.xlsx"

# Pure-water lines (YOUR values)
DEFAULT_M1 = 0.9432
DEFAULT_B1 = 27.812
DEFAULT_M2 = 0.7947
DEFAULT_B2 = 27.8714

# Robust band floor, offset window, slope gate, persistence, fallback
DEFAULT_SIGMA_FLOOR = 1.0         # mbar
DEFAULT_OFFSET_K = 3              # first K steps used for offset + noise
DEFAULT_SLOPE_GAMMA = 0.5         # require slope > (1+gamma)*m_pw
DEFAULT_CONFIRM_POINTS = 2        # consecutive steps above threshold
DEFAULT_ABS_CRIT_THRESHOLD = 4.0  # mbar fallback

# ---------- Helpers ----------
def to_float(val):
    if pd.isna(val):
        return np.nan
    s = str(val).strip()
    if "/" in s:
        return np.nan
    s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return np.nan

def robust_offset(values: List[float], cap_factor: float = 3.0) -> float:
    arr = np.array(values, dtype=float)
    med = float(np.nanmedian(arr))
    q1 = float(np.nanpercentile(arr, 25))
    q3 = float(np.nanpercentile(arr, 75))
    iqr = q3 - q1
    low, high = med - cap_factor*iqr, med + cap_factor*iqr
    clipped = np.clip(arr, low, high)
    return float(np.nanmedian(clipped))

def segmented_breakpoint(x: List[float], y: List[float]):
    n = len(x)
    if n < 4:
        return None, None, None, None
    x_arr = np.array(x, dtype=float)
    y_arr = np.array(y, dtype=float)
    best = (None, None, None, None, np.inf)
    for k in range(2, n-1):
        xl, yl = x_arr[:k], y_arr[:k]
        xr, yr = x_arr[k:], y_arr[k:]
        Xl = np.column_stack((np.ones_like(xl), xl))
        bl, *_ = np.linalg.lstsq(Xl, yl, rcond=None)
        bl_b, bl_m = bl[0], bl[1]
        Xr = np.column_stack((np.ones_like(xr), xr))
        br, *_ = np.linalg.lstsq(Xr, yr, rcond=None)
        br_b, br_m = br[0], br[1]
        RSS = float(np.sum((yl - (bl_m*xl + bl_b))**2) + np.sum((yr - (br_m*xr + br_b))**2))
        if RSS < best[4]:
            best = (x_arr[k], bl_m, br_m, (bl_b, br_b), RSS)
    return best[0], best[1], best[2], best[4]

def detect_crit_with_threshold(flux, adj_tmp, ypred, threshold, m_pw, confirm_points, slope_gamma):
    n = len(flux)
    if n < 2:
        return None
    above = [(adj_tmp[i] - ypred[i]) > threshold for i in range(n)]
    slopes = [(adj_tmp[i+1] - adj_tmp[i]) / (flux[i+1] - flux[i]) for i in range(n-1)]
    slope_gate = (1.0 + slope_gamma) * m_pw
    for i in range(1, n):
        j = i + confirm_points
        if j <= n and all(above[t] for t in range(i, j)):
            if slopes[i-1] > slope_gate:
                return flux[i]
    return None

# ---------- Styling ----------
def style_table(ws, first_row, first_col, last_row, last_col, header_row):
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    # Header styling
    for c in range(first_col, last_col+1):
        cell = ws.cell(row=header_row, column=c)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4F81BD")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    # Data styling
    for r in range(first_row, last_row+1):
        for c in range(first_col, last_col+1):
            ws.cell(row=r, column=c).border = border

def nice_ceiling(x, step=5.0):
    """Round up to the nearest 'step' for tidy chart bounds."""
    if x <= 0:
        return step
    return float(step * np.ceil(x / step))

def add_shaded_combo_chart(ws, title_str, cats_col, start_row, end_row,
                           line_col_start, line_col_end,
                           shade_left_col, shade_right_col, axis_max, anchor):
    """
    Combo chart: stacked bars (two greys) underneath lines (PW + Adjusted).
    - Bar legend suppressed and series titles cleared (so no blank legend swatches).
    - Line chart y-axis max forced to axis_max (so grey fill and axis top match).
    """
    # --- Bar shading (background) ---
    bar = BarChart()
    bar.type = "col"
    bar.grouping = "stacked"
    bar.overlap = 100
    bar.gapWidth = 0
    bar.y_axis.delete = True
    bar.x_axis.delete = True
    bar.legend = None

    cats = Reference(ws, min_col=cats_col, min_row=start_row, max_row=end_row)
    shade_data = Reference(ws, min_col=shade_left_col, max_col=shade_right_col,
                           min_row=start_row-1, max_row=end_row)
    # titles_from_data=True makes blank headers; we then clear .tx so legend stays clean
    bar.add_data(shade_data, titles_from_data=True)
    bar.set_categories(cats)

    fills = ["D9D9D9", "BFBFBF"]
    for idx, s in enumerate(bar.series):
        try:
            s.graphicalProperties.solidFill = fills[idx]
        except Exception:
            pass
        s.dLbls = DataLabelList()
        s.dLbls.showVal = False

    # --- Line chart (foreground) ---
    line = LineChart()
    line.title = title_str
    line.y_axis.title = "TMP (mbar)"
    line.x_axis.title = "Flux (LMH)"
    # Force y-axis to exact top so shading matches (no white gap)
    line.y_axis.scaling.min = 0
    line.y_axis.scaling.max = axis_max

    line_cats = Reference(ws, min_col=cats_col, min_row=start_row, max_row=end_row)
    line_data = Reference(ws, min_col=line_col_start, max_col=line_col_end,
                          min_row=start_row-1, max_row=end_row)
    line.add_data(line_data, titles_from_data=True)
    line.set_categories(line_cats)

    # Combine: place bars behind lines
    line += bar
    ws.add_chart(line, anchor)

# ---------- Per-day sheet ----------
def write_day_sheet(wb,
                    sheet_name: str,
                    date_label: str,
                    flux: List[float],
                    tmp_fp1: List[float],
                    tmp_fp2: List[float],
                    m1: float, b1: float,
                    m2: float, b2: float,
                    sigma_floor: float, offset_k: int,
                    confirm_points: int, slope_gamma: float,
                    abs_crit_threshold: float,
                    param_accumulator: List[Dict]):
    ws = wb.create_sheet(title=sheet_name[:31])
    n = len(flux)

    # Predictions
    ypred1 = [m1 * f + b1 for f in flux]
    ypred2 = [m2 * f + b2 for f in flux]

    # Robust adsorption offset (first K)
    k = max(1, min(offset_k, n))
    offset1 = robust_offset([tmp_fp1[i] - ypred1[i] for i in range(k)])
    offset2 = robust_offset([tmp_fp2[i] - ypred2[i] for i in range(k)])
    adj1 = [tmp_fp1[i] - offset1 for i in range(n)]
    adj2 = [tmp_fp2[i] - offset2 for i in range(n)]

    # Robust noise from first K adjusted residuals -> tau_abs
    r1 = [adj1[i] - ypred1[i] for i in range(k)]
    r2 = [adj2[i] - ypred2[i] for i in range(k)]
    mad1 = float(np.median(np.abs(np.array(r1) - np.median(r1)))) if k > 0 else 0.0
    mad2 = float(np.median(np.abs(np.array(r2) - np.median(r2)))) if k > 0 else 0.0
    tau_abs1 = max(sigma_floor, 3.0 * 1.4826 * mad1)
    tau_abs2 = max(sigma_floor, 3.0 * 1.4826 * mad2)

    # Detect critical with tau_abs; fallback to absolute threshold if none
    def detect(fl, adj, ypred, m_pw, tau_abs):
        cf = detect_crit_with_threshold(fl, adj, ypred, tau_abs, m_pw, confirm_points, slope_gamma)
        if cf is None:
            cf = detect_crit_with_threshold(fl, adj, ypred, abs_crit_threshold, m_pw, confirm_points, slope_gamma)
        return cf

    crit1 = detect(flux, adj1, ypred1, m1, tau_abs1)
    crit2 = detect(flux, adj2, ypred2, m2, tau_abs2)
    idx1 = flux.index(crit1) if crit1 in flux else -1
    idx2 = flux.index(crit2) if crit2 in flux else -1

    # Segment check (aux)
    brk1, m1_l, m1_r, rss1 = segmented_breakpoint(flux, adj1)
    brk2, m2_l, m2_r, rss2 = segmented_breakpoint(flux, adj2)

    status1 = [("Sub-critical" if (idx1 == -1 or i < idx1) else ("Critical" if i == idx1 else "Supra-critical")) for i in range(n)]
    status2 = [("Sub-critical" if (idx2 == -1 or i < idx2) else ("Critical" if i == idx2 else "Supra-critical")) for i in range(n)]
    critpt1 = [(adj1[i] if (idx1 != -1 and i == idx1) else np.nan) for i in range(n)]
    critpt2 = [(adj2[i] if (idx2 != -1 and i == idx2) else np.nan) for i in range(n)]

    # ---- Main table ----
    ws.append([f"Date: {date_label}"])
    headers = [
        "Flux (LMH)",
        "PW_FP1_Pred (mbar)", "Day_FP1_TMP (mbar)", "Day_FP1_Adj (mbar)", "Dev_FP1 (mbar)",
        "Status_FP1", "CriticalPoint_FP1 (mbar)",
        "PW_FP2_Pred (mbar)", "Day_FP2_TMP (mbar)", "Day_FP2_Adj (mbar)", "Dev_FP2 (mbar)",
        "Status_FP2", "CriticalPoint_FP2 (mbar)",
        "SegBreak_FP1 (LMH)", "m1_left", "m1_right", "RSS1",
        "SegBreak_FP2 (LMH)", "m2_left", "m2_right", "RSS2",
        "Offset_FP1", "Offset_FP2", "tau_abs_FP1", "tau_abs_FP2"
    ]
    ws.append(headers)
    for i in range(n):
        ws.append([
            flux[i],
            ypred1[i], tmp_fp1[i], adj1[i], adj1[i] - ypred1[i],
            status1[i], critpt1[i],
            ypred2[i], tmp_fp2[i], adj2[i], adj2[i] - ypred2[i],
            status2[i], critpt2[i],
            brk1 if i == 0 else None, m1_l if i == 0 else None, m1_r if i == 0 else None, rss1 if i == 0 else None,
            brk2 if i == 0 else None, m2_l if i == 0 else None, m2_r if i == 0 else None, rss2 if i == 0 else None,
            offset1 if i == 0 else None, offset2 if i == 0 else None, tau_abs1 if i == 0 else None, tau_abs2 if i == 0 else None
        ])
    # Style main table
    style_table(ws, first_row=3, first_col=1, last_row=2+n, last_col=len(headers), header_row=2)

    # ---- Helper blocks for charts ----
    start_col = 22  # 'V'
    data_start_row = 3
    data_end_row = data_start_row + n - 1

    # FP1 categories
    cats_col_fp1 = start_col - 1
    ws.cell(row=2, column=cats_col_fp1, value="Flux (LMH)")
    for r in range(n):
        ws.cell(row=data_start_row + r, column=cats_col_fp1, value=flux[r])

    # FP1 line series with new legend names
    ws.cell(row=2, column=start_col + 0, value="Pure water TMP line FP1")
    ws.cell(row=2, column=start_col + 1, value="Critical Flux Test TMP FP1")
    for r in range(n):
        ws.cell(row=data_start_row + r, column=start_col + 0, value=ypred1[r])
        ws.cell(row=data_start_row + r, column=start_col + 1, value=adj1[r])

    # FP1 shading: height = exact axis_max (tidy rounded)
    max_val_fp1 = max(max(ypred1), max(adj1)) if n > 0 else 1.0
    axis_max_fp1 = nice_ceiling(max_val_fp1 * 1.02, step=5.0)
    shade_left_col_fp1 = start_col + 2
    shade_right_col_fp1 = start_col + 3
    ws.cell(row=2, column=shade_left_col_fp1, value="Sub-Critical Zone")
    ws.cell(row=2, column=shade_right_col_fp1, value="Supra-Critical Zone")
    for r in range(n):
        ws.cell(row=data_start_row + r, column=shade_left_col_fp1, value=(axis_max_fp1 if (idx1 == -1 or r < idx1) else 0))
        ws.cell(row=data_start_row + r, column=shade_right_col_fp1, value=(axis_max_fp1 if (idx1 != -1 and r >= idx1) else 0))

    # FP2 block
    block_gap = 2
    header_row_fp2 = data_end_row + block_gap
    data_start_row_fp2 = header_row_fp2 + 1
    data_end_row_fp2 = data_start_row_fp2 + n - 1

    cats_col_fp2 = start_col - 1
    ws.cell(row=header_row_fp2, column=cats_col_fp2, value="Flux (LMH)")
    for r in range(n):
        ws.cell(row=data_start_row_fp2 + r, column=cats_col_fp2, value=flux[r])

    ws.cell(row=header_row_fp2, column=start_col + 0, value="Pure water TMP line FP2")
    ws.cell(row=header_row_fp2, column=start_col + 1, value="Critical Flux Test TMP FP2")
    for r in range(n):
        ws.cell(row=data_start_row_fp2 + r, column=start_col + 0, value=ypred2[r])
        ws.cell(row=data_start_row_fp2 + r, column=start_col + 1, value=adj2[r])

    max_val_fp2 = max(max(ypred2), max(adj2)) if n > 0 else 1.0
    axis_max_fp2 = nice_ceiling(max_val_fp2 * 1.02, step=5.0)
    shade_left_col_fp2 = start_col + 2
    shade_right_col_fp2 = start_col + 3
    ws.cell(row=header_row_fp2, column=shade_left_col_fp2, value="Sub-Critical Zone")
    ws.cell(row=header_row_fp2, column=shade_right_col_fp2, value="Supra-Critical Zone")
    for r in range(n):
        ws.cell(row=data_start_row_fp2 + r, column=shade_left_col_fp2, value=(axis_max_fp2 if (idx2 == -1 or r < idx2) else 0))
        ws.cell(row=data_start_row_fp2 + r, column=shade_right_col_fp2, value=(axis_max_fp2 if (idx2 != -1 and r >= idx2) else 0))

    # ---- Charts ----
    add_shaded_combo_chart(
        ws,
        title_str=f"Critical Flux Identification - FP1 ({date_label})",
        cats_col=cats_col_fp1,
        start_row=data_start_row,
        end_row=data_end_row,
        line_col_start=start_col,
        line_col_end=start_col+1,
        shade_left_col=shade_left_col_fp1,
        shade_right_col=shade_right_col_fp1,
        axis_max=axis_max_fp1,
        anchor="J2"
    )
    add_shaded_combo_chart(
        ws,
        title_str=f"Critical Flux Identification - FP2 ({date_label})",
        cats_col=cats_col_fp2,
        start_row=data_start_row_fp2,
        end_row=data_end_row_fp2,
        line_col_start=start_col,
        line_col_end=start_col+1,
        shade_left_col=shade_left_col_fp2,
        shade_right_col=shade_right_col_fp2,
        axis_max=axis_max_fp2,
        anchor="J24"
    )

    # Title formatting cell
    ws.cell(row=1, column=1).font = Font(bold=True)
    ws.cell(row=1, column=1).alignment = Alignment(horizontal="left")

    # Parameters record (for Parameters & Methodology)
    param_accumulator.append({
        "Date": date_label,
        "Offset_FP1": offset1,
        "Offset_FP2": offset2,
        "tau_abs_FP1": tau_abs1,
        "tau_abs_FP2": tau_abs2,
        "SegBreak_FP1": brk1,
        "SegBreak_FP2": brk2,
        "AxisMax_FP1": axis_max_fp1,
        "AxisMax_FP2": axis_max_fp2
    })

    return crit1, crit2

# ---------- Main ----------
def main():
    ap = argparse.ArgumentParser(description="Critical Flux (Weak Form) - Simple Model v12")
    ap.add_argument("--input", "-i", default=DEFAULT_INPUT)
    ap.add_argument("--output", "-o", default=DEFAULT_OUTPUT)
    ap.add_argument("--m1", type=float, default=DEFAULT_M1)
    ap.add_argument("--b1", type=float, default=DEFAULT_B1)
    ap.add_argument("--m2", type=float, default=DEFAULT_M2)
    ap.add_argument("--b2", type=float, default=DEFAULT_B2)
    ap.add_argument("--sigma_floor", type=float, default=DEFAULT_SIGMA_FLOOR)
    ap.add_argument("--offset_k", type=int, default=DEFAULT_OFFSET_K)
    ap.add_argument("--slope_gamma", type=float, default=DEFAULT_SLOPE_GAMMA)
    ap.add_argument("--confirm_points", type=int, default=DEFAULT_CONFIRM_POINTS)
    ap.add_argument("--abs_crit_threshold", type=float, default=DEFAULT_ABS_CRIT_THRESHOLD)
    args = ap.parse_args()

    out_dir = os.path.dirname(args.output)
    if out_dir and not os.path.exists(out_dir):
        os.makedirs(out_dir, exist_ok=True)

    # Read first sheet as provided (dates row1; headers row2; data row3+)
    df = pd.read_excel(args.input, sheet_name=0, header=None)

    wb = Workbook()
    wb.remove(wb.active)

    group_start, group_width, day_index = 5, 4, 1
    summary_rows = [["Date", "Aeration FP1 (header)", "Aeration FP2 (header)",
                     "Critical Flux FP1 (LMH)", "Critical Flux FP2 (LMH)",
                     "SegBreak_FP1 (LMH)", "SegBreak_FP2 (LMH)"]]
    param_rows: List[Dict] = []

    while group_start < df.shape[1]:
        date_cell = df.iloc[0, group_start]
        if pd.isna(date_cell):
            break
        date_label = str(date_cell)

        hdr_fp1 = str(df.iloc[1, group_start + 1]) if not pd.isna(df.iloc[1, group_start + 1]) else ""
        hdr_fp2 = str(df.iloc[1, group_start + 2]) if not pd.isna(df.iloc[1, group_start + 2]) else ""

        flux = df.iloc[2:, group_start].apply(to_float).dropna().tolist()
        day_fp1 = df.iloc[2:, group_start + 1].apply(to_float).dropna().tolist()
        day_fp2 = df.iloc[2:, group_start + 2].apply(to_float).dropna().tolist()

        n = min(len(flux), len(day_fp1), len(day_fp2))
        flux, day_fp1, day_fp2 = flux[:n], day_fp1[:n], day_fp2[:n]

        sheet_name = f"{day_index:02d}-{date_label}"
        crit1, crit2 = write_day_sheet(
            wb, sheet_name, date_label, flux, day_fp1, day_fp2,
            args.m1, args.b1, args.m2, args.b2,
            args.sigma_floor, args.offset_k, args.confirm_points, args.slope_gamma,
            args.abs_crit_threshold,
            param_rows
        )
        last_pr = param_rows[-1] if param_rows else {}
        summary_rows.append([date_label, hdr_fp1, hdr_fp2, crit1, crit2, last_pr.get("SegBreak_FP1"), last_pr.get("SegBreak_FP2")])

        day_index += 1
        group_start += group_width

    # Summary sheet
    ws_sum = wb.create_sheet(title="Summary")
    for row in summary_rows:
        ws_sum.append(row)
    style_table(ws_sum, first_row=2, first_col=1, last_row=1+len(summary_rows), last_col=len(summary_rows[0]), header_row=1)

    # Parameters sheet
    ws_par = wb.create_sheet(title="Parameters")
    ws_par.append(["Global Settings (Simple v12)"])
    ws_par.append(["PW Line FP1: m1", "b1", "PW Line FP2: m2", "b2",
                   "sigma_floor (mbar)", "offset_k", "slope_gamma", "confirm_points", "abs_crit_threshold (mbar)"])
    ws_par.append([args.m1, args.b1, args.m2, args.b2, args.sigma_floor, args.offset_k, args.slope_gamma, args.confirm_points, args.abs_crit_threshold])
    ws_par.append([])
    ws_par.append(["Per-Day Offsets, tau_abs, and Axis Maxima"])
    ws_par.append(["Date", "Offset_FP1", "Offset_FP2", "tau_abs_FP1", "tau_abs_FP2", "SegBreak_FP1", "SegBreak_FP2", "AxisMax_FP1", "AxisMax_FP2"])
    for pr in param_rows:
        ws_par.append([pr.get("Date"), pr.get("Offset_FP1"), pr.get("Offset_FP2"),
                       pr.get("tau_abs_FP1"), pr.get("tau_abs_FP2"),
                       pr.get("SegBreak_FP1"), pr.get("SegBreak_FP2"),
                       pr.get("AxisMax_FP1"), pr.get("AxisMax_FP2")])
    ws_par.cell(row=1, column=1).font = Font(bold=True)
    style_table(ws_par, first_row=3, first_col=1, last_row=3, last_col=9, header_row=2)
    ws_par.cell(row=5, column=1).font = Font(bold=True)
    style_table(ws_par, first_row=6, first_col=1, last_row=ws_par.max_row, last_col=9, header_row=6)


    # Save workbook
    wb.save(args.output)
    print(f"Done. Wrote: {args.output}")

if __name__ == "__main__":
    main()
