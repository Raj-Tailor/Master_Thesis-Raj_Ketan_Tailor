import os, sys, math
import pandas as pd
import numpy as np

# ---------------- User I/O ----------------
EXCEL_PATH = r"C:\Users\rajta\Desktop\Master's Thesis Materials\Experimental Data\Critical Flux Test\29_04_2025.xlsx"
SHEET_NAME = "Sheet1"

# Column names expected in try.xlsx
TIME_COL   = "Zeitstempel"
FLUX_COL   = "Flux"                 # designed step (LMH)
FP1_COL    = "TMP_FP1_mbar"         # TMP FP1 (mbar)
FP2_COL    = "TMP_FP2_mbar"         # TMP FP2 (mbar)
Q1_COL     = "Quantity_of_FP1_l/h"  # measured permeate flow FP1 (L/h)
Q2_COL     = "Quantity_of_FP2_l/h"  # measured permeate flow FP2 (L/h)

# Labels that mean a relaxation (zero flux) step
RELAX_LABELS_CANON = {"0 LMH", "0LMH", "0"}

# OUTPUT FOLDER
OUTDIR = os.path.join(os.path.dirname(EXCEL_PATH), "critical_flux_fouling_rates_outputs")

PRIMARY_TIME_FMT = "%m/%d/%Y %I:%M:%S %p"
FALLBACK_TIME_FMTS = ["%m/%d/%Y %I:%M %p","%m/%d/%Y %H:%M:%S","%m/%d/%Y %H:%M"]

# Regression cleanup
R2_TARGET = 0.5
MAX_REMOVALS = 3

# ---- Criticality criteria ----
ABS_THRESHOLD = 0.10  # mbar/min (absolute threshold for supra-criticality)
REL_INCREASE  = 1.00  # >100% increase vs previous (i.e., x2)

# ---------------- Helpers ----------------
def robust_parse_datetime(series: pd.Series) -> pd.Series:
    if np.issubdtype(series.dtype, np.datetime64):
        return pd.to_datetime(series, errors="coerce")
    dt = pd.to_datetime(series, format=PRIMARY_TIME_FMT, errors="coerce")
    for fmt in FALLBACK_TIME_FMTS:
        mask = dt.isna()
        if not mask.any():
            break
        try:
            dt_partial = pd.to_datetime(series[mask], format=fmt, errors="coerce")
            dt.loc[mask] = dt_partial
        except Exception:
            pass
    if dt.isna().any():
        dt2 = pd.to_datetime(series[dt.isna()], errors="coerce", infer_datetime_format=True)
        dt.loc[dt.isna()] = dt2
    return dt

def read_excel_data() -> pd.DataFrame:
    try:
        df = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_NAME, header=0)
    except Exception as e:
        print(f"ERROR: Failed to read Excel file '{EXCEL_PATH}': {e}")
        sys.exit(1)
    required = [TIME_COL, FLUX_COL, FP1_COL, FP2_COL, Q1_COL, Q2_COL]
    missing = [c for c in required if c not in df.columns]
    if missing:
        print(f"ERROR: Missing required columns: {missing}")
        print(f"Available columns: {list(df.columns)}")
        sys.exit(1)

    # Numeric coercions (allow ',' decimals)
    for col in [FP1_COL, FP2_COL, Q1_COL, Q2_COL]:
        df[col] = df[col].astype(str).str.replace(",", ".", regex=False)
        df[col] = pd.to_numeric(df[col], errors="coerce")

    df[TIME_COL] = robust_parse_datetime(df[TIME_COL])
    df = df.dropna(subset=[TIME_COL, FLUX_COL]).copy()
    df[FLUX_COL] = df[FLUX_COL].astype(str)
    df = df.sort_values(by=TIME_COL).reset_index(drop=True)
    return df

def normalize_flux_label(lbl: str) -> str:
    if lbl is None:
        return ""
    s = str(lbl).upper().replace(",", ".")
    s = " ".join(s.split())
    return s

def parse_flux_for_pump(label: str, pump: str) -> float:
    """Return numeric LMH for FP1 or FP2 from a 'Flux' label. Supports '15/20 LMH' and '20 LMH' forms."""
    try:
        core = str(label).upper().replace("LMH", "").strip().replace(",", ".")
        if "/" in core:
            a, b = core.split("/")
            return float(a) if pump == "FP1" else float(b)
        core = core.replace(" ", "")
        return float(core)
    except Exception:
        return float("nan")

def is_relax_label(label: str) -> bool:
    canon = normalize_flux_label(label).replace(" ", "")
    if canon in {x.replace(" ", "") for x in RELAX_LABELS_CANON}:
        return True
    j1 = parse_flux_for_pump(label, "FP1")
    j2 = parse_flux_for_pump(label, "FP2")
    return (not math.isnan(j1) and j1 == 0.0) and (not math.isnan(j2) and j2 == 0.0)

def contiguous_blocks(df: pd.DataFrame) -> list:
    blocks = []
    if df.empty:
        return blocks
    start = 0
    current = df.loc[0, FLUX_COL]
    for i in range(1, len(df)):
        if normalize_flux_label(df.loc[i, FLUX_COL]) != normalize_flux_label(current):
            blk = df.iloc[start:i].copy()
            blocks.append({"label": str(current), "start_idx": start, "end_idx": i-1, "df": blk})
            start = i
            current = df.loc[i, FLUX_COL]
    blk = df.iloc[start:].copy()
    blocks.append({"label": str(current), "start_idx": start, "end_idx": len(df)-1, "df": blk})
    return blocks

def _ols_fit(x, y):
    if len(x) < 2:
        return (float("nan"), float("nan"), float("nan"))
    a, b = np.polyfit(x, y, 1)
    yhat = a * x + b
    ss_res = float(np.sum((y - yhat)**2))
    ss_tot = float(np.sum((y - np.mean(y))**2))
    r2 = 1 - ss_res/ss_tot if ss_tot > 0 else float("nan")
    return (a, b, r2)

def fit_block_with_outlier_control(block_df: pd.DataFrame, y_col: str, t0_global, r2_target=R2_TARGET, max_remove=MAX_REMOVALS):
    t0_block = block_df[TIME_COL].min()
    x_all = (block_df[TIME_COL] - t0_block).dt.total_seconds().values / 60.0
    y_all = block_df[y_col].values
    valid = ~np.isnan(y_all)
    x = x_all[valid].copy()
    y = y_all[valid].copy()
    if len(x) < 2:
        mask_full = pd.Series(False, index=block_df.index)
        return {"slope": float("nan"), "intercept": float("nan"), "R2": float("nan"),
                "t_start": float("nan"), "t_end": float("nan"),
                "y_start_fit": float("nan"), "y_end_fit": float("nan"),
                "x_mid": float("nan"), "mask_included": mask_full}
    keep_idx = list(range(len(x)))
    a, b, r2 = _ols_fit(x, y)
    removed = 0
    while (removed < max_remove) and (not math.isnan(r2)) and (r2 < r2_target) and (len(keep_idx) > 2):
        best_r2 = r2
        best_drop = None
        for j in keep_idx:
            trial_idx = [k for k in keep_idx if k != j]
            xt = x[trial_idx]; yt = y[trial_idx]
            a_t, b_t, r2_t = _ols_fit(xt, yt)
            if math.isnan(r2_t):
                continue
            if r2_t > best_r2 + 1e-9:
                best_r2 = r2_t
                best_drop = j
        if best_drop is None:
            break
        keep_idx.remove(best_drop)
        removed += 1
        a, b, r2 = _ols_fit(x[keep_idx], y[keep_idx])
    xf = x[keep_idx]; yf = y[keep_idx]
    if len(xf) >= 2 and not (math.isnan(a) or math.isnan(b)):
        xmin = float(np.min(xf)); xmax = float(np.max(xf))
        y_start_fit = a * xmin + b
        y_end_fit   = a * xmax + b
        mask_valid = pd.Series(False, index=block_df.index)
        valid_idx_positions = np.where(valid)[0]
        kept_positions = valid_idx_positions[keep_idx]
        mask_valid.iloc[kept_positions] = True
        t_start_glob = float((block_df[TIME_COL].iloc[int(kept_positions.min())] - t0_global).total_seconds() / 60.0)
        t_end_glob   = float((block_df[TIME_COL].iloc[int(kept_positions.max())] - t0_global).total_seconds() / 60.0)
        x_mid = 0.5 * (t_start_glob + t_end_glob)
        return {"slope": float(a), "intercept": float(b), "R2": float(r2),
                "t_start": t_start_glob, "t_end": t_end_glob,
                "y_start_fit": float(y_start_fit), "y_end_fit": float(y_end_fit),
                "x_mid": float(x_mid), "mask_included": mask_valid}
    else:
        mask_full = pd.Series(False, index=block_df.index)
        return {"slope": float("nan"), "intercept": float("nan"), "R2": float("nan"),
                "t_start": float("nan"), "t_end": float("nan"),
                "y_start_fit": float("nan"), "y_end_fit": float("nan"),
                "x_mid": float("nan"), "mask_included": mask_full}

def build_processed_tables(df: pd.DataFrame):
    t0 = df[TIME_COL].min()
    blocks = contiguous_blocks(df)
    df_proc = df.copy()
    df_proc["t_min"] = (df_proc[TIME_COL] - t0).dt.total_seconds() / 60.0
    df_proc["is_relax"] = df_proc[FLUX_COL].apply(is_relax_label)
    df_proc["block_id"] = 0
    for bi, blk in enumerate(blocks, start=1):
        df_proc.loc[blk["start_idx"]:blk["end_idx"], "block_id"] = bi

    # Mask relaxation points
    df_proc["FP1_plot"] = np.where(df_proc["is_relax"], np.nan, df_proc[FP1_COL])
    df_proc["FP2_plot"] = np.where(df_proc["is_relax"], np.nan, df_proc[FP2_COL])
    df_proc["Q1_plot"]  = np.where(df_proc["is_relax"], np.nan, df_proc[Q1_COL])
    df_proc["Q2_plot"]  = np.where(df_proc["is_relax"], np.nan, df_proc[Q2_COL])

    # Per-pump TMP y-limits
    non_relax_fp1 = df_proc[~df_proc["is_relax"] & ~df_proc["FP1_plot"].isna()]["FP1_plot"]
    non_relax_fp2 = df_proc[~df_proc["is_relax"] & ~df_proc["FP2_plot"].isna()]["FP2_plot"]
    ymin1, ymax1 = (float(non_relax_fp1.min()), float(non_relax_fp1.max())) if not non_relax_fp1.empty else (0.0, 1.0)
    ymin2, ymax2 = (float(non_relax_fp2.min()), float(non_relax_fp2.max())) if not non_relax_fp2.empty else (0.0, 1.0)
    span1 = (ymax1 - ymin1) if ymax1 > ymin1 else 1.0
    span2 = (ymax2 - ymin2) if ymax2 > ymin2 else 1.0
    y_min_plot_fp1 = ymin1 - 0.15 * span1
    y_max_plot_fp1 = ymax1 + 0.18 * span1
    y_min_plot_fp2 = ymin2 - 0.15 * span2
    y_max_plot_fp2 = ymax2 + 0.18 * span2

    # Per-pump X-limits
    x_nonan_fp1 = df_proc[~df_proc["FP1_plot"].isna()]["t_min"]
    x_nonan_fp2 = df_proc[~df_proc["FP2_plot"].isna()]["t_min"]
    x_min_fp1 = float(x_nonan_fp1.min()) if not x_nonan_fp1.empty else 0.0
    x_max_fp1 = float(x_nonan_fp1.max()) if not x_nonan_fp1.empty else 1.0
    x_min_fp2 = float(x_nonan_fp2.min()) if not x_nonan_fp2.empty else 0.0
    x_max_fp2 = float(x_nonan_fp2.max()) if not x_nonan_fp2.empty else 1.0

    # Per-pump Q (flow) Y2 limits
    q1 = df_proc[~df_proc["Q1_plot"].isna()]["Q1_plot"]
    q2 = df_proc[~df_proc["Q2_plot"].isna()]["Q2_plot"]
    if q1.empty: qmin1, qmax1 = 0.0, 1.0
    else: qmin1, qmax1 = float(q1.min()), float(q1.max())
    if q2.empty: qmin2, qmax2 = 0.0, 1.0
    else: qmin2, qmax2 = float(q2.min()), float(q2.max())
    qspan1 = (qmax1 - qmin1) if qmax1 > qmin1 else 1.0
    qspan2 = (qmax2 - qmin2) if qmax2 > qmin2 else 1.0
    y2_min_plot_fp1 = max(0.0, qmin1 - 0.15 * qspan1)
    y2_max_plot_fp1 = qmax1 + 0.18 * qspan1
    y2_min_plot_fp2 = max(0.0, qmin2 - 0.15 * qspan2)
    y2_max_plot_fp2 = qmax2 + 0.18 * qspan2

    fit_rows_fp1 = []; fit_rows_fp2 = []
    slope_labels_fp1 = []; slope_labels_fp2 = []
    flux_labels_fp1 = []; flux_labels_fp2 = []
    relax_lines_x = []
    include_masks_fp1 = []; include_masks_fp2 = []

    # --- Build relax block indices and x-positions (robust mapping) ---
    relax_block_indices = [i for i, blk in enumerate(blocks) if is_relax_label(blk["label"])]
    for rbi in relax_block_indices:
        blk = blocks[rbi]
        t_start = (blk["df"][TIME_COL].min() - t0).total_seconds() / 60.0
        t_end   = (blk["df"][TIME_COL].max() - t0).total_seconds() / 60.0
        relax_lines_x.append(0.5 * (t_start + t_end))

    # Iterate blocks for regression and labels
    for bi, blk in enumerate(blocks):
        if is_relax_label(blk["label"]):
            include_masks_fp1.append(pd.Series(False, index=blk["df"].index))
            include_masks_fp2.append(pd.Series(False, index=blk["df"].index))
            continue

        sub = blk["df"]
        f1 = fit_block_with_outlier_control(sub, FP1_COL, t0_global=t0)
        f2 = fit_block_with_outlier_control(sub, FP2_COL, t0_global=t0)
        include_masks_fp1.append(f1["mask_included"]); include_masks_fp2.append(f2["mask_included"])
        fit_rows_fp1.append((f1["t_start"], f1["y_start_fit"], f1["t_end"], f1["y_end_fit"], f1["x_mid"]))
        fit_rows_fp2.append((f2["t_start"], f2["y_start_fit"], f2["t_end"], f2["y_end_fit"], f2["x_mid"]))

        # Labels
        if f1["mask_included"].any():
            y_top_block_fp1 = float(np.nanmax(sub.loc[f1["mask_included"], FP1_COL].values))
            slope_labels_fp1.append((f1["x_mid"], y_top_block_fp1 + 0.02 * span1, f"dP/dt =\n{f1['slope']:.3f} mbar·min⁻¹"))
        if f2["mask_included"].any():
            y_top_block_fp2 = float(np.nanmax(sub.loc[f2["mask_included"], FP2_COL].values))
            slope_labels_fp2.append((f2["x_mid"], y_top_block_fp2 + 0.02 * span2, f"dP/dt =\n{f2['slope']:.3f} mbar·min⁻¹"))

        j1 = parse_flux_for_pump(blk["label"], "FP1")
        j2 = parse_flux_for_pump(blk["label"], "FP2")
        if not (not math.isnan(j1) and j1 == 0.0):
            flux_labels_fp1.append((f1["x_mid"], y_max_plot_fp1 - 0.06 * span1, f"J = {j1:g} L·m⁻²·h⁻¹"))
        if not (not math.isnan(j2) and j2 == 0.0):
            flux_labels_fp2.append((f2["x_mid"], y_max_plot_fp2 - 0.06 * span2, f"J = {j2:g} L·m⁻²·h⁻¹"))

    # --- Build steps list and robust mapping to NEXT relax line ---
    steps_fp1 = []
    steps_fp2 = []

    def next_relax_line_index_for_block(bi: int):
        """Return the index in relax_lines_x of the first relax block strictly after block bi."""
        for pos, rbi in enumerate(relax_block_indices):
            if rbi > bi:
                return pos
        return None

    for bi, blk in enumerate(blocks):
        if is_relax_label(blk["label"]):
            continue
        j1 = parse_flux_for_pump(blk["label"], "FP1")
        j2 = parse_flux_for_pump(blk["label"], "FP2")
        next_idx = next_relax_line_index_for_block(bi)
        sub = blk["df"]
        f1 = fit_block_with_outlier_control(sub, FP1_COL, t0_global=t0)
        f2 = fit_block_with_outlier_control(sub, FP2_COL, t0_global=t0)
        steps_fp1.append({"flux": j1, "slope": f1["slope"], "relax_idx_after": next_idx})
        steps_fp2.append({"flux": j2, "slope": f2["slope"], "relax_idx_after": next_idx})
    # --- Determine critical indices (with Rule #3 reset & invalidation) ---
    def find_critical_index(steps):
        """
        Scan left-to-right enforcing a *strictly increasing, positive* window.
        If any step i triggers a drop (s[i] <= s[i-1]) or non-positive slope,
        we reset the window to start at i and invalidate any previously found
        critical step (criterion #3).
        We only accept the *first* step within the current window that meets:
           - ABS: slope >= ABS_THRESHOLD
           - REL: slope > (1 + REL_INCREASE) * previous_slope
        """
        crit_step_idx = None
        start = 0
        for i in range(1, len(steps)):
            prev = steps[i-1]["slope"]
            cur  = steps[i]["slope"]
            if any(math.isnan(x) for x in [prev, cur]):
                continue
            # Rule 3: reset & invalidate if not strictly increasing or non-positive
            if (cur <= prev) or (cur <= 0):
                start = i
                crit_step_idx = None  # invalidate any earlier pick
                continue
            # We have a strictly increasing, positive pair (prev -> cur)
            if crit_step_idx is None:
                cond_abs = (cur >= ABS_THRESHOLD)
                cond_rel = (cur > (1.0 + REL_INCREASE) * prev)
                if cond_abs and cond_rel:
                    crit_step_idx = i
        if crit_step_idx is None:
            return None, None
        return crit_step_idx, steps[crit_step_idx]["relax_idx_after"]

    crit_idx_fp1, crit_relax_idx_fp1 = find_critical_index(steps_fp1)
    crit_idx_fp2, crit_relax_idx_fp2 = find_critical_index(steps_fp2)

    meta = {
        "y_min_plot_fp1": y_min_plot_fp1, "y_max_plot_fp1": y_max_plot_fp1,
        "y_min_plot_fp2": y_min_plot_fp2, "y_max_plot_fp2": y_max_plot_fp2,
        "x_min_fp1": x_min_fp1, "x_max_fp1": x_max_fp1,
        "x_min_fp2": x_min_fp2, "x_max_fp2": x_max_fp2,
        "relax_lines_x": relax_lines_x,
        "fit_rows_fp1": fit_rows_fp1, "fit_rows_fp2": fit_rows_fp2,
        "slope_labels_fp1": slope_labels_fp1, "slope_labels_fp2": slope_labels_fp2,
        "flux_labels_fp1": flux_labels_fp1, "flux_labels_fp2": flux_labels_fp2,
        "include_masks_fp1": include_masks_fp1, "include_masks_fp2": include_masks_fp2,
        "blocks": blocks, "t0": t0, "raw": df_proc,
        "y2_min_plot_fp1": y2_min_plot_fp1, "y2_max_plot_fp1": y2_max_plot_fp1,
        "y2_min_plot_fp2": y2_min_plot_fp2, "y2_max_plot_fp2": y2_max_plot_fp2,
        "steps_fp1": steps_fp1, "steps_fp2": steps_fp2,
        "crit_idx_fp1": crit_idx_fp1, "crit_relax_idx_fp1": crit_relax_idx_fp1,
        "crit_idx_fp2": crit_idx_fp2, "crit_relax_idx_fp2": crit_relax_idx_fp2,
    }
    return df_proc, meta

def ws_write_num_or_blank(ws, r, c, val, fmt=None):
    try:
        if val is None:
            ws.write_blank(r, c, None, fmt); return
        if isinstance(val, (np.floating, np.integer)):
            val = float(val)
        if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
            ws.write_blank(r, c, None, fmt)
        else:
            ws.write_number(r, c, val, fmt)
    except Exception:
        ws.write_blank(r, c, None, fmt)

def fmt_de(n: float, decimals: int = 3) -> str:
    try:
        if n is None or math.isnan(float(n)) or math.isinf(float(n)):
            return "n/a"
    except Exception:
        return "n/a"
    s = f"{float(n):,.{decimals}f}"
    s = s.replace(",", "X").replace(".", ",").replace("X", ".")
    return s

# ---------------- Workbook writer ----------------
def write_workbook(df: pd.DataFrame):
    import xlsxwriter
    os.makedirs(OUTDIR, exist_ok=True)
    df_proc, meta = build_processed_tables(df)

    # Dynamic filename based on date
    date_str_display = pd.to_datetime(df[TIME_COL].min()).strftime("%d.%m.%Y")
    date_str_file    = pd.to_datetime(df[TIME_COL].min()).strftime("%d_%m_%Y")
    xlsx_path = os.path.join(OUTDIR, f"up_ramp_fouling_rates_summary_{date_str_file}.xlsx")

    # ---- Summary data ----
    summary_rows = []; eqn_rows = []
    for b_idx, blk in enumerate(meta["blocks"]):
        if is_relax_label(blk["label"]): continue
        sub = blk["df"]; t0_block = sub[TIME_COL].min()
        f1_mask = meta["include_masks_fp1"][b_idx]; f2_mask = meta["include_masks_fp2"][b_idx]
        x1 = (sub[TIME_COL] - t0_block).dt.total_seconds().values / 60.0; y1 = sub[FP1_COL].values
        kept1 = (~np.isnan(y1)) & f1_mask.values; a1=b1=r21=float("nan")
        if kept1.sum() >= 2: a1, b1, r21 = _ols_fit(x1[kept1], y1[kept1])
        x2 = (sub[TIME_COL] - t0_block).dt.total_seconds().values / 60.0; y2 = sub[FP2_COL].values
        kept2 = (~np.isnan(y2)) & f2_mask.values; a2=b2=r22=float("nan")
        if kept2.sum() >= 2: a2, b2, r22 = _ols_fit(x2[kept2], y2[kept2])
        summary_rows.append([blk["label"], r21, a1, r22, a2])
        eq1 = f"TMP = {fmt_de(a1)}·t + {fmt_de(b1)}"
        eq2 = f"TMP = {fmt_de(a2)}·t + {fmt_de(b2)}"
        eqn_rows.append((eq1, eq2))

    wb = xlsxwriter.Workbook(xlsx_path)

    # Formats
    hdr = wb.add_format({"bold": True, "align": "center", "valign": "vcenter", "border": 1, "bg_color": "#DCE6F1"})
    num = wb.add_format({"align": "center", "valign": "vcenter", "border": 1, "num_format": "0.000"})
    text_b = wb.add_format({"align": "left", "valign": "vcenter", "border": 1})
    heading = wb.add_format({"bold": True, "align": "left", "valign": "vcenter", "border": 1, "bg_color": "#F2F2F2"})

    # ---- Summary sheet ----
    ws_sum = wb.add_worksheet("Summary")
    ws_sum.set_column("A:A", 20); ws_sum.set_column("B:E", 14); ws_sum.set_column("F:H", 52)
    ws_sum.merge_range(0, 0, 1, 0, "Flux", hdr)
    ws_sum.merge_range(0, 1, 0, 2, "FP1", hdr)
    ws_sum.merge_range(0, 3, 0, 4, "FP2", hdr)
    ws_sum.merge_range(0, 5, 1, 5, "Equation FP1 (TMP[mbar] vs t[min])", hdr)
    ws_sum.merge_range(0, 6, 1, 6, "Equation FP2 (TMP[mbar] vs t[min])", hdr)
    ws_sum.write(1, 1, "R2", hdr); ws_sum.write(1, 2, "slope (mbar/min)", hdr)
    ws_sum.write(1, 3, "R2", hdr); ws_sum.write(1, 4, "slope (mbar/min)", hdr)
    r = 2
    for (rowvals, (eq1, eq2)) in zip(summary_rows, eqn_rows):
        ws_sum.write(r, 0, rowvals[0], text_b)
        ws_write_num_or_blank(ws_sum, r, 1, 0.0 if (rowvals[1] is None or (isinstance(rowvals[1], float) and math.isnan(rowvals[1]))) else rowvals[1], num)
        ws_write_num_or_blank(ws_sum, r, 2, 0.0 if (rowvals[2] is None or (isinstance(rowvals[2], float) and math.isnan(rowvals[2]))) else rowvals[2], num)
        ws_write_num_or_blank(ws_sum, r, 3, 0.0 if (rowvals[3] is None or (isinstance(rowvals[3], float) and math.isnan(rowvals[3]))) else rowvals[3], num)
        ws_write_num_or_blank(ws_sum, r, 4, 0.0 if (rowvals[4] is None or (isinstance(rowvals[4], float) and math.isnan(rowvals[4]))) else rowvals[4], num)
        ws_sum.write(r, 5, eq1, text_b)
        ws_sum.write(r, 6, eq2, text_b)
        r += 1
    ws_sum.freeze_panes(2, 1)

    # --- Criticality summary box ---
    ws_sum.write(r+1, 0, "Criticality parameters", heading)
    ws_sum.write(r+2, 0, "ABS_THRESHOLD (mbar/min)", text_b); ws_write_num_or_blank(ws_sum, r+2, 1, ABS_THRESHOLD, num)
    ws_sum.write(r+3, 0, "REL_INCREASE (>100% -> 1.00)", text_b); ws_write_num_or_blank(ws_sum, r+3, 1, REL_INCREASE, num)

    def _crit_row(ws, base_r, title, steps, crit_idx):
        ws.write(base_r, 0, title, heading)
        ws.write(base_r, 1, "Step #", hdr); ws.write(base_r, 2, "Flux (LMH)", hdr); ws.write(base_r, 3, "Slope (mbar/min)", hdr)
        for i, st in enumerate(steps):
            ws_write_num_or_blank(ws, base_r+1+i, 1, i, num)
            ws_write_num_or_blank(ws, base_r+1+i, 2, st["flux"], num)
            ws_write_num_or_blank(ws, base_r+1+i, 3, st["slope"], num)
        ws.write(base_r, 5, "Critical step index:", text_b)
        ws_write_num_or_blank(ws, base_r, 6, -1 if crit_idx is None else crit_idx, num)
        if crit_idx is not None and 0 <= crit_idx < len(steps):
            ws.write(base_r+1, 5, "Critical Flux (LMH):", text_b); ws_write_num_or_blank(ws, base_r+1, 6, steps[crit_idx]["flux"], num)

    _crit_row(ws_sum, r+5, "FP1 Criticality", meta["steps_fp1"], meta["crit_idx_fp1"])
    _crit_row(ws_sum, r+5+len(meta["steps_fp1"])+3, "FP2 Criticality", meta["steps_fp2"], meta["crit_idx_fp2"])

    # ---- Raw sheet with helper tables ----
    ws_raw = wb.add_worksheet("Raw")
    ws_raw.freeze_panes(1, 0)
    ws_raw.set_column("A:K", 18)
    ws_raw.merge_range(0, 0, 0, 12, "RAW DATA — Time series + helper tables", heading)

    row = 1
    ws_raw.merge_range(row, 0, row, 12, "Section 1 — Time series", heading); row += 1
    raw_headers = [TIME_COL, "t_min", FLUX_COL, FP1_COL, FP2_COL, Q1_COL, Q2_COL, "is_relax", "block_id", "FP1_plot", "FP2_plot", "Q1_plot", "Q2_plot"]
    for c, h in enumerate(raw_headers): ws_raw.write(row, c, h, hdr)
    for i, (_, rr) in enumerate(df_proc.iterrows(), start=1):
        rrow = row + i
        if pd.isna(rr[TIME_COL]): ws_raw.write_blank(rrow, 0, None, text_b)
        else: ws_raw.write_datetime(rrow, 0, rr[TIME_COL], text_b)
        ws_write_num_or_blank(ws_raw, rrow, 1, rr["t_min"], num)
        ws_raw.write_string(rrow, 2, str(rr[FLUX_COL]), text_b)
        ws_write_num_or_blank(ws_raw, rrow, 3, rr[FP1_COL], num)
        ws_write_num_or_blank(ws_raw, rrow, 4, rr[FP2_COL], num)
        ws_write_num_or_blank(ws_raw, rrow, 5, rr[Q1_COL], num)
        ws_write_num_or_blank(ws_raw, rrow, 6, rr[Q2_COL], num)
        ws_raw.write(rrow, 7, bool(rr["is_relax"]), text_b)
        ws_write_num_or_blank(ws_raw, rrow, 8, rr["block_id"], num)
        ws_write_num_or_blank(ws_raw, rrow, 9, rr["FP1_plot"], num)
        ws_write_num_or_blank(ws_raw, rrow,10, rr["FP2_plot"], num)
        ws_write_num_or_blank(ws_raw, rrow,11, rr["Q1_plot"], num)
        ws_write_num_or_blank(ws_raw, rrow,12, rr["Q2_plot"], num)
    nrows_core = row + len(df_proc) + 1
    ws_raw.autofilter(row, 0, nrows_core-1, 12)
    row = nrows_core + 1

    # Raw XY helper for TMP
    ws_raw.merge_range(row, 0, row, 3, "Section 1a — FP1 raw XY (TMP)", heading); row += 1
    ws_raw.write(row, 0, "t_min", hdr); ws_raw.write(row, 1, "FP1_plot", hdr)
    fp1_xy_start_excel = row + 2
    rcur = row + 1
    fp1_nonan = df_proc[~df_proc["FP1_plot"].isna()][["t_min", "FP1_plot"]]
    for _, rr in fp1_nonan.iterrows():
        ws_write_num_or_blank(ws_raw, rcur, 0, rr["t_min"], num)
        ws_write_num_or_blank(ws_raw, rcur, 1, rr["FP1_plot"], num)
        rcur += 1
    fp1_xy_end_excel = rcur
    row = rcur + 1

    ws_raw.merge_range(row, 0, row, 3, "Section 1b — FP2 raw XY (TMP)", heading); row += 1
    ws_raw.write(row, 0, "t_min", hdr); ws_raw.write(row, 1, "FP2_plot", hdr)
    fp2_xy_start_excel = row + 2
    rcur = row + 1
    fp2_nonan = df_proc[~df_proc["FP2_plot"].isna()][["t_min", "FP2_plot"]]
    for _, rr in fp2_nonan.iterrows():
        ws_write_num_or_blank(ws_raw, rcur, 0, rr["t_min"], num)
        ws_write_num_or_blank(ws_raw, rcur, 1, rr["FP2_plot"], num)
        rcur += 1
    fp2_xy_end_excel = rcur
    row = rcur + 1

    # Raw XY helper for Flux (secondary axis)
    ws_raw.merge_range(row, 0, row, 3, "Section 1c — FP1 raw XY (Flux L/h)", heading); row += 1
    ws_raw.write(row, 0, "t_min", hdr); ws_raw.write(row, 1, "Q1_plot", hdr)
    q1_xy_start_excel = row + 2
    rcur = row + 1
    q1_nonan = df_proc[~df_proc["Q1_plot"].isna()][["t_min", "Q1_plot"]]
    for _, rr in q1_nonan.iterrows():
        ws_write_num_or_blank(ws_raw, rcur, 0, rr["t_min"], num)
        ws_write_num_or_blank(ws_raw, rcur, 1, rr["Q1_plot"], num)
        rcur += 1
    q1_xy_end_excel = rcur
    row = rcur + 1

    ws_raw.merge_range(row, 0, row, 3, "Section 1d — FP2 raw XY (Flux L/h)", heading); row += 1
    ws_raw.write(row, 0, "t_min", hdr); ws_raw.write(row, 1, "Q2_plot", hdr)
    q2_xy_start_excel = row + 2
    rcur = row + 1
    q2_nonan = df_proc[~df_proc["Q2_plot"].isna()][["t_min", "Q2_plot"]]
    for _, rr in q2_nonan.iterrows():
        ws_write_num_or_blank(ws_raw, rcur, 0, rr["t_min"], num)
        ws_write_num_or_blank(ws_raw, rcur, 1, rr["Q2_plot"], num)
        rcur += 1
    q2_xy_end_excel = rcur
    row = rcur + 1

    # Fit segments tables (for dTMP/dt charts)
    def write_fit_segments(caption, rows):
        nonlocal row
        ws_raw.merge_range(row, 0, row, 12, caption, heading); row += 1
        for c, h in enumerate(["t_start", "y_start", "t_end", "y_end", "x_mid"]): ws_raw.write(row, c, h, hdr)
        start_data = row + 1; cur = start_data
        start_rows_excel = []
        for (ts, ys, te, ye, xm) in rows:
            ws_write_num_or_blank(ws_raw, cur,   0, ts, num)
            ws_write_num_or_blank(ws_raw, cur,   1, ys, num)
            ws_write_num_or_blank(ws_raw, cur,   4, xm, num)
            ws_write_num_or_blank(ws_raw, cur+1, 0, te, num)
            ws_write_num_or_blank(ws_raw, cur+1, 1, ye, num)
            ws_write_num_or_blank(ws_raw, cur+1, 4, xm, num)
            start_rows_excel.append(cur + 1)
            cur += 2
        row = cur + 1
        return start_rows_excel

    fp1_start_rows_excel = write_fit_segments("Section 2 — FP1 fit segments (start/end rows)", meta["fit_rows_fp1"])
    fp2_start_rows_excel = write_fit_segments("Section 3 — FP2 fit segments (start/end rows)", meta["fit_rows_fp2"])

    # Label tables
    def write_label_table(caption, rows):
        nonlocal row
        ws_raw.merge_range(row, 0, row, 12, caption, heading); row += 1
        for c, h in enumerate(["x_mid", "y_label", "text"]): ws_raw.write(row, c, h, hdr)
        start = row + 1
        for i, (xm, yl, txt) in enumerate(rows):
            ws_write_num_or_blank(ws_raw, start + i, 0, xm, num)
            ws_write_num_or_blank(ws_raw, start + i, 1, yl, num)
            ws_raw.write_string(start + i, 2, txt, text_b)
        row = start + len(rows) + 1
        return start + 1  # Excel 1-based

    sl1_start_excel = write_label_table("Section 4 — FP1 slope labels (x_mid, y_label, text)", meta["slope_labels_fp1"])
    sl2_start_excel = write_label_table("Section 5 — FP2 slope labels (x_mid, y_label, text)", meta["slope_labels_fp2"])
    fl1_start_excel = write_label_table("Section 6 — FP1 flux labels (x_mid, y_label, text)",  meta["flux_labels_fp1"])
    fl2_start_excel = write_label_table("Section 7 — FP2 flux labels (x_mid, y_label, text)",  meta["flux_labels_fp2"])

    # Relax guidelines per chart
    ws_raw.merge_range(row, 0, row, 12, "Section 8a — FP1 relax guidelines (x_mid, y_low, y_high)", heading); row += 1
    for c, h in enumerate(["x_mid", "y_low", "y_high"]): ws_raw.write(row, c, h, hdr)
    rl1_start_excel = row + 2; cur = row + 1
    for xm in meta["relax_lines_x"]:
        ws_write_num_or_blank(ws_raw, cur,   0, xm, num); ws_write_num_or_blank(ws_raw, cur,   1, meta["y_min_plot_fp1"], num)
        ws_write_num_or_blank(ws_raw, cur+1, 0, xm, num); ws_write_num_or_blank(ws_raw, cur+1, 1, meta["y_max_plot_fp1"], num)
        cur += 2
    row = cur + 1

    ws_raw.merge_range(row, 0, row, 12, "Section 8b — FP2 relax guidelines (x_mid, y_low, y_high)", heading); row += 1
    for c, h in enumerate(["x_mid", "y_low", "y_high"]): ws_raw.write(row, c, h, hdr)
    rl2_start_excel = row + 2; cur = row + 1
    for xm in meta["relax_lines_x"]:
        ws_write_num_or_blank(ws_raw, cur,   0, xm, num); ws_write_num_or_blank(ws_raw, cur,   1, meta["y_min_plot_fp2"], num)
        ws_write_num_or_blank(ws_raw, cur+1, 0, xm, num); ws_write_num_or_blank(ws_raw, cur+1, 1, meta["y_max_plot_fp2"], num)
        cur += 2
    row = cur + 1

    # ---- raw_data (points used for regression) ----
    ws_rd = wb.add_worksheet("raw_data")
    ws_rd.freeze_panes(1, 0)
    ws_rd.set_column("A:H", 18)
    ws_rd.merge_range(0, 0, 0, 7, "Points used for regression (union of FP1/FP2)", heading)
    rd_headers = [TIME_COL, "t_min", FLUX_COL, FP1_COL, FP2_COL, "In_FP1", "In_FP2", "block_id"]
    for c, h in enumerate(rd_headers): ws_rd.write(1, c, h, hdr)

    df_full = meta["raw"]
    union_mask = pd.Series(False, index=df_full.index)
    for b_idx, blk in enumerate(meta["blocks"]):
        if is_relax_label(blk["label"]): continue
        idx_range = range(blk["start_idx"], blk["end_idx"] + 1)
        union_mask.iloc[list(idx_range)] = (meta["include_masks_fp1"][b_idx] | meta["include_masks_fp2"][b_idx]).values
    rd = df_full.loc[union_mask, [TIME_COL, "t_min", FLUX_COL, FP1_COL, FP2_COL, "block_id"]].copy()
    in_fp1 = pd.Series(False, index=df_full.index); in_fp2 = pd.Series(False, index=df_full.index)
    for b_idx, blk in enumerate(meta["blocks"]):
        if is_relax_label(blk["label"]): continue
        idx_range = range(blk["start_idx"], blk["end_idx"] + 1)
        in_fp1.iloc[list(idx_range)] = meta["include_masks_fp1"][b_idx].values
        in_fp2.iloc[list(idx_range)] = meta["include_masks_fp2"][b_idx].values
    rd["In_FP1"] = in_fp1.loc[rd.index].values; rd["In_FP2"] = in_fp2.loc[rd.index].values

    rrow = 2
    for _, rr in rd.iterrows():
        ws_rd.write_datetime(rrow, 0, rr[TIME_COL], text_b)
        ws_write_num_or_blank(ws_rd, rrow, 1, rr["t_min"], num)
        ws_rd.write_string(rrow, 2, str(rr[FLUX_COL]), text_b)
        ws_write_num_or_blank(ws_rd, rrow, 3, rr[FP1_COL], num)
        ws_write_num_or_blank(ws_rd, rrow, 4, rr[FP2_COL], num)
        ws_rd.write(rrow, 5, bool(rr["In_FP1"]), text_b)
        ws_rd.write(rrow, 6, bool(rr["In_FP2"]), text_b)
        ws_write_num_or_blank(ws_rd, rrow, 7, rr["block_id"], num)
        rrow += 1
    ws_rd.autofilter(1, 0, rrow-1, 7)

    # ---------------- Charts ----------------
    # Excel range helpers for raw TMP
    fp1_xy_x_rng = f"=Raw!$A${fp1_xy_start_excel}:$A${fp1_xy_end_excel}"
    fp1_xy_y_rng = f"=Raw!$B${fp1_xy_start_excel}:$B${fp1_xy_end_excel}"
    fp2_xy_x_rng = f"=Raw!$A${fp2_xy_start_excel}:$A${fp2_xy_end_excel}"
    fp2_xy_y_rng = f"=Raw!$B${fp2_xy_start_excel}:$B${fp2_xy_end_excel}"

    # Excel range helpers for Flux
    q1_xy_x_rng  = f"=Raw!$A${q1_xy_start_excel}:$A${q1_xy_end_excel}"
    q1_xy_y_rng  = f"=Raw!$B${q1_xy_start_excel}:$B${q1_xy_end_excel}"
    q2_xy_x_rng  = f"=Raw!$A${q2_xy_start_excel}:$A${q2_xy_end_excel}"
    q2_xy_y_rng  = f"=Raw!$B${q2_xy_start_excel}:$B${q2_xy_end_excel}"

    # Helper to add relax lines with colors, where one specific relax line can be red
    def add_relax_lines(chart, rl_start_excel, n_lines, red_idx):
        for i in range(n_lines):
            base_excel = rl_start_excel + 2*i
            x_rng = f"=Raw!$A${base_excel}:$A${base_excel+1}"
            y_rng = f"=Raw!$B${base_excel}:$B${base_excel+1}"
            color = "#FF0000" if (red_idx is not None and i == red_idx) else "#D3D3D3"
            chart.add_series({"categories": x_rng, "values": y_rng, "marker": {"type": "none"},
                              "line": {"dash_type": "dash", "color": color, "width": 1.25}})

    # ---- dTMP/dt charts ----
    cs1 = wb.add_chartsheet("dTMP_dt_FP1")
    ch1 = wb.add_chart({"type": "scatter", "subtype": "straight_with_markers"})
    ch1.set_title({"name": f"Critical flux test — {date_str_display} — TMP fouling time series with per-step fits — FP1",
                   "name_font": {"size": 16, "bold": True}})
    ch1.set_x_axis({"name": "Time (min)", "major_gridlines": {"visible": False},
                    "min": meta["x_min_fp1"], "max": meta["x_max_fp1"]})
    ch1.set_y_axis({"name": "TMP FP1 (mbar)", "min": meta["y_min_plot_fp1"], "max": meta["y_max_plot_fp1"],
                    "num_format": "0", "major_gridlines": {"visible": False}})
    ch1.set_legend({"none": True})
    ch1.add_series({"name": "TMP (FP1)", "categories": fp1_xy_x_rng, "values": fp1_xy_y_rng,
                    "marker": {"type": "circle", "size": 4}, "line": {"none": True}})
    for r0_excel in fp1_start_rows_excel:
        x_rng = f"=Raw!$A${r0_excel}:$A${r0_excel+1}"
        y_rng = f"=Raw!$B${r0_excel}:$B${r0_excel+1}"
        ch1.add_series({"categories": x_rng, "values": y_rng, "marker": {"type": "none"}, "line": {"width": 1.25}})
    for i in range(len(meta["slope_labels_fp1"])):
        rlab_excel = sl1_start_excel + i
        x_cell = f"=Raw!$A${rlab_excel}"; y_cell = f"=Raw!$B${rlab_excel}"; name = f"=Raw!$C${rlab_excel}"
        ch1.add_series({"name": name, "categories": x_cell, "values": y_cell, "marker": {"type": "none"},
                        "data_labels": {"series_name": True, "position": "above", "font": {"size": 9}},
                        "line": {"none": True}})
    for i in range(len(meta["flux_labels_fp1"])):
        rlab_excel = fl1_start_excel + i
        x_cell = f"=Raw!$A${rlab_excel}"; y_cell = f"=Raw!$B${rlab_excel}"; name = f"=Raw!$C${rlab_excel}"
        ch1.add_series({"name": name, "categories": x_cell, "values": y_cell, "marker": {"type": "none"},
                        "data_labels": {"series_name": True, "position": "above", "font": {"size": 9}},
                        "line": {"none": True}})

    add_relax_lines(ch1, rl1_start_excel, len(meta["relax_lines_x"]), meta["crit_relax_idx_fp1"])
    cs1.set_chart(ch1)

    cs2 = wb.add_chartsheet("dTMP_dt_FP2")
    ch2 = wb.add_chart({"type": "scatter", "subtype": "straight_with_markers"})
    ch2.set_title({"name": f"Critical flux test — {date_str_display} — TMP fouling time series with per-step fits — FP2",
                   "name_font": {"size": 16, "bold": True}})
    ch2.set_x_axis({"name": "Time (min)", "major_gridlines": {"visible": False},
                    "min": meta["x_min_fp2"], "max": meta["x_max_fp2"]})
    ch2.set_y_axis({"name": "TMP FP2 (mbar)", "min": meta["y_min_plot_fp2"], "max": meta["y_max_plot_fp2"],
                    "num_format": "0", "major_gridlines": {"visible": False}})
    ch2.set_legend({"none": True})
    ch2.add_series({"name": "TMP (FP2)", "categories": fp2_xy_x_rng, "values": fp2_xy_y_rng,
                    "marker": {"type": "circle", "size": 4}, "line": {"none": True}})
    for r0_excel in fp2_start_rows_excel:
        x_rng = f"=Raw!$A${r0_excel}:$A${r0_excel+1}"
        y_rng = f"=Raw!$B${r0_excel}:$B${r0_excel+1}"
        ch2.add_series({"categories": x_rng, "values": y_rng, "marker": {"type": "none"}, "line": {"width": 1.25}})
    for i in range(len(meta["slope_labels_fp2"])):
        rlab_excel = sl2_start_excel + i
        x_cell = f"=Raw!$A${rlab_excel}"; y_cell = f"=Raw!$B${rlab_excel}"; name = f"=Raw!$C${rlab_excel}"
        ch2.add_series({"name": name, "categories": x_cell, "values": y_cell, "marker": {"type": "none"},
                        "data_labels": {"series_name": True, "position": "above", "font": {"size": 9}},
                        "line": {"none": True}})
    for i in range(len(meta["flux_labels_fp2"])):
        rlab_excel = fl2_start_excel + i
        x_cell = f"=Raw!$A${rlab_excel}"; y_cell = f"=Raw!$B${rlab_excel}"; name = f"=Raw!$C${rlab_excel}"
        ch2.add_series({"name": name, "categories": x_cell, "values": y_cell, "marker": {"type": "none"},
                        "data_labels": {"series_name": True, "position": "above", "font": {"size": 9}},
                        "line": {"none": True}})

    add_relax_lines(ch2, rl2_start_excel, len(meta["relax_lines_x"]), meta["crit_relax_idx_fp2"])
    cs2.set_chart(ch2)

    # ---- Dual-axis TMP+Flux charts ----
    # FP1
    cs3 = wb.add_chartsheet("TMP_Flux_FP1")
    ch3 = wb.add_chart({"type": "scatter", "subtype": "straight_with_markers"})
    ch3.set_title({"name": f"Critical flux test — {date_str_display} — TMP and permeate flow vs. time — FP1",
                   "name_font": {"size": 16, "bold": True}})
    ch3.set_x_axis({"name": "Time (min)", "major_gridlines": {"visible": False},
                    "min": meta["x_min_fp1"], "max": meta["x_max_fp1"]})
    ch3.set_y_axis({"name": "TMP FP1 (mbar)", "min": meta["y_min_plot_fp1"], "max": meta["y_max_plot_fp1"],
                    "num_format": "0", "major_gridlines": {"visible": False}})
    ch3.set_y2_axis({"name": "Permeate flow (L/h)", "min": 0, "max": meta["y2_max_plot_fp1"],
                     "num_format": "0", "major_gridlines": {"visible": False}})
    ch3.set_legend({"none": True})
    ch3.add_series({"name": "TMP (FP1)", "categories": fp1_xy_x_rng, "values": fp1_xy_y_rng,
                    "marker": {"type": "circle", "size": 4}, "line": {"none": True}})
    ch3.add_series({"name": "Flux (L/h, FP1)", "categories": q1_xy_x_rng, "values": q1_xy_y_rng,
                    "marker": {"type": "none"}, "line": {"width": 1.25}, "y2_axis": True})
    for i in range(len(meta["flux_labels_fp1"])):
        rlab_excel = fl1_start_excel + i
        x_cell = f"=Raw!$A${rlab_excel}"; y_cell = f"=Raw!$B${rlab_excel}"; name = f"=Raw!$C${rlab_excel}"
        ch3.add_series({"name": name, "categories": x_cell, "values": y_cell, "marker": {"type": "none"},
                        "data_labels": {"series_name": True, "position": "above", "font": {"size": 9}},
                        "line": {"none": True}})
    add_relax_lines(ch3, rl1_start_excel, len(meta["relax_lines_x"]), meta["crit_relax_idx_fp1"])
    cs3.set_chart(ch3)

    # FP2
    cs4 = wb.add_chartsheet("TMP_Flux_FP2")
    ch4 = wb.add_chart({"type": "scatter", "subtype": "straight_with_markers"})
    ch4.set_title({"name": f"Critical flux test — {date_str_display} — TMP and permeate flow vs. time — FP2",
                   "name_font": {"size": 16, "bold": True}})
    ch4.set_x_axis({"name": "Time (min)", "major_gridlines": {"visible": False},
                    "min": meta["x_min_fp2"], "max": meta["x_max_fp2"]})
    ch4.set_y_axis({"name": "TMP FP2 (mbar)", "min": meta["y_min_plot_fp2"], "max": meta["y_max_plot_fp2"],
                    "num_format": "0", "major_gridlines": {"visible": False}})
    ch4.set_y2_axis({"name": "Permeate flow (L/h)", "min": 0, "max": meta["y2_max_plot_fp2"],
                     "num_format": "0", "major_gridlines": {"visible": False}})
    ch4.set_legend({"none": True})
    ch4.add_series({"name": "TMP (FP2)", "categories": fp2_xy_x_rng, "values": fp2_xy_y_rng,
                    "marker": {"type": "circle", "size": 4}, "line": {"none": True}})
    ch4.add_series({"name": "Flux (L/h, FP2)", "categories": q2_xy_x_rng, "values": q2_xy_y_rng,
                    "marker": {"type": "none"}, "line": {"width": 1.25}, "y2_axis": True})
    for i in range(len(meta["flux_labels_fp2"])):
        rlab_excel = fl2_start_excel + i
        x_cell = f"=Raw!$A${rlab_excel}"; y_cell = f"=Raw!$B${rlab_excel}"; name = f"=Raw!$C${rlab_excel}"
        ch4.add_series({"name": name, "categories": x_cell, "values": y_cell, "marker": {"type": "none"},
                        "data_labels": {"series_name": True, "position": "above", "font": {"size": 9}},
                        "line": {"none": True}})
    add_relax_lines(ch4, rl2_start_excel, len(meta["relax_lines_x"]), meta["crit_relax_idx_fp2"])
    cs4.set_chart(ch4)

    wb.close()
    print("Workbook written:", xlsx_path)

def main():
    os.makedirs(OUTDIR, exist_ok=True)
    df = read_excel_data()
    write_workbook(df)

if __name__ == "__main__":
    main()
