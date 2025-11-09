import warnings
import re
from math import ceil, floor
from pathlib import Path
from typing import List, Dict, Tuple
from collections import defaultdict

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from pandas.plotting import scatter_matrix

import scipy.stats as stats
import statsmodels.api as sm
import statsmodels.formula.api as smf

from openpyxl import load_workbook

# ------------------ USER SETTINGS ------------------
EXCEL_PATH = r"C:\Users\rajta\Desktop\Master's Thesis Materials\Experimental Data\Critical Flux Test\Critical_Flux_Hysteresis.xlsx"
SHEET_NAME = 0   # 0 for first sheet or a string sheet name
OUTPUT_XLSX = None  # If None -> input name + '_graphs.xlsx'

# Visual options
FP_MARKER_TYPE = 'square'   # ensure FP1 and FP2 both use squares
MLSS_MARKER_TYPE = 'star'
MARKER_SIZE  = 7
LINE_WIDTH   = 1.9
IMG_DPI      = 220
MLSS_COLOR   = '#8B4513'  # SaddleBrown
# ---------------------------------------------------

def _coerce_numeric(series: pd.Series) -> pd.Series:
    def extract_first_number(x):
        if pd.isna(x):
            return np.nan
        if isinstance(x, (int, float, np.integer, np.floating)):
            return float(x)
        s = str(x).strip().replace(',', '.')
        m = re.search(r'[-+]?\d*\.?\d+(?:[eE][-+]?\d+)?', s)
        return float(m.group()) if m else np.nan
    return series.apply(extract_first_number)

def _safe_date_label(x) -> str:
    s = "" if pd.isna(x) else str(x)
    parsed = pd.to_datetime(s, dayfirst=True, errors="coerce")
    return parsed.strftime("%Y-%m-%d") if not pd.isna(parsed) else s.strip()

def _extract_aeration(header_txt: str) -> str:
    if not isinstance(header_txt, str):
        header_txt = "" if pd.isna(header_txt) else str(header_txt)
    s = header_txt.lower()
    m = re.search(r'(\d{1,3})\s*n?m3\s*/?\s*h', s)
    if m:
        return f"{m.group(1)} Nm3/h"
    m2 = re.search(r'(?<!\d)(\d{1,3})(?!\d)', s)
    if m2:
        return f"{m2.group(1)} Nm3/h"
    return header_txt.strip()

def _extract_aeration_number(header_txt: str) -> float:
    s = str(header_txt) if not pd.isna(header_txt) else ""
    m = re.search(r'(\d{1,3})', s)
    return float(m.group(1)) if m else np.nan

def _round5_up(x):   return int(5 * ceil(x/5))

def parse_excel_blocks(path: Path, sheet):
    df_raw = pd.read_excel(path, sheet_name=sheet, header=None, engine="openpyxl")
    date_row   = df_raw.iloc[0].ffill()
    header_row = df_raw.iloc[1]

    start_cols = [i for i, v in enumerate(header_row.tolist())
                  if isinstance(v, str) and v.strip().lower() == 'flux']
    if not start_cols:
        start_cols = [i for i, v in enumerate(header_row.tolist())
                      if isinstance(v, str) and ('flux' in v.lower())]
    if not start_cols:
        raise RuntimeError("No 'Flux' headers found in Row 2.")

    blocks = []
    for c in start_cols:
        cols = [c, c+1, c+2, c+3]
        cols = [x for x in cols if x < df_raw.shape[1]]
        block = df_raw.iloc[2:, cols].copy()
        if block.dropna(how='all').empty:
            continue
        block.columns = ["Flux_LMH", "TMP_FP1_mbar", "TMP_FP2_mbar", "MLSS_mgL"][:len(cols)]
        for col in block.columns:
            block[col] = _coerce_numeric(block[col])
        block = block[~block["Flux_LMH"].isna()].reset_index(drop=True)

        date_label = _safe_date_label(date_row.iloc[c])
        fp1_header = str(header_row.iloc[c+1]) if (c+1) < len(header_row) else "FP1"
        fp2_header = str(header_row.iloc[c+2]) if (c+2) < len(header_row) else "FP2"
        air1 = _extract_aeration(fp1_header)
        air2 = _extract_aeration(fp2_header)

        blocks.append({"date": date_label, "df": block,
                       "fp1_label": fp1_header, "fp2_label": fp2_header,
                       "air1": air1, "air2": air2,
                       "start_col": c})
    return blocks, df_raw

def _arrow_img_fp12_with_mlss(x, y1, y2, y_mlss, label1, label2, date_label, out_png):
    if len(x) == 0 or np.all(np.isnan(x)): return
    xmax = _round5_up(float(np.nanmax(x))) + 5
    fig, ax1 = plt.subplots(figsize=(9,6))
    ax1.plot(x, y1, marker='s', linewidth=1.5, label=label1)  # squares for FP1
    for i in range(len(x)-1):
        if not (np.isnan(x[i]) or np.isnan(y1[i]) or np.isnan(x[i+1]) or np.isnan(y1[i+1])):
            ax1.annotate("", xy=(x[i+1], y1[i+1]), xytext=(x[i], y1[i]),
                         arrowprops=dict(arrowstyle="->", lw=0.8))
    ax1.plot(x, y2, marker='s', linewidth=1.5, label=label2)  # squares for FP2
    for i in range(len(x)-1):
        if not (np.isnan(x[i]) or np.isnan(y2[i]) or np.isnan(x[i+1]) or np.isnan(y2[i+1])):
            ax1.annotate("", xy=(x[i+1], y2[i+1]), xytext=(x[i], y2[i]),
                         arrowprops=dict(arrowstyle="->", lw=0.8))
    ax2 = ax1.twinx()
    ax2.plot(x, y_mlss, marker='*', linewidth=1.5, color=MLSS_COLOR, label="MLSS (mg/L)",
             alpha=0.95, linestyle='--')
    for i in range(len(x)-1):
        if not (np.isnan(x[i]) or np.isnan(y_mlss[i]) or np.isnan(x[i+1]) or np.isnan(y_mlss[i+1])):
            ax2.annotate("", xy=(x[i+1], y_mlss[i+1]), xytext=(x[i], y_mlss[i]),
                         arrowprops=dict(arrowstyle="->", lw=0.8, color=MLSS_COLOR))
    ax1.set_title(f"Hysteresis Loops of TMP and MLSS – FP1 & FP2 ({date_label})")
    ax1.set_xlabel("Flux (LMH)"); ax1.set_ylabel("TMP (mbar)"); ax2.set_ylabel("MLSS (mg/L)")
    ax1.grid(True, linestyle="--", linewidth=0.5, alpha=0.6)
    ax1.set_xlim(left=0, right=xmax); ax1.set_xticks(list(range(0, int(xmax)+1, 5)))
    fig.tight_layout(); fig.savefig(out_png, dpi=IMG_DPI, bbox_inches="tight"); plt.close(fig)

def _arrow_img_single_with_mlss(x, y_tmp, y_mlss, label_tmp, date_label, out_png):
    if len(x) == 0 or np.all(np.isnan(x)): return
    xmax = _round5_up(float(np.nanmax(x))) + 5
    fig, ax1 = plt.subplots(figsize=(9,6))
    ax1.plot(x, y_tmp, marker='s', linewidth=1.5, label=label_tmp)  # squares
    for i in range(len(x)-1):
        if not (np.isnan(x[i]) or np.isnan(y_tmp[i]) or np.isnan(x[i+1]) or np.isnan(y_tmp[i+1])):
            ax1.annotate("", xy=(x[i+1], y_tmp[i+1]), xytext=(x[i], y_tmp[i]),
                         arrowprops=dict(arrowstyle="->", lw=0.8))
    ax2 = ax1.twinx()
    ax2.plot(x, y_mlss, marker='*', linewidth=1.5, color=MLSS_COLOR, label="MLSS (mg/L)",
             alpha=0.95, linestyle='--')
    for i in range(len(x)-1):
        if not (np.isnan(x[i]) or np.isnan(y_mlss[i]) or np.isnan(x[i+1]) or np.isnan(y_mlss[i+1])):
            ax2.annotate("", xy=(x[i+1], y_mlss[i+1]), xytext=(x[i], y_mlss[i]),
                         arrowprops=dict(arrowstyle="->", lw=0.8, color=MLSS_COLOR))
    ax1.set_title(f"Hysteresis Loop of TMP and MLSS – {label_tmp} ({date_label})")
    ax1.set_xlabel("Flux (LMH)"); ax1.set_ylabel("TMP (mbar)"); ax2.set_ylabel("MLSS (mg/L)")
    ax1.grid(True, linestyle="--", linewidth=0.5, alpha=0.6)
    ax1.set_xlim(left=0, right=xmax); ax1.set_xticks(list(range(0, int(xmax)+1, 5)))
    fig.tight_layout(); fig.savefig(out_png, dpi=IMG_DPI, bbox_inches="tight"); plt.close(fig)

def _collect_series_by_aeration(blocks: List[Dict]):
    groups = defaultdict(list)
    for blk in blocks:
        date = blk["date"]
        x = blk["df"]["Flux_LMH"].to_numpy()
        y1 = blk["df"]["TMP_FP1_mbar"].to_numpy()
        y2 = blk["df"]["TMP_FP2_mbar"].to_numpy()
        groups[blk["air1"]].append((f"{date} FP1", x, y1))
        groups[blk["air2"]].append((f"{date} FP2", x, y2))
    return groups

def _save_group_image(groups, out_dir: Path):
    paths = {}
    for air, series in groups.items():
        if not series: continue
        all_x = np.concatenate([s[1] for s in series if len(s[1])])
        if all_x.size == 0: continue
        xmax = _round5_up(float(np.nanmax(all_x))) + 5
        fig, ax = plt.subplots(figsize=(9,6))
        for label, x, y in series:
            ax.scatter(x, y, label=label, marker='s')  # squares
            ax.plot(x, y, linewidth=1.5)
            for i in range(len(x)-1):
                if not (np.isnan(x[i]) or np.isnan(y[i]) or np.isnan(x[i+1]) or np.isnan(y[i+1])):
                    ax.annotate("", xy=(x[i+1], y[i+1]), xytext=(x[i], y[i]),
                                arrowprops=dict(arrowstyle="->", lw=0.8))
        ax.set_title(f"Comparative Hysteresis Loops by Aeration – {air}")
        ax.set_xlabel("Flux (LMH)"); ax.set_ylabel("TMP (mbar)")
        ax.grid(True, linestyle="--", linewidth=0.5, alpha=0.6)
        ax.set_xlim(left=0, right=xmax); ax.set_xticks(list(range(0, int(xmax)+1, 5)))
        ax.legend(loc="best", fontsize=9, ncol=1)
        fig.tight_layout()
        png_path = out_dir / f"group_{air.replace(' ', '').replace('/', '')}.png"
        fig.savefig(png_path, dpi=IMG_DPI, bbox_inches="tight"); plt.close(fig)
        paths[air] = png_path
    return paths

def _save_grand_summary_image(blocks: List[Dict], out_png: Path, exclude_date: str = None):
    series = []
    for blk in blocks:
        if exclude_date and blk["date"] == exclude_date:
            continue
        date = blk["date"]
        x = blk["df"]["Flux_LMH"].to_numpy()
        y1 = blk["df"]["TMP_FP1_mbar"].to_numpy()
        y2 = blk["df"]["TMP_FP2_mbar"].to_numpy()
        series.append((f"{date} FP1 ({blk['air1']})", x, y1, 's'))
        series.append((f"{date} FP2 ({blk['air2']})", x, y2, 's'))
    if not series: return
    all_x = np.concatenate([s[1] for s in series if len(s[1])])
    if all_x.size == 0: return
    xmax = _round5_up(float(np.nanmax(all_x))) + 5
    fig, ax = plt.subplots(figsize=(10,7))
    for label, x, y, mk in series:
        ax.plot(x, y, marker=mk, linewidth=1.4, label=label)
        for i in range(len(x)-1):
            if not (np.isnan(x[i]) or np.isnan(y[i]) or np.isnan(x[i+1]) or np.isnan(y[i+1])):
                ax.annotate("", xy=(x[i+1], y[i+1]), xytext=(x[i], y[i]),
                            arrowprops=dict(arrowstyle="->", lw=0.8))
    title = "Overall Hysteresis Loop Map – All Days (FP1 & FP2)"
    if exclude_date:
        title = f"Filtered Hysteresis Map – Excluding {exclude_date} (FP1 & FP2)"
    ax.set_title(title); ax.set_xlabel("Flux (LMH)"); ax.set_ylabel("TMP (mbar)")
    ax.grid(True, linestyle="--", linewidth=0.5, alpha=0.6)
    ax.set_xlim(left=0, right=xmax); ax.set_xticks(list(range(0, int(xmax)+1, 5)))
    ax.legend(loc="best", fontsize=8, ncol=2)
    fig.tight_layout(); fig.savefig(out_png, dpi=IMG_DPI, bbox_inches="tight"); plt.close(fig)

def _save_correlation_heatmap(df_vars: pd.DataFrame, title: str, out_png: Path):
    corr = df_vars.corr(numeric_only=True)
    if corr.empty or corr.shape[0] < 2:
        return
    fig, ax = plt.subplots(figsize=(6,5))
    cax = ax.imshow(corr, aspect='auto')
    ax.set_xticks(range(len(corr.columns))); ax.set_yticks(range(len(corr.index)))
    ax.set_xticklabels(corr.columns, rotation=45, ha='right'); ax.set_yticklabels(corr.index)
    ax.set_title(title); fig.colorbar(cax, ax=ax, fraction=0.046, pad=0.04)
    fig.tight_layout(); fig.savefig(out_png, dpi=IMG_DPI, bbox_inches="tight"); plt.close(fig)

def _save_pairplot(df_vars: pd.DataFrame, title: str, out_png: Path):
    if df_vars.shape[0] < 2:
        return
    axarr = scatter_matrix(df_vars, figsize=(8,8), diagonal='hist')
    plt.suptitle(title, y=0.92)
    plt.tight_layout(); plt.savefig(out_png, dpi=IMG_DPI, bbox_inches="tight"); plt.close()

def _compile_long_ascending(blocks: List[Dict]) -> pd.DataFrame:
    rows = []
    all_dates = [blk["date"] for blk in blocks]
    parsed_dates = pd.to_datetime(all_dates, errors="coerce")
    baseline = parsed_dates.min()

    for blk, dt in zip(blocks, parsed_dates):
        if pd.isna(dt):
            continue
        df = blk["df"].copy()
        flux = df["Flux_LMH"].to_numpy(dtype=float)
        if flux.size == 0 or np.all(np.isnan(flux)):
            continue
        imax = int(np.nanargmax(flux))
        asc_df = df.iloc[:imax+1].copy()

        age_days = int((dt - baseline).days) if pd.notna(baseline) else 0
        aer1_num = _extract_aeration_number(blk["air1"])
        aer2_num = _extract_aeration_number(blk["air2"])

        for _, r in asc_df.iterrows():
            rows.append({
                "Date": dt.strftime("%Y-%m-%d"),
                "Membrane_Age_Days": age_days,
                "FP": "FP1",
                "Flux_LMH": r["Flux_LMH"],
                "TMP_mbar": r["TMP_FP1_mbar"],
                "Aeration_Nm3h": aer1_num,
                "MLSS_mgL": r["MLSS_mgL"],
            })
        for _, r in asc_df.iterrows():
            rows.append({
                "Date": dt.strftime("%Y-%m-%d"),
                "Membrane_Age_Days": age_days,
                "FP": "FP2",
                "Flux_LMH": r["Flux_LMH"],
                "TMP_mbar": r["TMP_FP2_mbar"],
                "Aeration_Nm3h": aer2_num,
                "MLSS_mgL": r["MLSS_mgL"],
            })
    long_df = pd.DataFrame(rows)
    for c in ["Flux_LMH", "TMP_mbar", "Aeration_Nm3h", "MLSS_mgL", "Membrane_Age_Days"]:
        long_df[c] = pd.to_numeric(long_df[c], errors="coerce")
    return long_df.dropna(subset=["Flux_LMH", "TMP_mbar"])

def _corr_with_p(a, b) -> Tuple[float, float, int]:
    a = pd.to_numeric(a, errors="coerce")
    b = pd.to_numeric(b, errors="coerce")
    mask = a.notna() & b.notna()
    a = a[mask]; b = b[mask]
    n = len(a)
    if n < 3 or a.nunique() < 2 or b.nunique() < 2:
        return np.nan, np.nan, n
    r, p = stats.pearsonr(a, b)
    return r, p, n

def _per_flux_correlations(long_df: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for fp, gfp in long_df.groupby("FP"):
        for flux, gflux in gfp.groupby("Flux_LMH"):
            r_aer, p_aer, n = _corr_with_p(gflux["TMP_mbar"], gflux["Aeration_Nm3h"])
            r_mlss, p_mlss, _ = _corr_with_p(gflux["TMP_mbar"], gflux["MLSS_mgL"])
            r_age, p_age, _ = _corr_with_p(gflux["TMP_mbar"], gflux["Membrane_Age_Days"])
            rows.append({
                "FP": fp, "Flux_LMH": flux, "N_points": n,
                "r_TMP_vs_Aeration": r_aer, "p_TMP_vs_Aeration": p_aer,
                "r_TMP_vs_MLSS": r_mlss, "p_TMP_vs_MLSS": p_mlss,
                "r_TMP_vs_AgeDays": r_age, "p_TMP_vs_AgeDays": p_age,
            })
    return pd.DataFrame(rows).sort_values(["FP","Flux_LMH"]).reset_index(drop=True)

def _fit_mixed_or_cluster_ols(formula: str, data: pd.DataFrame, group_col: str) -> Tuple[pd.DataFrame, str, float, float, int]:
    df = data.dropna().copy()
    N = len(df)
    if N < 5 or df[group_col].nunique() < 2:
        return pd.DataFrame(), "insufficient_data", np.nan, np.nan, N
    for col in df.columns:
        if col not in ["CF_LMH","TMP_mbar","Date","FP"] and pd.api.types.is_numeric_dtype(df[col]):
            df[col] = df[col] - df[col].mean()
    method = "MixedLM"; aic = np.nan; bic = np.nan; coef_df = None
    with warnings.catch_warnings(record=True) as wlist:
        warnings.simplefilter("always")
        try:
            md = smf.mixedlm(formula, data=df, groups=df[group_col])
            m = md.fit(method='lbfgs', reml=True, maxiter=200, disp=False)
            singular = any("covariance is singular" in str(w.message).lower() for w in wlist)
            if singular:
                raise RuntimeError("Singular RE covariance; fallback to cluster-robust OLS.")
            params = m.params; bse = m.bse
            zvals = params / bse
            pvals = 2 * (1 - stats.norm.cdf(np.abs(zvals)))
            ci = m.conf_int()
            coef_df = pd.DataFrame({
                "term": params.index, "coef": params.values,
                "std_err": bse.values, "z_or_t": zvals.values,
                "p_value": pvals, "ci_low": ci[0].values, "ci_high": ci[1].values
            })
            aic = getattr(m, "aic", np.nan); bic = getattr(m, "bic", np.nan)
        except Exception:
            method = "OLS_cluster"
            ols = smf.ols(formula, data=df).fit(cov_type="cluster", cov_kwds={"groups": df[group_col]})
            params = ols.params; bse = ols.bse; tvals = ols.tvalues; pvals = ols.pvalues; ci = ols.conf_int()
            coef_df = pd.DataFrame({
                "term": params.index, "coef": params.values,
                "std_err": bse.values, "z_or_t": tvals.values,
                "p_value": pvals.values if hasattr(pvals, "values") else np.array(pvals),
                "ci_low": ci[0].values, "ci_high": ci[1].values
            })
            aic = getattr(ols, "aic", np.nan); bic = getattr(ols, "bic", np.nan)
    return coef_df, method, aic, bic, N

def fit_models_per_fp(long_df: pd.DataFrame) -> Dict[str, Dict[str, dict]]:
    out = {}
    for fp, g in long_df.groupby("FP"):
        sub = g.dropna(subset=["TMP_mbar","Aeration_Nm3h","MLSS_mgL","Membrane_Age_Days","Flux_LMH","Date"]).copy()
        modelA = "TMP_mbar ~ Aeration_Nm3h + MLSS_mgL + Membrane_Age_Days + Flux_LMH"
        modelB = "TMP_mbar ~ Aeration_Nm3h * Flux_LMH + MLSS_mgL + Membrane_Age_Days"
        coefsA, methodA, aicA, bicA, nA = _fit_mixed_or_cluster_ols(modelA, sub, "Date")
        coefsB, methodB, aicB, bicB, nB = _fit_mixed_or_cluster_ols(modelB, sub, "Date")
        out[fp] = {"ModelA": {"coefs": coefsA, "method": methodA, "AIC": aicA, "BIC": bicA, "N": nA},
                   "ModelB": {"coefs": coefsB, "method": methodB, "AIC": aicB, "BIC": bicB, "N": nB},
                   "data": sub}
    return out

def plot_tmp_vs_flux_colored_aer(long_df: pd.DataFrame, fp: str, out_png: Path):
    sub = long_df[long_df["FP"] == fp].dropna(subset=["TMP_mbar","Flux_LMH","Aeration_Nm3h"])
    if sub.empty: return
    fig, ax = plt.subplots(figsize=(8.5,6))
    sc = ax.scatter(sub["Flux_LMH"], sub["TMP_mbar"], c=sub["Aeration_Nm3h"], cmap="viridis", marker='s')
    ax.plot([], [], ' ', label="Color = Aeration (Nm3/h)")
    ax.set_title(f"TMP vs Flux colored by Aeration – {fp} (ascending only)")
    ax.set_xlabel("Flux (LMH)"); ax.set_ylabel("TMP (mbar)")
    ax.grid(True, linestyle="--", linewidth=0.5, alpha=0.6)
    cbar = plt.colorbar(sc, ax=ax); cbar.set_label("Aeration (Nm3/h)")
    fig.tight_layout(); fig.savefig(out_png, dpi=IMG_DPI, bbox_inches="tight"); plt.close(fig)

def plot_tmp_vs_aeration_at_flux_levels(model_info: dict, fp: str, out_png: Path):
    coefs = model_info["ModelB"]["coefs"]
    if coefs is None or coefs.empty: return
    data = model_info["data"]
    if data.empty: return
    mlss_mean = 0.0; age_mean = 0.0
    A_min, A_max = np.nanmin(data["Aeration_Nm3h"]), np.nanmax(data["Aeration_Nm3h"])
    if not np.isfinite(A_min) or not np.isfinite(A_max) or A_min == A_max:
        A_min, A_max = -2.0, 2.0
    A_grid = np.linspace(A_min, A_max, 60)
    F = data["Flux_LMH"]
    F_levels = np.quantile(F, [0.0, 0.5, 1.0])
    params = dict(zip(coefs["term"], coefs["coef"]))
    def predict_tmp(a, f):
        b0   = params.get("Intercept", 0.0)
        bA   = params.get("Aeration_Nm3h", 0.0)
        bF   = params.get("Flux_LMH", 0.0)
        bAxF = params.get("Aeration_Nm3h:Flux_LMH", 0.0)
        bM   = params.get("MLSS_mgL", 0.0)
        bAge = params.get("Membrane_Age_Days", 0.0)
        return b0 + bA*a + bF*f + bAxF*(a*f) + bM*mlss_mean + bAge*age_mean
    fig, ax = plt.subplots(figsize=(8.5,6))
    for fl in F_levels:
        y = [predict_tmp(a, fl) for a in A_grid]
        ax.plot(A_grid, y, label=f"Flux = {fl:.2f} (centered)")
    ax.set_title(f"Predicted TMP vs Aeration (Model B) – {fp}")
    ax.set_xlabel("Aeration (Nm3/h, centered)"); ax.set_ylabel("Predicted TMP (mbar)")
    ax.grid(True, linestyle="--", linewidth=0.5, alpha=0.6); ax.legend(loc="best")
    fig.tight_layout(); fig.savefig(out_png, dpi=IMG_DPI, bbox_inches="tight"); plt.close(fig)

# ---------- Robust red cell detection (fgColor/start/end/bg + indexed + rgb variants) ----------
def _is_red(fill) -> bool:
    try:
        candidates = [getattr(fill, 'fgColor', None),
                      getattr(fill, 'start_color', None),
                      getattr(fill, 'end_color', None),
                      getattr(fill, 'bgColor', None)]
        for c in candidates:
            if c is None:
                continue
            rgb = getattr(c, 'rgb', None)
            if rgb:
                R = str(rgb).upper()
                if R.endswith('FF0000') or R in ('FFFF0000', 'FF0000', '00FF0000'):
                    return True
            idx = getattr(c, 'indexed', None)
            if idx is not None:
                try:
                    if int(idx) in (10,):  # Excel's standard red index
                        return True
                except Exception:
                    pass
    except Exception:
        return False
    return False

def extract_cf_points_from_red(path: Path, sheet) -> List[Dict]:
    wb = load_workbook(filename=str(path), data_only=True)
    if isinstance(sheet, int):
        ws = wb.worksheets[sheet]
    else:
        ws = wb[sheet]

    start_cols = []
    for col in range(1, ws.max_column+1):
        v = ws.cell(row=2, column=col).value
        if isinstance(v, str) and ('flux' == v.strip().lower() or 'flux' in v.strip().lower()):
            start_cols.append(col)

    cf_rows: List[Dict] = []
    for c in start_cols:
        date_cell = ws.cell(row=1, column=c)
        date_label = _safe_date_label(date_cell.value)
        fp1_header = ws.cell(row=2, column=c+1).value
        fp2_header = ws.cell(row=2, column=c+2).value
        air1 = _extract_aeration(fp1_header if fp1_header is not None else "FP1")
        air2 = _extract_aeration(fp2_header if fp2_header is not None else "FP2")
        air1_num = _extract_aeration_number(air1)
        air2_num = _extract_aeration_number(air2)

        for fp_col, fp_name, air_num in [(c+1,'FP1',air1_num),(c+2,'FP2',air2_num)]:
            for r in range(3, ws.max_row+1):
                cell = ws.cell(row=r, column=fp_col)
                if cell.value is None:
                    continue
                try:
                    is_red = _is_red(cell.fill)
                except Exception:
                    is_red = False
                if is_red:
                    flux_cell = ws.cell(row=r, column=c)
                    try:
                        cf_val = float(str(flux_cell.value).replace(',','.'))
                    except Exception:
                        cf_val = np.nan
                    if not np.isnan(cf_val):
                        cf_rows.append({
                            'Date': date_label,
                            'FP': fp_name,
                            'Aeration_Nm3h': air_num,
                            'CF_LMH': cf_val
                        })
                    break
    return cf_rows

def write_output_excel(blocks: List[Dict], raw_df: pd.DataFrame, out_xlsx: Path, in_path: Path):
    assets_dir = out_xlsx.parent / (out_xlsx.stem + "_assets")
    assets_dir.mkdir(parents=True, exist_ok=True)

    # Summary assets (restore v5-like behavior)
    groups = _collect_series_by_aeration(blocks)
    group_pngs = _save_group_image(groups, assets_dir)
    grand_img_path = assets_dir / "grand_summary.png"
    _save_grand_summary_image(blocks, grand_img_path)
    filtered_grand_img_path = assets_dir / "grand_summary_excl_2025-06-03.png"
    _save_grand_summary_image(blocks, filtered_grand_img_path, exclude_date="2025-06-03")

    with pd.ExcelWriter(out_xlsx, engine="xlsxwriter") as writer:
        wb = writer.book

        # Sheet 1: Raw
        raw_df.to_excel(writer, sheet_name="Raw_Imported", index=False, header=False)

        # Per-day sheets with interactive charts + arrow images
        for blk in blocks:
            date_lbl = blk["date"] or "Day"
            fp1_lbl = blk["fp1_label"]; fp2_lbl = blk["fp2_label"]
            sheet_name = str(date_lbl)[:31] if str(date_lbl) else "Day"
            base = sheet_name; n = 1
            while sheet_name in writer.sheets:
                sheet_name = (base[:28] + f"_{n}") if len(base) > 28 else f"{base}_{n}"; n += 1

            df = blk["df"][["Flux_LMH","TMP_FP1_mbar","TMP_FP2_mbar","MLSS_mgL"]].copy().reset_index(drop=True)
            df.to_excel(writer, sheet_name=sheet_name, index=False)
            ws = writer.sheets[sheet_name]

            nrows = len(df)
            xmax = _round5_up(float(np.nanmax(df["Flux_LMH"])) if nrows else 0.0) + 5
            mlss_vals = df["MLSS_mgL"].to_numpy(dtype=float)
            mlss_min = float(np.nanmin(mlss_vals)) if mlss_vals.size else 5.0
            mlss_max = float(np.nanmax(mlss_vals)) if mlss_vals.size else 11.0
            y2_min = int(floor(min(5.0, mlss_min))); y2_max = int(ceil(max(11.0, mlss_max)))

            def rng(col_idx):
                letters = ""
                idx = col_idx
                while True:
                    idx, rem = divmod(idx, 26)
                    letters = chr(65 + rem) + letters
                    if idx == 0: break
                    idx -= 1
                return f"'{sheet_name}'!{letters}2:{letters}{nrows+1}"

            # FP1 chart (squares)
            ch1 = wb.add_chart({'type': 'scatter', 'subtype': 'straight_with_markers'})
            ch1.add_series({'name': fp1_lbl, 'categories': rng(0), 'values': rng(1),
                            'marker': {'type': FP_MARKER_TYPE, 'size': MARKER_SIZE},
                            'line': {'width': LINE_WIDTH},
                            'data_labels': {'value': True, 'num_format': '0.0'}})
            ch1.add_series({'name': "MLSS (mg/L)", 'categories': rng(0), 'values': rng(3), 'y2_axis': True,
                            'marker': {'type': MLSS_MARKER_TYPE, 'size': MARKER_SIZE,
                                       'fill': {'color': MLSS_COLOR}, 'border': {'color': MLSS_COLOR}},
                            'line': {'width': LINE_WIDTH, 'dash_type': 'dash', 'color': MLSS_COLOR},
                            'data_labels': {'value': True, 'num_format': '0.0'}})
            ch1.set_title({'name': f"Hysteresis – FP1 ({blk['air1']}) – {date_lbl}"})
            ch1.set_x_axis({'name': "Flux (LMH)", 'major_unit': 5, 'min': 0, 'max': xmax,
                            'major_gridlines': {'visible': True}})
            ch1.set_y_axis({'name': "TMP (mbar)"}); ch1.set_y2_axis({'name': "MLSS (mg/L)", 'min': y2_min, 'max': y2_max})
            ch1.set_legend({'position': 'top'}); ch1.set_size({'width': 760, 'height': 440})
            ws.insert_chart(f"A{nrows + 4}", ch1)

            # FP2 chart (squares) — matches FP1
            ch2 = wb.add_chart({'type': 'scatter', 'subtype': 'straight_with_markers'})
            ch2.add_series({'name': fp2_lbl, 'categories': rng(0), 'values': rng(2),
                            'marker': {'type': FP_MARKER_TYPE, 'size': MARKER_SIZE},
                            'line': {'width': LINE_WIDTH},
                            'data_labels': {'value': True, 'num_format': '0.0'}})
            ch2.add_series({'name': "MLSS (mg/L)", 'categories': rng(0), 'values': rng(3), 'y2_axis': True,
                            'marker': {'type': MLSS_MARKER_TYPE, 'size': MARKER_SIZE},
                            'line': {'width': LINE_WIDTH, 'dash_type': 'dash', 'color': MLSS_COLOR},
                            'data_labels': {'value': True, 'num_format': '0.0'}})
            ch2.set_title({'name': f"Hysteresis – FP2 ({blk['air2']}) – {date_lbl}"})
            ch2.set_x_axis({'name': "Flux (LMH)", 'major_unit': 5, 'min': 0, 'max': xmax,
                            'major_gridlines': {'visible': True}})
            ch2.set_y_axis({'name': "TMP (mbar)"}); ch2.set_y2_axis({'name': "MLSS (mg/L)", 'min': y2_min, 'max': y2_max})
            ch2.set_legend({'position': 'top'}); ch2.set_size({'width': 760, 'height': 440})
            ws.insert_chart(f"A{nrows + 25}", ch2)

            # Arrow images
            x = df["Flux_LMH"].to_numpy(); y1 = df["TMP_FP1_mbar"].to_numpy(); y2 = df["TMP_FP2_mbar"].to_numpy(); yM = df["MLSS_mgL"].to_numpy()
            png_combined = assets_dir / f"{out_xlsx.stem}_{sheet_name}_combined_arrows_mlss.png"
            _arrow_img_fp12_with_mlss(x, y1, y2, yM, f"FP1 ({blk['air1']})", f"FP2 ({blk['air2']})", date_lbl, png_combined)
            ws.insert_image(f"A{nrows + 46}", str(png_combined))
            png_fp1 = assets_dir / f"{out_xlsx.stem}_{sheet_name}_FP1_arrows_mlss.png"
            _arrow_img_single_with_mlss(x, y1, yM, f"FP1 ({blk['air1']})", date_lbl, png_fp1)
            ws.insert_image(f"A{nrows + 70}", str(png_fp1))
            png_fp2 = assets_dir / f"{out_xlsx.stem}_{sheet_name}_FP2_arrows_mlss.png"
            _arrow_img_single_with_mlss(x, y2, yM, f"FP2 ({blk['air2']})", date_lbl, png_fp2)
            ws.insert_image(f"A{nrows + 94}", str(png_fp2))

        # Summary (restore v5 ordering & completeness)
        ws_sum = wb.add_worksheet("Summary")
        r = 1
        # Comparative groups by aeration
        for air in sorted(group_pngs.keys(), key=lambda a: float(re.search(r'\d+', a).group()) if re.search(r'\d+', a) else 0):
            img = group_pngs[air]
            ws_sum.write(r-1, 0, f"Comparative Hysteresis Loops by Aeration – {air}")
            if Path(img).exists():
                ws_sum.insert_image(r, 0, str(img))
            r += 34
        # Overall
        ws_sum.write(r-1, 0, "Overall Hysteresis Loop Map – All Days (FP1 & FP2)")
        if grand_img_path.exists(): ws_sum.insert_image(r, 0, str(grand_img_path)); r += 34
        # Filtered
        ws_sum.write(r-1, 0, "Filtered Hysteresis Map – Excluding 2025-06-03 (FP1 & FP2)")
        if filtered_grand_img_path.exists(): ws_sum.insert_image(r, 0, str(filtered_grand_img_path)); r += 34

        # Data_Trend_Analysis (ensure images appear)
        ws_trend = wb.add_worksheet("Data_Trend_Analysis")
        bold = wb.add_format({'bold': True})
        ws_trend.write(0, 0, "Ascending-only data (compiled across all dates & FPs)")
        long_df = _compile_long_ascending(blocks)
        colsA = ["Date","Membrane_Age_Days","FP","Flux_LMH","TMP_mbar","Aeration_Nm3h","MLSS_mgL"]
        long_df.to_excel(writer, sheet_name="Data_Trend_Analysis", startrow=1, startcol=0, index=False, columns=colsA)
        rr = 1 + len(long_df) + 2

        ws_trend.write(rr, 0, "Per-Flux Pearson correlations (signed r) with p-values: TMP vs Aeration, MLSS, AgeDays", bold)
        rr += 1
        corr_df = _per_flux_correlations(long_df)
        colsB = ["FP","Flux_LMH","N_points","r_TMP_vs_Aeration","p_TMP_vs_Aeration","r_TMP_vs_MLSS","p_TMP_vs_MLSS","r_TMP_vs_AgeDays","p_TMP_vs_AgeDays"]
        corr_df.to_excel(writer, sheet_name="Data_Trend_Analysis", startrow=rr, startcol=0, index=False, columns=colsB)
        rr += len(corr_df) + 2

        ws_trend.write(rr, 0, "Visual exploration: correlation heatmaps & pair-plots (per FP)", bold); rr += 1
        for fp in ["FP1","FP2"]:
            subfp = long_df[long_df["FP"] == fp][["TMP_mbar","Aeration_Nm3h","MLSS_mgL","Membrane_Age_Days"]].dropna()
            heat_png = None; pair_png = None
            if len(subfp) >= 2:
                heat_png = assets_dir / f"heatmap_{fp}.png"
                _save_correlation_heatmap(subfp, f"Correlation Heatmap – {fp}", heat_png)
                if heat_png.exists():
                    ws_trend.write(rr, 0, f"{fp} heatmap")
                    ws_trend.insert_image(rr+1, 0, str(heat_png))
                    rr += 25
                pair_png = assets_dir / f"pairplot_{fp}.png"
                _save_pairplot(subfp, f"Pair-Plot – {fp}", pair_png)
                if pair_png.exists():
                    ws_trend.write(rr, 0, f"{fp} pair-plot")
                    ws_trend.insert_image(rr+1, 0, str(pair_png))
                    rr += 35
            else:
                ws_trend.write(rr, 0, f"{fp}: not enough data for visuals"); rr += 2

        # Aeration_effect
        ws_aer = wb.add_worksheet("Aeration_effect")
        bold = wb.add_format({'bold': True})
        hdr_fmt = wb.add_format({'bold': True, 'bg_color': '#F2F2F2', 'border':1})

        ws_aer.write(0, 0, "Aeration Effect on TMP – Correlations & Mixed-Effects Regression (ascending only)", bold)

        ws_aer.write(2, 0, "Per-Flux Pearson correlations: TMP vs Aeration (signed r and p-value) for each FP", bold)
        corr_fa = _per_flux_correlations(long_df)[["FP","Flux_LMH","N_points","r_TMP_vs_Aeration","p_TMP_vs_Aeration"]]
        corr_fa.to_excel(writer, sheet_name="Aeration_effect", startrow=3, startcol=0, index=False)
        row_cursor = 3 + len(corr_fa) + 2

        ws_aer.write(row_cursor, 0, "Mixed-Effects Regression per FP (fallback to OLS cluster-robust SE if needed)", bold)
        row_cursor += 2
        fits = fit_models_per_fp(long_df)

        for fp in ["FP1","FP2"]:
            ws_aer.write(row_cursor, 0, f"{fp} – Model A: TMP ~ Aeration + MLSS + Age + Flux  (random intercept by Date)", bold); row_cursor += 1
            infoA = fits.get(fp, {}).get("ModelA", {}); coefsA = infoA.get("coefs", pd.DataFrame())
            if not coefsA.empty:
                headers = ["term","coef","std_err","z_or_t","p_value","ci_low","ci_high"]
                for j,h in enumerate(headers): ws_aer.write(row_cursor, j, h, hdr_fmt)
                for i, r in coefsA.reset_index(drop=True).iterrows():
                    for j,h in enumerate(headers): ws_aer.write(row_cursor+1+i, j, r[h] if h in r else "")
                row_cursor += len(coefsA) + 1
                ws_aer.write(row_cursor, 0, f"Method: {infoA.get('method','')} | AIC: {infoA.get('AIC',np.nan):.3f} | BIC: {infoA.get('BIC',np.nan):.3f} | N: {infoA.get('N',0)}")
                row_cursor += 2
            else:
                ws_aer.write(row_cursor, 0, "Not enough data."); row_cursor += 2

            ws_aer.write(row_cursor, 0, f"{fp} – Model B: TMP ~ Aeration * Flux + MLSS + Age  (adds interaction)", bold); row_cursor += 1
            infoB = fits.get(fp, {}).get("ModelB", {}); coefsB = infoB.get("coefs", pd.DataFrame())
            if not coefsB.empty:
                headers = ["term","coef","std_err","z_or_t","p_value","ci_low","ci_high"]
                for j,h in enumerate(headers): ws_aer.write(row_cursor, j, h, hdr_fmt)
                for i, r in coefsB.reset_index(drop=True).iterrows():
                    for j,h in enumerate(headers): ws_aer.write(row_cursor+1+i, j, r[h] if h in r else "")
                row_cursor += len(coefsB) + 1
                ws_aer.write(row_cursor, 0, f"Method: {infoB.get('method','')} | AIC: {infoB.get('AIC',np.nan):.3f} | BIC: {infoB.get('BIC',np.nan):.3f} | N: {infoB.get('N',0)}")
                row_cursor += 2
            else:
                ws_aer.write(row_cursor, 0, "Not enough data."); row_cursor += 2

            # Visuals per FP
            aer_dir = assets_dir
            png1 = aer_dir / f"aeration_effect_{fp}_tmp_vs_flux_colored.png"
            plot_tmp_vs_flux_colored_aer(long_df, fp, png1)
            if png1.exists():
                ws_aer.write(row_cursor, 0, f"{fp} – TMP vs Flux colored by Aeration")
                ws_aer.insert_image(row_cursor+1, 0, str(png1))
                row_cursor += 30

            png2 = aer_dir / f"aeration_effect_{fp}_tmp_vs_aeration_fluxlevels.png"
            model_info = fits.get(fp, {})
            plot_tmp_vs_aeration_at_flux_levels(model_info, fp, png2)
            if png2.exists():
                ws_aer.write(row_cursor, 0, f"{fp} – Predicted TMP vs Aeration at Flux levels (min/median/max) from Model B")
                ws_aer.insert_image(row_cursor+1, 0, str(png2))
                row_cursor += 30

        # Methodology notes
        row_cursor += 2
        ws_aer.write(row_cursor, 0, "Methodology & How to Read", bold); row_cursor += 1
        for line in [
            "Data: ascending steps only (up to first maximum flux).",
            "Correlations: Pearson r between TMP and Aeration per Flux and FP; p-values for H0: r = 0.",
            "Models: Model A (main effects) and Model B (Aeration×Flux), random intercept by Date, fallback to OLS clustered by Date.",
            "Units: Aeration coefficient in mbar per Nm³/h (centered predictors).",
            "Visuals: TMP vs Flux colored by Aeration; predicted TMP vs Aeration at min/median/max Flux."
        ]:
            ws_aer.write(row_cursor, 0, line); row_cursor += 1

        # CF_Aeration_Effect (restore simple 2-table + interactive charts, with robust red detection)
        ws_cf = wb.add_worksheet("CF_Aeration_Effect")
        bold = wb.add_format({'bold': True})
        ws_cf.write(0, 0, "Critical Flux vs Aeration – Using red-highlighted CF points (ascending branch)", bold)

        cf_rows = extract_cf_points_from_red(in_path, SHEET_NAME)
        cf_df = pd.DataFrame(cf_rows, columns=["Date","FP","Aeration_Nm3h","CF_LMH"]).dropna()

        if cf_df.empty:
            ws_cf.write(2, 0, "No red-marked critical flux cells were found. Please verify the source file.", bold)
        else:
            ws_cf.write(2, 0, "Extracted Critical Flux (CF) points from red-highlighted cells", bold)
            cf_start_row = 3
            cf_df.to_excel(writer, sheet_name="CF_Aeration_Effect", startrow=cf_start_row, startcol=0, index=False)

            rr = cf_start_row + len(cf_df) + 2
            piv = cf_df.pivot_table(index="Date", columns="FP", values=["Aeration_Nm3h","CF_LMH"])
            pairs = []
            for dt, rowv in piv.iterrows():
                try:
                    a1 = float(rowv[("Aeration_Nm3h","FP1")]); a2 = float(rowv[("Aeration_Nm3h","FP2")])
                    c1 = float(rowv[("CF_LMH","FP1")]);       c2 = float(rowv[("CF_LMH","FP2")])
                    if np.isfinite(a1) and np.isfinite(a2) and np.isfinite(c1) and np.isfinite(c2):
                        pairs.append({"Date": dt, "Aer_FP1": a1, "Aer_FP2": a2, "CF_FP1": c1, "CF_FP2": c2,
                                      "Delta_Aer": a2 - a1, "Delta_CF": c2 - c1})
                except Exception:
                    continue
            pair_df = pd.DataFrame(pairs)

            ws_cf.write(rr, 0, "Within-day paired Δ table (only days with both FPs):", bold); rr += 1
            if not pair_df.empty:
                pair_df.to_excel(writer, sheet_name="CF_Aeration_Effect", startrow=rr, startcol=0, index=False)
                rr += len(pair_df) + 2
            else:
                ws_cf.write(rr, 0, "No paired FP days detected."); rr += 2

            # Interactive scatter charts for FP1 and FP2
            fp1 = cf_df[cf_df["FP"].astype(str).str.upper() == "FP1"].reset_index(drop=True)
            fp2 = cf_df[cf_df["FP"].astype(str).str.upper() == "FP2"].reset_index(drop=True)

            def write_series(df_sub, base_row, base_col):
                if df_sub.empty:
                    return base_row
                df_sub = df_sub[["Aeration_Nm3h","CF_LMH"]].rename(columns={"Aeration_Nm3h":"Aeration","CF_LMH":"CF"})
                df_sub.to_excel(writer, sheet_name="CF_Aeration_Effect", startrow=base_row, startcol=base_col, index=False)
                return base_row + len(df_sub) + 1

            chart_base = rr
            rr = write_series(fp1, chart_base, 0)
            rr = write_series(fp2, chart_base, 3)

            def make_rng(sheet, start_row, start_col, nrows):
                colA = start_col      # Aeration
                colB = start_col + 1  # CF
                end_row = start_row + nrows - 1
                def col_letter(idx):
                    letters = ""
                    i = idx
                    while True:
                        i, rem = divmod(i, 26)
                        letters = chr(65 + rem) + letters
                        if i == 0: break
                        i -= 1
                    return letters
                x_rng = f"'{sheet}'!{col_letter(colA)}{start_row+1}:{col_letter(colA)}{end_row+1}"
                y_rng = f"'{sheet}'!{col_letter(colB)}{start_row+1}:{col_letter(colB)}{end_row+1}"
                return x_rng, y_rng

            ws_cf_obj = writer.sheets["CF_Aeration_Effect"]
            if not fp1.empty:
                x_rng, y_rng = make_rng("CF_Aeration_Effect", chart_base+1, 0, len(fp1))
                ch_fp1 = wb.add_chart({'type': 'scatter', 'subtype': 'straight_with_markers'})
                ch_fp1.add_series({'name': "FP1", 'categories': x_rng, 'values': y_rng,
                                   'marker': {'type': FP_MARKER_TYPE, 'size': 7},
                                   'line': {'width': 1.5}})
                ch_fp1.set_title({'name': 'FP1: Aeration vs Critical Flux (interactive)'})
                ch_fp1.set_x_axis({'name': 'Aeration (Nm3/h)'})
                ch_fp1.set_y_axis({'name': 'Critical Flux (LMH)'})
                ch_fp1.set_legend({'none': True})
                ch_fp1.set_size({'width': 560, 'height': 360})
                ws_cf_obj.insert_chart(chart_base, 6, ch_fp1)

            if not fp2.empty:
                x_rng2, y_rng2 = make_rng("CF_Aeration_Effect", chart_base+1, 3, len(fp2))
                ch_fp2 = wb.add_chart({'type': 'scatter', 'subtype': 'straight_with_markers'})
                ch_fp2.add_series({'name': "FP2", 'categories': x_rng2, 'values': y_rng2,
                                   'marker': {'type': FP_MARKER_TYPE, 'size': 7},
                                   'line': {'width': 1.5}})
                ch_fp2.set_title({'name': 'FP2: Aeration vs Critical Flux (interactive)'})
                ch_fp2.set_x_axis({'name': 'Aeration (Nm3/h)'})
                ch_fp2.set_y_axis({'name': 'Critical Flux (LMH)'})
                ch_fp2.set_legend({'none': True})
                ch_fp2.set_size({'width': 560, 'height': 360})
                ws_cf_obj.insert_chart(chart_base + 20, 6, ch_fp2)

    print(f"Created: {out_xlsx}")

def main():
    # Silence pandas FutureWarning by being explicit when needed (example below)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", category=FutureWarning)
        pass

    in_path = Path(EXCEL_PATH)
    if not in_path.exists():
        raise FileNotFoundError(f"Input Excel not found at: {in_path}")
    out_path = Path(OUTPUT_XLSX) if OUTPUT_XLSX else in_path.with_name(in_path.stem + "_graphs.xlsx")

    blocks, raw = parse_excel_blocks(in_path, SHEET_NAME)
    write_output_excel(blocks, raw, out_path, in_path)

if __name__ == "__main__":
    main()
