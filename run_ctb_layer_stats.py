#!/usr/bin/env python3
"""
CTB layer occupancy statistics (Fig 1I / Table S2 style).
Produces: Table 1 & 2 ANOVA CSVs, and sentence-level stats for lines 165, 171, 172.
"""
from pathlib import Path
import argparse
import csv
import re
import pandas as pd
import numpy as np
from scipy import stats
from scipy.stats import f_oneway, ttest_ind, mannwhitneyu, kruskal, shapiro, levene
import warnings

# Optional: Tukey HSD for post-hoc
try:
    from statsmodels.stats.multicomp import pairwise_tukeyhsd
    HAS_TUKEY = True
except ImportError:
    HAS_TUKEY = False

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_DATA_DIR = BASE_DIR / "data"
DEFAULT_OUTPUT_DIR = BASE_DIR / "output"
DATA_DIR = DEFAULT_DATA_DIR
OUTPUT_DIR = DEFAULT_OUTPUT_DIR
TABLES_DIR = OUTPUT_DIR / "tables"  # revision-ready tables (Table S2 style + stat CSVs)

# Normalize projection type names (file use "V1 to PM", "V1->PM", "V1 to AL+PM", etc.)
def normalize_projection_type(s):
    if pd.isna(s) or not isinstance(s, str):
        return s
    s = s.strip().strip('"')
    s = s.replace("->", " to ").replace("V1 to AL+PM", "V1 to PM+AL")
    return s

def safe_float(x):
    if pd.isna(x) or x == "" or (isinstance(x, str) and x.strip() == ""):
        return np.nan
    if isinstance(x, str):
        x = x.strip().rstrip("*")
    try:
        return float(x)
    except (ValueError, TypeError):
        return np.nan

def load_prism_style_file(path, age):
    """Load a Prism-exported table: row0 = projection type, row1 = animal ID, rest = layer rows."""
    raw = pd.read_csv(path, sep="\t", header=None)
    # First column is layer names (row 0 may be empty or first header)
    nrows = len(raw)
    if nrows < 3:
        return pd.DataFrame()
    # Row 0: projection types (with possible empty first cell)
    header0 = raw.iloc[0].tolist()
    header1 = raw.iloc[1].tolist()
    # Build (col_index, projection_type, animal_id)
    columns_info = []
    for i in range(len(header0)):
        pt = normalize_projection_type(header0[i])
        aid = header1[i] if i < len(header1) else ""
        if isinstance(aid, str):
            aid = aid.strip().strip('"')
        if pt and str(pt) != "nan":
            columns_info.append((i, pt, aid))
    # Data rows: row 2 onward, first column is layer name
    rows = []
    for r in range(2, nrows):
        layer = raw.iloc[r, 0]
        if pd.isna(layer) or str(layer).strip() == "":
            continue
        layer = str(layer).strip()
        for col_i, proj_type, animal_id in columns_info:
            if col_i >= raw.shape[1]:
                continue
            val = raw.iloc[r, col_i]
            pct = safe_float(val)
            if np.isnan(pct) and val != "" and str(val).strip() != "":
                continue
            if not np.isnan(pct):
                rows.append({
                    "age": age,
                    "layer": layer,
                    "projection_type": proj_type,
                    "animal_id": animal_id,
                    "pct": pct,
                })
    return pd.DataFrame(rows)

def load_all_data(data_dir):
    """Load both 'each type 100%' and 'all datapoints' file sets."""
    each_type_files = [
        ("P3", "V1 to PM_AL (P3) as % totals (each type sums to 100).txt"),
        ("P6", "V1 to PM_AL (P6) as % totals (each type sums to 100).txt"),
        ("P12", "V1 to PM_AL (P12) as % totals (each type sums to 100).txt"),
        ("P60+", "V1 to PM_AL (P60+) as % totals (each type sums to 100).txt"),
    ]
    all_dp_files = [
        ("P3", "V1 to PM_AL (P3) as % totals of all datapoints pm+al+pm&al.txt"),
        ("P6", "V1 to PM_AL (P6) as % totals of all datapoints pm+al+pm&al.txt"),
        ("P12", "V1 to PM_AL (P12) as % totals of all datapoints pm+al+pm&al.txt"),
        ("P60+", "V1 to PM_AL (P60+) as % totals of all datapoints pm+al+pm&al.txt"),
    ]
    df_each = []
    for age, fname in each_type_files:
        p = data_dir / fname
        if p.exists():
            df_each.append(load_prism_style_file(p, age))
    df_all_dp = []
    for age, fname in all_dp_files:
        p = data_dir / fname
        if p.exists():
            df_all_dp.append(load_prism_style_file(p, age))
    return pd.concat(df_each, ignore_index=True) if df_each else pd.DataFrame(), \
           pd.concat(df_all_dp, ignore_index=True) if df_all_dp else pd.DataFrame()

# Wide spreadsheet layout: PM / PM+AL / AL blocks, per-animal columns only (each-type-100% Prism files).
_SPREADSHEET_PROJ_ORDER = ["V1 to PM", "V1 to PM+AL", "V1 to AL"]
_SPREADSHEET_LAYERS = ["L2/3up", "L2/3low", "L4", "L5", "L6a", "L6b"]
_EACH_TYPE100_SPREADSHEET_FILES = [
    ("p3", "V1 to PM_AL (P3) as % totals (each type sums to 100).txt"),
    ("p6", "V1 to PM_AL (P6) as % totals (each type sums to 100).txt"),
    ("p12", "V1 to PM_AL (P12) as % totals (each type sums to 100).txt"),
    ("p60", "V1 to PM_AL (P60+) as % totals (each type sums to 100).txt"),
]


def _format_spreadsheet_pct(x):
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return ""
    s = f"{float(x):.15f}".rstrip("0").rstrip(".")
    return s if s else "0"


def _prism_column_blocks(path):
    """Map projection type -> [(excel_col_index, animal_id), ...] in file column order."""
    raw = pd.read_csv(path, sep="\t", header=None, keep_default_na=False)
    if raw.shape[0] < 2 or raw.shape[1] < 2:
        return raw, {}
    blocks = {}
    for j in range(1, raw.shape[1]):
        pt = normalize_projection_type(str(raw.iloc[0, j]))
        if not pt or str(pt).lower() == "nan":
            continue
        aid = str(raw.iloc[1, j]).strip().strip('"') if j < raw.shape[1] else ""
        blocks.setdefault(pt, []).append((j, aid))
    return raw, blocks


def _layer_row_index(raw, layer_name):
    for r in range(2, len(raw)):
        cell = raw.iloc[r, 0]
        if pd.isna(cell) or str(cell).strip() == "":
            continue
        if str(cell).strip() == layer_name:
            return r
    return None


def _max_each_type_block_widths(data_dir):
    """Largest animal-column count per projection across age files (avoids Excel misalignment)."""
    max_w = {p: 0 for p in _SPREADSHEET_PROJ_ORDER}
    for _age_label, fname in _EACH_TYPE100_SPREADSHEET_FILES:
        path = data_dir / fname
        if not path.is_file():
            continue
        _, blocks = _prism_column_blocks(path)
        for p in _SPREADSHEET_PROJ_ORDER:
            max_w[p] = max(max_w[p], len(blocks.get(p, [])))
    return max_w


def write_each_type100_spreadsheet_layout(data_dir, output_path):
    """
    Comma-separated CSV (UTF-8 with BOM) for Excel: one fixed-width header, then per-age blocks.
    Columns are V1 to PM / V1 to PM+AL / V1 to AL (per-animal only; no Average or SEM).
    Shorter ages are padded with empty cells so every row has the same column count.
    """
    data_dir = Path(data_dir)
    max_w = _max_each_type_block_widths(data_dir)
    if sum(max_w.values()) == 0:
        return

    total_cols = 1 + sum(max_w[p] for p in _SPREADSHEET_PROJ_ORDER)
    header = [""]
    for proj in _SPREADSHEET_PROJ_ORDER:
        for _ in range(max_w[proj]):
            header.append(proj)
    out_rows = [header]

    for age_label, fname in _EACH_TYPE100_SPREADSHEET_FILES:
        path = data_dir / fname
        if not path.is_file():
            continue
        raw, blocks = _prism_column_blocks(path)
        if not any(blocks.get(p) for p in _SPREADSHEET_PROJ_ORDER):
            continue

        out_rows.append([age_label] + [""] * (total_cols - 1))
        out_rows.append([""] * total_cols)

        for layer in _SPREADSHEET_LAYERS:
            r = _layer_row_index(raw, layer)
            row = [layer]
            if r is None:
                row.extend([""] * (total_cols - 1))
                out_rows.append(row)
                continue
            for proj in _SPREADSHEET_PROJ_ORDER:
                cols = blocks.get(proj, [])
                for idx in range(max_w[proj]):
                    if idx >= len(cols):
                        row.append("")
                        continue
                    j, _aid = cols[idx]
                    if j >= raw.shape[1]:
                        row.append("")
                        continue
                    pct = safe_float(raw.iloc[r, j])
                    if np.isnan(pct):
                        row.append("")
                    else:
                        row.append(_format_spreadsheet_pct(pct))
            out_rows.append(row)

        out_rows.append([""] * total_cols)
        out_rows.append([""] * total_cols)

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=",", quoting=csv.QUOTE_MINIMAL)
        w.writerows(out_rows)


def test_normality_shapiro(groups):
    """Run Shapiro-Wilk per group. Returns (min_p, n_too_small). Shapiro requires n>=3."""
    groups = [np.asarray(g)[~np.isnan(g)] for g in groups if len(g) > 0]
    p_vals = []
    for g in groups:
        if len(g) < 3:
            return np.nan, True  # cannot run Shapiro
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            _, p = shapiro(g)
        p_vals.append(p)
    return min(p_vals) if p_vals else np.nan, False

def test_variance_levene(groups):
    """Run Levene's test for equality of variance across groups. Returns (stat, p)."""
    groups = [np.asarray(g)[~np.isnan(g)] for g in groups if len(g) > 0]
    if len(groups) < 2 or any(len(g) < 2 for g in groups):
        return np.nan, np.nan
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        w, p = levene(*groups)
    return w, p

def p_to_sig(p):
    """Convert p-value to significance symbol with numeric value per methods: ns, *p<0.05, **p<0.01, ***p<0.001, ****p<0.0001."""
    if p is None or (isinstance(p, float) and np.isnan(p)):
        return "n/a"
    if p < 0.0001:
        return "**** (<0.0001)"
    if p < 0.001:
        return f"*** ({p:.4f})"
    if p < 0.01:
        return f"** ({p:.4f})"
    if p < 0.05:
        return f"* ({p:.4f})"
    return f"ns ({p:.4f})"

# Projection type order for 3x3 matrices (row and column labels)
PROJ_ORDER = ["V1 to AL", "V1 to PM", "V1 to PM+AL"]
PROJ_SHORT = ["V1-AL", "V1-PM", "V1-AL+PM"]

def _pairwise_pvalues_fallback(valid):
    """Fallback when Tukey not available: pairwise Mann-Whitney, Bonferroni-adjusted p. Returns 3x3 matrix of p-values (diagonal nan)."""
    n_groups = len(PROJ_ORDER)
    p_matrix = [[np.nan] * n_groups for _ in range(n_groups)]
    n_comparisons = 0
    for i in range(n_groups):
        for j in range(i + 1, n_groups):
            pt_i, pt_j = PROJ_ORDER[i], PROJ_ORDER[j]
            a = valid.loc[valid["projection_type"] == pt_i, "pct"].dropna().values
            b = valid.loc[valid["projection_type"] == pt_j, "pct"].dropna().values
            if len(a) < 2 or len(b) < 2:
                continue
            try:
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore")
                    _, p = mannwhitneyu(a, b, alternative="two-sided")
                p_matrix[i][j] = p_matrix[j][i] = p
                n_comparisons += 1
            except Exception:
                pass
    # Bonferroni: multiply each p by n_comparisons (cap at 1)
    if n_comparisons > 0:
        for i in range(n_groups):
            for j in range(n_groups):
                if i != j and not np.isnan(p_matrix[i][j]):
                    p_matrix[i][j] = min(1.0, p_matrix[i][j] * n_comparisons)
    return p_matrix

NA_INSUFFICIENT_N = "n/a (insufficient n)"

def _fill_blank_pairs(out):
    """Set any off-diagonal blank cells to n/a (insufficient n)."""
    for i in range(3):
        for j in range(3):
            if i != j and out[i][j] == "":
                out[i][j] = NA_INSUFFICIENT_N

def tukey_3x3_symbols(sub):
    """Run Tukey HSD on sub (long-form slice for one age, one layer). Return 3x3 matrix of symbols (list of 3 lists). Fallback: pairwise Mann-Whitney with Bonferroni."""
    out = [["", "", ""], ["", "", ""], ["", "", ""]]
    if sub.empty:
        _fill_blank_pairs(out)
        return out
    valid = sub.dropna(subset=["pct"])
    if len(valid) < 2:
        _fill_blank_pairs(out)
        return out
    proj = valid["projection_type"].dropna().unique()
    if len(proj) < 2:
        _fill_blank_pairs(out)
        return out

    if HAS_TUKEY and len(valid) >= 4:
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                res = pairwise_tukeyhsd(valid["pct"].values, valid["projection_type"].values, alpha=0.05)
            sf = None
            if hasattr(res, "summary_frame"):
                try:
                    sf = res.summary_frame()
                except Exception:
                    pass
            if sf is not None and len(sf) > 0:
                pcol = "p-adj" if "p-adj" in sf.columns else ("pvalue" if "pvalue" in sf.columns else None)
                g1col = "group1" if "group1" in sf.columns else None
                g2col = "group2" if "group2" in sf.columns else None
                if pcol and g1col and g2col:
                    for _, row in sf.iterrows():
                        g1, g2 = row[g1col], row[g2col]
                        if g1 not in PROJ_ORDER or g2 not in PROJ_ORDER:
                            continue
                        i, j = PROJ_ORDER.index(g1), PROJ_ORDER.index(g2)
                        out[i][j] = p_to_sig(row[pcol])
                        out[j][i] = out[i][j]
                    _fill_blank_pairs(out)
                    return out
            rej = getattr(res, "reject", None)
            if rej is not None and hasattr(res, "data"):
                try:
                    d = res.data
                    g1v = getattr(d, "group1", None) or (d["group1"] if isinstance(d, dict) else None)
                    g2v = getattr(d, "group2", None) or (d["group2"] if isinstance(d, dict) else None)
                    if g1v is not None and g2v is not None:
                        for idx in range(len(rej)):
                            g1, g2 = g1v[idx], g2v[idx]
                            if g1 in PROJ_ORDER and g2 in PROJ_ORDER:
                                i, j = PROJ_ORDER.index(g1), PROJ_ORDER.index(g2)
                                out[i][j] = out[j][i] = "*" if rej[idx] else "ns"
                        _fill_blank_pairs(out)
                        return out
                except Exception:
                    pass
        except Exception:
            pass

    # Fallback: pairwise Mann-Whitney with Bonferroni
    p_matrix = _pairwise_pvalues_fallback(valid)
    for i in range(3):
        for j in range(3):
            if i != j and not np.isnan(p_matrix[i][j]):
                out[i][j] = p_to_sig(p_matrix[i][j])
    _fill_blank_pairs(out)
    return out

def fisher_lsd_3x3_symbols(sub):
    """Prism-style: uncorrected Fisher's LSD (pairwise t-tests using ANOVA pooled MSE). Returns 3x3 matrix of symbols."""
    out = [["", "", ""], ["", "", ""], ["", "", ""]]
    if sub.empty:
        _fill_blank_pairs(out)
        return out
    valid = sub.dropna(subset=["pct"])
    if len(valid) < 2:
        _fill_blank_pairs(out)
        return out
    groups_list = [
        np.asarray(valid.loc[valid["projection_type"] == pt, "pct"].dropna().values)
        for pt in PROJ_ORDER
    ]
    groups_list = [g[~np.isnan(g)] if len(g) > 0 else np.array([]) for g in groups_list]
    n = sum(len(g) for g in groups_list)
    k = sum(1 for g in groups_list if len(g) > 0)
    if n < 2 or k < 2:
        _fill_blank_pairs(out)
        return out
    df_within = n - k
    if df_within < 1:
        _fill_blank_pairs(out)
        return out
    SS_within = sum(np.sum((g - np.mean(g)) ** 2) for g in groups_list if len(g) > 0)
    MSE = SS_within / df_within
    if MSE <= 0:
        _fill_blank_pairs(out)
        return out
    for i in range(3):
        for j in range(i + 1, 3):
            if len(groups_list[i]) < 1 or len(groups_list[j]) < 1:
                continue
            mean_i = np.mean(groups_list[i])
            mean_j = np.mean(groups_list[j])
            n_i, n_j = len(groups_list[i]), len(groups_list[j])
            se_diff = np.sqrt(MSE * (1.0 / n_i + 1.0 / n_j))
            if se_diff <= 0:
                continue
            t_stat = (mean_i - mean_j) / se_diff
            p = 2 * (1 - stats.t.cdf(np.abs(t_stat), df_within))
            out[i][j] = out[j][i] = p_to_sig(p)
    _fill_blank_pairs(out)
    return out

def _pairwise_ttest_3x3_symbols(sub, equal_var):
    """Pairwise two-sample t-tests (Student if equal_var=True, Welch if False). Returns 3x3 matrix of symbols."""
    out = [["", "", ""], ["", "", ""], ["", "", ""]]
    if sub.empty:
        _fill_blank_pairs(out)
        return out
    valid = sub.dropna(subset=["pct"])
    if len(valid) < 2:
        _fill_blank_pairs(out)
        return out
    groups_list = [
        np.asarray(valid.loc[valid["projection_type"] == pt, "pct"].dropna().values)
        for pt in PROJ_ORDER
    ]
    groups_list = [g[~np.isnan(g)] if len(g) > 0 else np.array([]) for g in groups_list]
    for i in range(3):
        for j in range(i + 1, 3):
            if len(groups_list[i]) < 2 or len(groups_list[j]) < 2:
                continue
            try:
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore")
                    _, p = ttest_ind(groups_list[i], groups_list[j], equal_var=equal_var)
                out[i][j] = out[j][i] = p_to_sig(p)
            except Exception:
                pass
    _fill_blank_pairs(out)
    return out

def students_t_3x3_symbols(sub):
    """Pairwise two-sample t-tests assuming equal variance (Student's t). Returns 3x3 matrix of symbols."""
    return _pairwise_ttest_3x3_symbols(sub, equal_var=True)

def welch_t_3x3_symbols(sub):
    """Pairwise two-sample t-tests not assuming equal variance (Welch's t). Returns 3x3 matrix of symbols."""
    return _pairwise_ttest_3x3_symbols(sub, equal_var=False)

def write_table_s2_posthoc_blocks(df_raw, tables_dir, table_prefix, title_label, posthoc_fn, posthoc_name, file_suffix):
    """Write per-age CSVs in Table S2 format with given post-hoc (Fisher, Student, or Welch)."""
    if df_raw.empty:
        return
    ages_order = ["P3", "P6", "P12", "P60+"]
    layers_order = ["L2/3up", "L2/3low", "L4", "L5", "L6a", "L6b"]
    title = (
        f"{title_label}. One-way ANOVA with {posthoc_name} multiple comparisons of CTB+ neurons between projection types and layers "
        "(ns= not significant, *p < 0.05; **p < 0.01; ***p < 0.001; ****p < 0.0001)"
    )
    posthoc_pathway = f"Post-hoc: {posthoc_name}"
    for age in ages_order:
        age_safe = age.replace("+", "p")
        path = tables_dir / f"{table_prefix}_{file_suffix}_{age_safe}.csv"
        lines = [title, posthoc_pathway, ""]
        for layer in layers_order:
            sub = df_raw[(df_raw["age"] == age) & (df_raw["layer"] == layer)]
            sym = posthoc_fn(sub)
            lines.append(f"{layer},{PROJ_SHORT[0]},{PROJ_SHORT[1]},{PROJ_SHORT[2]}")
            for i, proj in enumerate(PROJ_SHORT):
                cells = [proj] + [sym[i][j] for j in range(3)]
                lines.append(",".join(str(c) for c in cells))
            lines.append("")
            lines.append("")
        with open(path, "w") as f:
            f.write("\n".join(lines))

def one_way_anova_by_groups(groups):
    """groups: list of arrays (one per projection type). Returns F, p, df_between, df_within."""
    groups = [g[~np.isnan(g)] for g in groups if len(g) > 0 and np.any(~np.isnan(g))]
    if len(groups) < 2 or all(len(g) < 2 for g in groups):
        return np.nan, np.nan, np.nan, np.nan
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        F, p = f_oneway(*groups)
    n = sum(len(g) for g in groups)
    k = len(groups)
    df_between = k - 1
    df_within = n - k
    return F, p, df_between, df_within

def run_table_anovas(df, output_path, table_label):
    """For each (age, layer), run normality/variance tests, then one-way ANOVA (or K-W if assumptions violated)."""
    ages = df["age"].dropna().unique()
    layers = df["layer"].dropna().unique()
    rows = []
    for age in sorted(ages):
        for layer in sorted(layers):
            sub = df[(df["age"] == age) & (df["layer"] == layer)]
            if sub.empty:
                continue
            groups = [sub.loc[sub["projection_type"] == pt, "pct"].values
                      for pt in ["V1 to PM", "V1 to AL", "V1 to PM+AL"]
                      if (sub["projection_type"] == pt).any()]
            shapiro_p_min, n_too_small = test_normality_shapiro(groups)
            levene_stat, levene_p = test_variance_levene(groups)
            assumptions_ok = (
                (not n_too_small and shapiro_p_min > 0.05 and levene_p > 0.05)
                if not (np.isnan(levene_p) or np.isnan(shapiro_p_min)) else False
            )
            if n_too_small:
                assumptions_note = "Shapiro_not_run_n_lt_3"
            else:
                assumptions_note = "parametric_ok" if assumptions_ok else "non_normal_or_heteroscedastic"
            F, p, df_bet, df_within = one_way_anova_by_groups(groups)
            # Also run Kruskal-Wallis for comparison when we have same groups
            groups_kw = [g[~np.isnan(g)] for g in groups if len(g) > 0 and np.any(~np.isnan(g))]
            if len(groups_kw) >= 2:
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore")
                    H_kw, p_kw = kruskal(*groups_kw)
            else:
                H_kw, p_kw = np.nan, np.nan
            rows.append({
                "age": age,
                "layer": layer,
                "normality_shapiro_p_min": shapiro_p_min if not n_too_small else np.nan,
                "normality_n_too_small": n_too_small,
                "variance_levene_stat": levene_stat,
                "variance_levene_p": levene_p,
                "assumptions_met": assumptions_ok,
                "assumptions_note": assumptions_note,
                "F-stat": F,
                "p-value": p,
                "df_between": df_bet,
                "df_within": df_within,
                "KruskalWallis_H": H_kw,
                "KruskalWallis_p": p_kw,
            })
    out = pd.DataFrame(rows)
    out.to_csv(output_path, index=False)
    return out

def write_long_anova_stars(long_df, output_path):
    """Write long-format ANOVA table (same as numeric) with an added significance column (stars). One row per (age, layer)."""
    if long_df.empty:
        return
    out = long_df.copy()
    out["significance"] = out["p-value"].apply(lambda p: p_to_sig(p) if not (p is None or (isinstance(p, float) and np.isnan(p))) else "n/a")
    out.to_csv(output_path, index=False)

def write_table_s2_style(long_df, output_path):
    """Pivot long-format ANOVA results into Table S2 style: rows=Layer, columns=Age with F and p per age."""
    if long_df.empty:
        return
    ages_order = ["P3", "P6", "P12", "P60+"]
    layers_order = ["L2/3up", "L2/3low", "L4", "L5", "L6a", "L6b"]
    rows = []
    for layer in layers_order:
        row = {"Layer": layer}
        for age in ages_order:
            sub = long_df[(long_df["age"] == age) & (long_df["layer"] == layer)]
            if sub.empty:
                row[f"{age}_F-stat"] = np.nan
                row[f"{age}_p-value"] = np.nan
            else:
                row[f"{age}_F-stat"] = sub["F-stat"].iloc[0]
                row[f"{age}_p-value"] = sub["p-value"].iloc[0]
        rows.append(row)
    grid = pd.DataFrame(rows)
    grid.to_csv(output_path, index=False)

def write_anova_stars_table(long_df, output_path, title_label):
    """Write ANOVA results as a compact table with only significance stars (one per age x layer). Rows=Layer, columns=Age. Keeps original numeric tables unchanged."""
    if long_df.empty:
        return
    ages_order = ["P3", "P6", "P12", "P60+"]
    layers_order = ["L2/3up", "L2/3low", "L4", "L5", "L6a", "L6b"]
    legend = "ns= not significant, *p < 0.05; **p < 0.01; ***p < 0.001; ****p < 0.0001"
    rows = []
    for layer in layers_order:
        row = {"Layer": layer}
        for age in ages_order:
            sub = long_df[(long_df["age"] == age) & (long_df["layer"] == layer)]
            if sub.empty:
                row[age] = "n/a"
            else:
                p = sub["p-value"].iloc[0]
                row[age] = p_to_sig(p)
        rows.append(row)
    grid = pd.DataFrame(rows)
    with open(output_path, "w") as f:
        f.write(f"{title_label}. One-way ANOVA significance (stars only). {legend}\n")
        grid.to_csv(f, index=False)

def write_table_s2_tukey_blocks(df_raw, tables_dir, table_prefix, title_label):
    """Write per-age CSVs in Table S2 format: title + one block per layer with 3x3 Tukey pairwise symbols."""
    if df_raw.empty:
        return
    ages_order = ["P3", "P6", "P12", "P60+"]
    layers_order = ["L2/3up", "L2/3low", "L4", "L5", "L6a", "L6b"]
    # Match methods: ns= not significant, *p < 0.05; **p < 0.01; ***p < 0.001; ****p < 0.0001
    title = (
        f"{title_label}. One-way ANOVA with Tukey's multiple comparisons test of CTB+ neurons between projection types and layers "
        "(ns= not significant, *p < 0.05; **p < 0.01; ***p < 0.001; ****p < 0.0001)"
    )
    posthoc_pathway = (
        "Post-hoc: Tukey HSD (statsmodels)"
        if HAS_TUKEY
        else "Post-hoc: Mann-Whitney U with Bonferroni correction (statsmodels not installed)"
    )
    for age in ages_order:
        age_safe = age.replace("+", "p")  # P60+ -> P60p for filename
        path = tables_dir / f"{table_prefix}_{age_safe}.csv"
        lines = [title, posthoc_pathway, ""]
        for layer in layers_order:
            sub = df_raw[(df_raw["age"] == age) & (df_raw["layer"] == layer)]
            sym = tukey_3x3_symbols(sub)
            lines.append(f"{layer},{PROJ_SHORT[0]},{PROJ_SHORT[1]},{PROJ_SHORT[2]}")
            for i, proj in enumerate(PROJ_SHORT):
                cells = [proj] + [sym[i][j] for j in range(3)]
                lines.append(",".join(str(c) for c in cells))
            lines.append("")
            lines.append("")
        with open(path, "w") as f:
            f.write("\n".join(lines))

def write_table_s2_fisher_blocks(df_raw, tables_dir, table_prefix, title_label):
    """Write per-age CSVs in Table S2 format using Prism-style uncorrected Fisher's LSD (same as Prism 'compare each cell mean with the other cell mean in that row')."""
    write_table_s2_posthoc_blocks(
        df_raw, tables_dir, table_prefix,
        f"{title_label} (Prism-style)",
        fisher_lsd_3x3_symbols,
        "Uncorrected Fisher's LSD (Prism-style)",
        "Prism",
    )

def line165_v1pm_l5_dominant(df_each, output_dir, tables_dir):
    """V1-PM only, P3 and P6: normality/variance check, then Kruskal-Wallis across layers, then L5 vs others."""
    sub = df_each[(df_each["projection_type"] == "V1 to PM") & (df_each["age"].isin(["P3", "P6"]))].copy()
    if sub.empty:
        return pd.DataFrame()
    layers = ["L2/3up", "L2/3low", "L4", "L5", "L6a", "L6b"]
    groups = [sub[sub["layer"] == L]["pct"].values for L in layers]
    shapiro_p_min, n_too_small = test_normality_shapiro(groups)
    levene_stat, levene_p = test_variance_levene(groups)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        H, p_kw = kruskal(*[g for g in groups if len(g) > 0])
    rows = [{
        "test": "Kruskal-Wallis",
        "layer_or_pair": "all_layers",
        "statistic": H,
        "p-value": p_kw,
        "normality_shapiro_p_min": shapiro_p_min if not n_too_small else np.nan,
        "normality_n_too_small": n_too_small,
        "variance_levene_stat": levene_stat,
        "variance_levene_p": levene_p,
    }]
    L5_vals = sub[sub["layer"] == "L5"]["pct"].values
    for L in layers:
        if L == "L5":
            continue
        other = sub[sub["layer"] == L]["pct"].values
        if len(L5_vals) < 2 or len(other) < 2:
            continue
        s_p1, n1 = test_normality_shapiro([L5_vals])
        s_p2, n2 = test_normality_shapiro([other])
        lv_s, lv_p = test_variance_levene([L5_vals, other])
        try:
            U, p_mw = mannwhitneyu(L5_vals, other, alternative="two-sided")
        except Exception:
            continue
        rows.append({
            "test": "Mann-Whitney_L5_vs_other",
            "layer_or_pair": f"L5_vs_{L}",
            "statistic": U,
            "p-value": p_mw,
            "normality_shapiro_p_min": min((s_p1 if not n1 else np.nan), (s_p2 if not n2 else np.nan)) if (not n1 and not n2) else np.nan,
            "normality_n_too_small": n1 or n2,
            "variance_levene_stat": lv_s,
            "variance_levene_p": lv_p,
        })
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                t_stud, p_stud = ttest_ind(L5_vals, other, equal_var=True)
            rows.append({
                "test": "Student_L5_vs_other",
                "layer_or_pair": f"L5_vs_{L}",
                "statistic": t_stud,
                "p-value": p_stud,
                "normality_shapiro_p_min": min((s_p1 if not n1 else np.nan), (s_p2 if not n2 else np.nan)) if (not n1 and not n2) else np.nan,
                "normality_n_too_small": n1 or n2,
                "variance_levene_stat": lv_s,
                "variance_levene_p": lv_p,
            })
            t_welch, p_welch = ttest_ind(L5_vals, other, equal_var=False)
            rows.append({
                "test": "Welch_L5_vs_other",
                "layer_or_pair": f"L5_vs_{L}",
                "statistic": t_welch,
                "p-value": p_welch,
                "normality_shapiro_p_min": min((s_p1 if not n1 else np.nan), (s_p2 if not n2 else np.nan)) if (not n1 and not n2) else np.nan,
                "normality_n_too_small": n1 or n2,
                "variance_levene_stat": lv_s,
                "variance_levene_p": lv_p,
            })
        except Exception:
            pass
    out = pd.DataFrame(rows)
    out.to_csv(output_dir / "stats_line165_V1PM_L5_dominant_P3_P6.csv", index=False)
    tables_dir.mkdir(parents=True, exist_ok=True)
    out.to_csv(tables_dir / "Stats_line165_V1PM_L5_dominant.csv", index=False)
    return out

def line171_v1pm_l23up_l5_high(df_each, output_dir, tables_dir):
    """V1-PM only, all ages: per age normality/variance, Kruskal-Wallis across layers; post-hoc L2/3up and L5 vs others."""
    sub = df_each[df_each["projection_type"] == "V1 to PM"].copy()
    if sub.empty:
        return pd.DataFrame()
    layers = ["L2/3up", "L2/3low", "L4", "L5", "L6a", "L6b"]
    rows = []
    for age in sorted(sub["age"].unique()):
        sa = sub[sub["age"] == age]
        groups = [sa[sa["layer"] == L]["pct"].values for L in layers]
        shapiro_p_min, n_too_small = test_normality_shapiro(groups)
        levene_stat, levene_p = test_variance_levene(groups)
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            H, p_kw = kruskal(*[g for g in groups if len(g) > 0])
        rows.append({
            "age": age,
            "test": "Kruskal-Wallis",
            "layer_or_pair": "all_layers",
            "statistic": H,
            "p-value": p_kw,
            "normality_shapiro_p_min": shapiro_p_min if not n_too_small else np.nan,
            "normality_n_too_small": n_too_small,
            "variance_levene_stat": levene_stat,
            "variance_levene_p": levene_p,
        })
        for target in ["L2/3up", "L5"]:
            t_vals = sa[sa["layer"] == target]["pct"].values
            for L in layers:
                if L == target:
                    continue
                o_vals = sa[sa["layer"] == L]["pct"].values
                if len(t_vals) < 2 or len(o_vals) < 2:
                    continue
                s_p1, n1 = test_normality_shapiro([t_vals])
                s_p2, n2 = test_normality_shapiro([o_vals])
                lv_s, lv_p = test_variance_levene([t_vals, o_vals])
                try:
                    U, p_mw = mannwhitneyu(t_vals, o_vals, alternative="two-sided")
                except Exception:
                    continue
                sp_min = min((s_p1 if not n1 else np.nan), (s_p2 if not n2 else np.nan)) if (not n1 and not n2) else np.nan
                rows.append({
                    "age": age,
                    "test": f"Mann-Whitney_{target}_vs_other",
                    "layer_or_pair": f"{target}_vs_{L}",
                    "statistic": U,
                    "p-value": p_mw,
                    "normality_shapiro_p_min": sp_min,
                    "normality_n_too_small": n1 or n2,
                    "variance_levene_stat": lv_s,
                    "variance_levene_p": lv_p,
                })
                try:
                    with warnings.catch_warnings():
                        warnings.simplefilter("ignore")
                        t_stud, p_stud = ttest_ind(t_vals, o_vals, equal_var=True)
                    rows.append({
                        "age": age,
                        "test": f"Student_{target}_vs_other",
                        "layer_or_pair": f"{target}_vs_{L}",
                        "statistic": t_stud,
                        "p-value": p_stud,
                        "normality_shapiro_p_min": sp_min,
                        "normality_n_too_small": n1 or n2,
                        "variance_levene_stat": lv_s,
                        "variance_levene_p": lv_p,
                    })
                    t_welch, p_welch = ttest_ind(t_vals, o_vals, equal_var=False)
                    rows.append({
                        "age": age,
                        "test": f"Welch_{target}_vs_other",
                        "layer_or_pair": f"{target}_vs_{L}",
                        "statistic": t_welch,
                        "p-value": p_welch,
                        "normality_shapiro_p_min": sp_min,
                        "normality_n_too_small": n1 or n2,
                        "variance_levene_stat": lv_s,
                        "variance_levene_p": lv_p,
                    })
                except Exception:
                    pass
    out = pd.DataFrame(rows)
    out.to_csv(output_dir / "stats_line171_V1PM_L23up_L5_high.csv", index=False)
    tables_dir.mkdir(parents=True, exist_ok=True)
    out.to_csv(tables_dir / "Stats_line171_V1PM_L23up_L5_high.csv", index=False)
    return out

def line172_v1al_p12_vs_p60(df_each, output_dir, tables_dir):
    """V1-AL only, L2/3low and L5: normality/variance then P12 vs P60+ (two-sample test per layer)."""
    sub = df_each[(df_each["projection_type"] == "V1 to AL") & (df_each["layer"].isin(["L2/3low", "L5"]))].copy()
    if sub.empty:
        return pd.DataFrame()
    rows = []
    for layer in ["L2/3low", "L5"]:
        p12 = sub[(sub["age"] == "P12") & (sub["layer"] == layer)]["pct"].values
        p60 = sub[(sub["age"] == "P60+") & (sub["layer"] == layer)]["pct"].values
        shapiro_p12, n12 = test_normality_shapiro([p12])
        shapiro_p60, n60 = test_normality_shapiro([p60])
        levene_stat, levene_p = test_variance_levene([p12, p60])
        if len(p12) < 2 or len(p60) < 2:
            rows.append({
                "layer": layer, "age1": "P12", "age2": "P60+", "test": "Mann-Whitney",
                "statistic": np.nan, "p-value": np.nan, "note": "insufficient_n",
                "normality_shapiro_p_age1": np.nan, "normality_shapiro_p_age2": np.nan,
                "normality_n_too_small": True, "variance_levene_stat": np.nan, "variance_levene_p": np.nan,
            })
            continue
        try:
            U, p_mw = mannwhitneyu(p12, p60, alternative="two-sided")
            rows.append({
                "layer": layer, "age1": "P12", "age2": "P60+", "test": "Mann-Whitney",
                "statistic": U, "p-value": p_mw, "note": "P12 reported as P13 in text",
                "normality_shapiro_p_age1": shapiro_p12 if not n12 else np.nan,
                "normality_shapiro_p_age2": shapiro_p60 if not n60 else np.nan,
                "normality_n_too_small": n12 or n60,
                "variance_levene_stat": levene_stat,
                "variance_levene_p": levene_p,
            })
            try:
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore")
                    t_stud, p_stud = ttest_ind(p12, p60, equal_var=True)
                rows.append({
                    "layer": layer, "age1": "P12", "age2": "P60+", "test": "Student",
                    "statistic": t_stud, "p-value": p_stud, "note": "P12 reported as P13 in text",
                    "normality_shapiro_p_age1": shapiro_p12 if not n12 else np.nan,
                    "normality_shapiro_p_age2": shapiro_p60 if not n60 else np.nan,
                    "normality_n_too_small": n12 or n60,
                    "variance_levene_stat": levene_stat,
                    "variance_levene_p": levene_p,
                })
                t_welch, p_welch = ttest_ind(p12, p60, equal_var=False)
                rows.append({
                    "layer": layer, "age1": "P12", "age2": "P60+", "test": "Welch",
                    "statistic": t_welch, "p-value": p_welch, "note": "P12 reported as P13 in text",
                    "normality_shapiro_p_age1": shapiro_p12 if not n12 else np.nan,
                    "normality_shapiro_p_age2": shapiro_p60 if not n60 else np.nan,
                    "normality_n_too_small": n12 or n60,
                    "variance_levene_stat": levene_stat,
                    "variance_levene_p": levene_p,
                })
            except Exception:
                pass
        except Exception as e:
            rows.append({
                "layer": layer, "age1": "P12", "age2": "P60+", "test": "Mann-Whitney",
                "statistic": np.nan, "p-value": np.nan, "note": str(e),
                "normality_shapiro_p_age1": shapiro_p12 if not n12 else np.nan,
                "normality_shapiro_p_age2": shapiro_p60 if not n60 else np.nan,
                "normality_n_too_small": n12 or n60,
                "variance_levene_stat": levene_stat,
                "variance_levene_p": levene_p,
            })
    out = pd.DataFrame(rows)
    out.to_csv(output_dir / "stats_line172_V1AL_L23low_L5_P13_vs_P60.csv", index=False)
    tables_dir.mkdir(parents=True, exist_ok=True)
    out.to_csv(tables_dir / "Stats_line172_V1AL_L23low_L5_P13_vs_P60.csv", index=False)
    return out

def p12_vs_p60_welch_projection_layers(
    df, projection_type, layers, output_dir, tables_dir, output_stem, note="P12 reported as P13 in text"
):
    """
    Cross-age comparison (P12 vs P60+) per layer for one projection type.
    Writes mean, SEM, n, Welch's t statistic, and p-value.
    Works on any long-format occupancy frame (e.g. df_each or df_all_dp).
    """
    sub = df[
        (df["projection_type"] == projection_type) &
        (df["layer"].isin(layers)) &
        (df["age"].isin(["P12", "P60+"]))
    ].copy()
    if sub.empty:
        return pd.DataFrame()

    rows = []
    for layer in layers:
        p12_vals = sub[(sub["age"] == "P12") & (sub["layer"] == layer)]["pct"].dropna().values
        p60_vals = sub[(sub["age"] == "P60+") & (sub["layer"] == layer)]["pct"].dropna().values
        n_age1 = len(p12_vals)
        n_age2 = len(p60_vals)
        mean_age1 = float(np.mean(p12_vals)) if n_age1 > 0 else np.nan
        mean_age2 = float(np.mean(p60_vals)) if n_age2 > 0 else np.nan
        sem_age1 = float(np.std(p12_vals, ddof=1) / np.sqrt(n_age1)) if n_age1 >= 2 else np.nan
        sem_age2 = float(np.std(p60_vals, ddof=1) / np.sqrt(n_age2)) if n_age2 >= 2 else np.nan

        t_welch, p_welch = np.nan, np.nan
        if n_age1 >= 2 and n_age2 >= 2:
            try:
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore")
                    t_welch, p_welch = ttest_ind(p12_vals, p60_vals, equal_var=False)
            except Exception:
                pass

        rows.append({
            "projection_type": projection_type,
            "layer": layer,
            "age1": "P12",
            "age2": "P60+",
            "n_age1": n_age1,
            "mean_age1": mean_age1,
            "sem_age1": sem_age1,
            "n_age2": n_age2,
            "mean_age2": mean_age2,
            "sem_age2": sem_age2,
            "welch_t_statistic": t_welch,
            "welch_p_value": p_welch,
            "note": note,
        })

    out = pd.DataFrame(rows)
    output_path = output_dir / f"{output_stem}.csv"
    tables_path = tables_dir / f"Stats_{output_stem}.csv"
    out.to_csv(output_path, index=False)
    tables_dir.mkdir(parents=True, exist_ok=True)
    out.to_csv(tables_path, index=False)
    return out

def parse_args():
    parser = argparse.ArgumentParser(description="Run CTB layer occupancy statistics.")
    parser.add_argument(
        "--data-dir",
        type=Path,
        default=DEFAULT_DATA_DIR,
        help="Input dataset directory with Prism-exported .txt files (default: data/).",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=DEFAULT_OUTPUT_DIR,
        help="Output directory for generated CSV files (default: output/).",
    )
    return parser.parse_args()

def main():
    global DATA_DIR, OUTPUT_DIR, TABLES_DIR
    args = parse_args()
    DATA_DIR = args.data_dir.resolve()
    OUTPUT_DIR = args.output_dir.resolve()
    TABLES_DIR = OUTPUT_DIR / "tables"

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    TABLES_DIR.mkdir(parents=True, exist_ok=True)
    write_each_type100_spreadsheet_layout(DATA_DIR, OUTPUT_DIR / "each_type100_for_spreadsheet.csv")
    write_each_type100_spreadsheet_layout(DATA_DIR, TABLES_DIR / "Stats_each_type100_for_spreadsheet.csv")
    df_each, df_all_dp = load_all_data(DATA_DIR)
    if df_each.empty and df_all_dp.empty:
        print("No data loaded. Check DATA_DIR and file names.")
        return
    # Table 1: combined 100% (Fig 1L)
    t1_long = run_table_anovas(df_all_dp, OUTPUT_DIR / "table1_layer_occupancy_combined_100pct_anova.csv", "Table1")
    write_long_anova_stars(t1_long, OUTPUT_DIR / "table1_layer_occupancy_combined_100pct_anova_stars.csv")
    write_table_s2_style(t1_long, TABLES_DIR / "NewTable1_layer_occupancy_combined100_oneway_anova.csv")
    write_anova_stars_table(t1_long, TABLES_DIR / "NewTable1_layer_occupancy_combined100_oneway_anova_stars.csv", "New Table 1")
    write_table_s2_tukey_blocks(df_all_dp, TABLES_DIR, "NewTable1_combined100", "New Table 1")
    write_table_s2_fisher_blocks(df_all_dp, TABLES_DIR, "NewTable1_combined100", "New Table 1")
    write_table_s2_posthoc_blocks(df_all_dp, TABLES_DIR, "NewTable1_combined100", "New Table 1", students_t_3x3_symbols, "Student's t (equal variance)", "Student")
    write_table_s2_posthoc_blocks(df_all_dp, TABLES_DIR, "NewTable1_combined100", "New Table 1", welch_t_3x3_symbols, "Welch's t (unequal variance)", "Welch")
    # Table 2: each type 100%
    t2_long = run_table_anovas(df_each, OUTPUT_DIR / "table2_layer_occupancy_each_type_100pct_anova.csv", "Table2")
    write_long_anova_stars(t2_long, OUTPUT_DIR / "table2_layer_occupancy_each_type_100pct_anova_stars.csv")
    write_table_s2_style(t2_long, TABLES_DIR / "NewTable2_layer_occupancy_each_type100_oneway_anova.csv")
    write_anova_stars_table(t2_long, TABLES_DIR / "NewTable2_layer_occupancy_each_type100_oneway_anova_stars.csv", "New Table 2")
    write_table_s2_tukey_blocks(df_each, TABLES_DIR, "NewTable2_each_type100", "New Table 2")
    write_table_s2_fisher_blocks(df_each, TABLES_DIR, "NewTable2_each_type100", "New Table 2")
    write_table_s2_posthoc_blocks(df_each, TABLES_DIR, "NewTable2_each_type100", "New Table 2", students_t_3x3_symbols, "Student's t (equal variance)", "Student")
    write_table_s2_posthoc_blocks(df_each, TABLES_DIR, "NewTable2_each_type100", "New Table 2", welch_t_3x3_symbols, "Welch's t (unequal variance)", "Welch")
    # Sentence-level stats (also written to output/tables/ by each function)
    line165_v1pm_l5_dominant(df_each, OUTPUT_DIR, TABLES_DIR)
    line171_v1pm_l23up_l5_high(df_each, OUTPUT_DIR, TABLES_DIR)
    line172_v1al_p12_vs_p60(df_each, OUTPUT_DIR, TABLES_DIR)
    p12_vs_p60_welch_projection_layers(
        df_each, "V1 to PM", ["L2/3up", "L2/3low", "L5"], OUTPUT_DIR, TABLES_DIR,
        "stats_p12_vs_p60_welch_V1PM_layers"
    )
    p12_vs_p60_welch_projection_layers(
        df_each, "V1 to AL", ["L2/3up", "L2/3low", "L5"], OUTPUT_DIR, TABLES_DIR,
        "stats_p12_vs_p60_welch_V1AL_layers"
    )
    if not df_all_dp.empty:
        _welch_note_combined = (
            "P12 reported as P13 in text; combined100 (% of all PM+AL datapoints, Prism export)"
        )
        p12_vs_p60_welch_projection_layers(
            df_all_dp,
            "V1 to PM",
            ["L2/3up", "L2/3low", "L5"],
            OUTPUT_DIR,
            TABLES_DIR,
            "stats_p12_vs_p60_welch_combined100_V1PM_layers",
            note=_welch_note_combined,
        )
        p12_vs_p60_welch_projection_layers(
            df_all_dp,
            "V1 to AL",
            ["L2/3up", "L2/3low", "L5"],
            OUTPUT_DIR,
            TABLES_DIR,
            "stats_p12_vs_p60_welch_combined100_V1AL_layers",
            note=_welch_note_combined,
        )
    print("Done. Outputs in:", OUTPUT_DIR, "and revision tables in:", TABLES_DIR)

if __name__ == "__main__":
    main()
