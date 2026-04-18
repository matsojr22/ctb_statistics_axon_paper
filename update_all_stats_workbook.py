#!/usr/bin/env python3
"""
Populate run-specific copies of "All Stats for revision.xlsx" from output CSVs.

Formatting-safe behavior:
- Uses the clean template under templates/ (not the repo-root file) so Welch tabs
  are not duplicated on re-runs.
- Writes values only to existing cells
- Never modifies styles, borders, column widths, merges, or sheet structure

After each run build, the filled workbook is copied to repo root
``All Stats for revision.xlsx`` so that path is a complete revision file (including
Welch). When building multiple runs in one invocation, the last run overwrites root.
"""
from __future__ import annotations

import argparse
import csv
import re
import shutil
import sys
from pathlib import Path
from typing import Dict, Tuple

import pandas as pd
from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parent
OUTPUT_ROOT = ROOT / "output"
TEMPLATE = ROOT / "templates" / "All Stats for revision.xlsx"
ROOT_WORKBOOK = ROOT / "All Stats for revision.xlsx"


def _natural_sort_key(name: str):
    parts = re.split(r"(\d+)", name)
    return tuple(int(p) if p.isdigit() else p.lower() for p in parts)


# Cross-age Welch tabs require these; older archived output/ folders may not have them.
_WORKBOOK_REQUIRED_FILES = (
    "stats_p12_vs_p60_welch_V1PM_layers.csv",
    "stats_p12_vs_p60_welch_V1AL_layers.csv",
)


def run_dir_ready_for_workbook(run_dir: Path) -> bool:
    if not run_dir.is_dir() or not (run_dir / "tables").is_dir():
        return False
    return all((run_dir / name).is_file() for name in _WORKBOOK_REQUIRED_FILES)


def discover_output_runs() -> list[str]:
    """
    Subdirectories of output/ that have tables/ and all CSV inputs this workbook
    builder expects (including cross-age Welch outputs).
    """
    if not OUTPUT_ROOT.is_dir():
        return []
    names: list[str] = []
    skipped: list[str] = []
    for p in OUTPUT_ROOT.iterdir():
        if not p.is_dir() or p.name.startswith("."):
            continue
        if run_dir_ready_for_workbook(p):
            names.append(p.name)
        elif (p / "tables").is_dir():
            skipped.append(p.name)
    names.sort(key=_natural_sort_key)
    for name in sorted(skipped, key=_natural_sort_key):
        print(
            f"Skipping {OUTPUT_ROOT / name}: missing one or more of "
            f"{', '.join(_WORKBOOK_REQUIRED_FILES)} (re-run stats pipeline for that dataset).",
            file=sys.stderr,
        )
    return names
LAYER_MAP = {
    "L2/3-Upper": "L2/3up",
    "L2/3-Lower": "L2/3low",
    "L4": "L4",
    "L5": "L5",
    "L6a": "L6a",
    "L6b": "L6b",
}
AGE_MAP = {
    "P3": "P3",
    "P6": "P6",
    "P12": "P12",
    "P60": "P60p",
}
PROJ_NORMALIZE = {
    "V1-AL": "V1-AL",
    "V1-PM": "V1-PM",
    "V1-AL+PM": "V1-AL+PM",
}
LAYER_ORDER = ["L2/3up", "L2/3low", "L5"]


def parse_matrix_csv(path: Path) -> Dict[str, Dict[Tuple[str, str], str]]:
    """
    Parse Table-S2-style CSV with repeated layer blocks into:
      {layer_name: {(row_proj, col_proj): value}}
    """
    blocks: Dict[str, Dict[Tuple[str, str], str]] = {}
    with path.open(newline="") as f:
        rows = list(csv.reader(f))

    i = 0
    while i < len(rows):
        row = rows[i]
        if row and row[0] in {"L2/3up", "L2/3low", "L4", "L5", "L6a", "L6b"} and len(row) >= 4:
            layer = row[0]
            col_proj = row[1:4]
            mat: Dict[Tuple[str, str], str] = {}
            for r in range(i + 1, min(i + 4, len(rows))):
                rr = rows[r]
                if len(rr) >= 4 and rr[0] in {"V1-AL", "V1-PM", "V1-AL+PM"}:
                    row_proj = rr[0]
                    for cp, val in zip(col_proj, rr[1:4]):
                        mat[(row_proj, cp)] = val
            blocks[layer] = mat
            i += 4
        else:
            i += 1
    return blocks


def update_oneway_sheet(ws, stars_csv: Path) -> None:
    stars = pd.read_csv(stars_csv)
    # Build lookup by (layer, age) from long-form stars CSV.
    lookup: Dict[Tuple[str, str], str] = {}
    for _, r in stars.iterrows():
        layer = str(r["layer"])
        age = str(r["age"])
        sig = str(r["significance"])
        lookup[(layer, age)] = sig

    # Sheet layout is fixed: A2:E8 with layer rows and age columns
    age_cols = {"P3": 2, "P6": 3, "P12": 4, "P60+": 5}
    for row in range(3, 9):
        layer = ws.cell(row=row, column=1).value
        if not layer:
            continue
        layer = str(layer)
        for age, col in age_cols.items():
            key = (layer, age)
            if key in lookup:
                ws.cell(row=row, column=col, value=lookup[key])


def update_matrix_sheet(ws, tables_dir: Path, file_prefix: str) -> None:
    # Age blocks live at C/F/I/L on row 4 in this workbook.
    age_base_cols = [3, 6, 9, 12]
    for base_col in age_base_cols:
        age_label = ws.cell(row=4, column=base_col).value
        if not age_label:
            continue
        age_label = str(age_label)
        age_file_part = AGE_MAP.get(age_label)
        if not age_file_part:
            continue

        matrix_csv = tables_dir / f"{file_prefix}_{age_file_part}.csv"
        if not matrix_csv.exists():
            continue
        blocks = parse_matrix_csv(matrix_csv)

        # Layer blocks start on rows 5,10,15,... with 5-row stride.
        for layer_header_row in [5, 10, 15, 20, 25, 30]:
            sheet_layer = ws.cell(row=layer_header_row, column=2).value
            if not sheet_layer:
                continue
            csv_layer = LAYER_MAP.get(str(sheet_layer))
            if not csv_layer or csv_layer not in blocks:
                continue
            mat = blocks[csv_layer]

            # Projection labels are in header row at base_col..base_col+2.
            col_proj = []
            for c in range(base_col, base_col + 3):
                p = ws.cell(row=layer_header_row, column=c).value
                col_proj.append(PROJ_NORMALIZE.get(str(p), str(p)))

            # 3x3 values on next 3 rows; row projection name in col B.
            for r_off in range(1, 4):
                target_row = layer_header_row + r_off
                row_proj = ws.cell(row=target_row, column=2).value
                if not row_proj:
                    continue
                row_proj = PROJ_NORMALIZE.get(str(row_proj), str(row_proj))
                for c_off in range(3):
                    target_col = base_col + c_off
                    cp = col_proj[c_off]
                    val = mat.get((row_proj, cp))
                    if val is not None:
                        ws.cell(row=target_row, column=target_col, value=val)


def update_stats_sheet(ws, csv_path: Path, key_cols, value_cols) -> None:
    """
    Generic update for line-stat sheets:
    - Build source row lookup by key tuple
    - For each existing workbook row, if key exists in lookup, overwrite value cols only
    """
    df = pd.read_csv(csv_path)
    df.columns = [str(c).lower() for c in df.columns]
    key_cols = [k.lower() for k in key_cols]
    value_cols = [v.lower() for v in value_cols]
    src = {}
    for _, r in df.iterrows():
        key = tuple(str(r[k]) for k in key_cols if k in r.index)
        if len(key) != len(key_cols):
            continue
        src[key] = r

    # Detect worksheet columns by header row 1 text
    header_to_col = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=c).value
        if isinstance(v, str) and v:
            header_to_col[v.lower()] = c

    # Only write rows that already exist in workbook
    for row in range(2, ws.max_row + 1):
        key_vals = []
        missing_key = False
        for k in key_cols:
            sheet_col = header_to_col.get(k.lower())
            if not sheet_col:
                missing_key = True
                break
            v = ws.cell(row=row, column=sheet_col).value
            if v is None:
                missing_key = True
                break
            key_vals.append(str(v))
        if missing_key:
            continue

        key = tuple(key_vals)
        if key not in src:
            continue
        src_row = src[key]
        for col_name in value_cols:
            sheet_col = header_to_col.get(col_name.lower())
            if not sheet_col:
                continue
            if col_name.lower() not in src_row.index:
                continue
            ws.cell(row=row, column=sheet_col, value=src_row[col_name.lower()])


def create_welch_cross_age_sheet(wb, source_sheet_name: str, new_sheet_name: str, csv_path: Path, projection_label: str) -> None:
    """
    Clone a styled source sheet and populate it with P12 vs P60+ Welch summary rows.
    """
    ws = wb.copy_worksheet(wb[source_sheet_name])
    ws.title = new_sheet_name

    # Keep formatting from cloned sheet; rewrite values only.
    ws.cell(row=1, column=1, value=f"P12 vs P60+ Welch summary ({projection_label})")
    headers = [
        "layer",
        "age1",
        "age2",
        "n_age1",
        "mean_age1",
        "sem_age1",
        "n_age2",
        "mean_age2",
        "sem_age2",
        "welch_t_statistic",
        "welch_p_value",
    ]
    for i, h in enumerate(headers, start=1):
        ws.cell(row=2, column=i, value=h)

    df = pd.read_csv(csv_path)
    df = df[df["layer"].isin(LAYER_ORDER)].copy()
    df["layer"] = pd.Categorical(df["layer"], categories=LAYER_ORDER, ordered=True)
    df = df.sort_values("layer")

    target_cols = [
        "layer",
        "age1",
        "age2",
        "n_age1",
        "mean_age1",
        "sem_age1",
        "n_age2",
        "mean_age2",
        "sem_age2",
        "welch_t_statistic",
        "welch_p_value",
    ]
    for row_idx, (_, r) in enumerate(df.iterrows(), start=3):
        for col_idx, col_name in enumerate(target_cols, start=1):
            ws.cell(row=row_idx, column=col_idx, value=r[col_name])


def build_for_run(run_name: str, *, sync_root: bool) -> Path:
    if not TEMPLATE.is_file():
        raise FileNotFoundError(
            f"Missing template workbook: {TEMPLATE}\n"
            "Copy the clean 12-tab baseline from an earlier revision into that path "
            f"(e.g. cp {ROOT_WORKBOOK!s} {TEMPLATE!s} while root is still template-only)."
        )
    run_dir = ROOT / "output" / run_name
    tables_dir = run_dir / "tables"
    out_path = run_dir / "All Stats for revision.xlsx"

    wb = load_workbook(TEMPLATE)

    # 1) Stars ANOVA sheets
    update_oneway_sheet(
        wb["oneway_ANOVA_combined100"],
        run_dir / "table1_layer_occupancy_combined_100pct_anova_stars.csv",
    )
    update_oneway_sheet(
        wb["oneway_ANOVA_each100"],
        run_dir / "table2_layer_occupancy_each_type_100pct_anova_stars.csv",
    )

    # 2) Matrix post-hoc sheets
    matrix_map = {
        "Fishers_layers_combined100": "NewTable1_combined100_Prism",
        "Fishers_layers_each100": "NewTable2_each_type100_Prism",
        "Students_combined100": "NewTable1_combined100_Student",
        "students_each100": "NewTable2_each_type100_Student",
        "TUKEY_layers_combined100": "NewTable1_combined100",
        "TUKEY_layers_each100": "NewTable2_each_type100",
    }
    for sheet_name, prefix in matrix_map.items():
        update_matrix_sheet(wb[sheet_name], tables_dir, prefix)

    # 2b) Welch matrix tabs: clone Student layouts to preserve style
    wb.copy_worksheet(wb["Students_combined100"]).title = "Welch_combined100"
    wb.copy_worksheet(wb["students_each100"]).title = "Welch_each100"
    update_matrix_sheet(wb["Welch_combined100"], tables_dir, "NewTable1_combined100_Welch")
    update_matrix_sheet(wb["Welch_each100"], tables_dir, "NewTable2_each_type100_Welch")
    wb["Welch_combined100"].cell(row=1, column=1, value=(
        "New Table 1. One-way ANOVA with Welch's t (unequal variance) multiple comparisons of CTB+ neurons "
        "between projection types and layers (ns= not significant"
    ))
    wb["Welch_combined100"].cell(row=2, column=1, value="Post-hoc: Welch's t (unequal variance)")
    wb["Welch_each100"].cell(row=1, column=1, value=(
        "New Table 2. One-way ANOVA with Welch's t (unequal variance) multiple comparisons of CTB+ neurons "
        "between projection types and layers (ns= not significant"
    ))
    wb["Welch_each100"].cell(row=2, column=1, value="Post-hoc: Welch's t (unequal variance)")

    # 3) Standalone line-stat sheets (write existing rows only)
    update_stats_sheet(
        wb["Stats_line165_V1PM_L5_dominant"],
        run_dir / "stats_line165_V1PM_L5_dominant_P3_P6.csv",
        key_cols=["test", "layer_or_pair"],
        value_cols=[
            "p-value",
            "normality_shapiro_p_min",
            "normality_n_too_small",
            "variance_levene_stat",
            "variance_levene_p",
        ],
    )
    update_stats_sheet(
        wb["Stats_line171_V1PM_L23up_L5_hig"],
        run_dir / "stats_line171_V1PM_L23up_L5_high.csv",
        key_cols=["age", "test", "layer_or_pair"],
        value_cols=[
            "statistic",
            "p-value",
            "normality_shapiro_p_min",
            "normality_n_too_small",
            "variance_levene_stat",
            "variance_levene_p",
        ],
    )
    update_stats_sheet(
        wb["Stats_line172_V1AL_L23low_L5_P1"],
        run_dir / "stats_line172_V1AL_L23low_L5_P13_vs_P60.csv",
        key_cols=["layer", "age1", "age2", "test"],
        value_cols=[
            "statistic",
            "p-value",
            "normality_shapiro_p_age1",
            "normality_shapiro_p_age2",
            "normality_n_too_small",
            "variance_levene_stat",
            "variance_levene_p",
        ],
    )

    # 4) Cross-age Welch sheets (new PM and AL outputs)
    create_welch_cross_age_sheet(
        wb,
        source_sheet_name="Stats_line172_V1AL_L23low_L5_P1",
        new_sheet_name="Stats_p12p60_Welch_V1PM",
        csv_path=run_dir / "stats_p12_vs_p60_welch_V1PM_layers.csv",
        projection_label="V1 to PM",
    )
    create_welch_cross_age_sheet(
        wb,
        source_sheet_name="Stats_line172_V1AL_L23low_L5_P1",
        new_sheet_name="Stats_p12p60_Welch_V1AL",
        csv_path=run_dir / "stats_p12_vs_p60_welch_V1AL_layers.csv",
        projection_label="V1 to AL",
    )

    wb.save(out_path)
    if sync_root:
        shutil.copy2(out_path, ROOT_WORKBOOK)
    return out_path


def main() -> None:
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument(
        "--runs",
        nargs="*",
        default=None,
        metavar="NAME",
        help=(
            "Output run folder names under output/. "
            "If omitted, every subdirectory of output/ that contains tables/ is built "
            "(sorted naturally, e.g. update_2 before update_10)."
        ),
    )
    p.add_argument(
        "--no-sync-root",
        action="store_true",
        help="Do not copy the last built workbook to repo-root All Stats for revision.xlsx",
    )
    args = p.parse_args()
    runs = list(args.runs) if args.runs else discover_output_runs()
    if not runs:
        raise SystemExit(
            f"No run folders to build. Add subdirs under {OUTPUT_ROOT} with a tables/ folder, "
            "or pass explicit names: --runs update_1 update_2"
        )
    sync_root = not args.no_sync_root
    for i, run in enumerate(runs):
        # Only the final run overwrites repo root (each run still gets output/<name>/).
        last = i == len(runs) - 1
        out = build_for_run(run, sync_root=sync_root and last)
        print(f"Wrote: {out}")
    if sync_root and runs:
        print(f"Synced root (from last run {runs[-1]!r}): {ROOT_WORKBOOK}")


if __name__ == "__main__":
    main()
