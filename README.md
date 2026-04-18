# CTB Statistics Pipeline

Run the end-to-end analysis with:

`python3 run_ctb_layer_stats.py`

This uses default paths:
- input: `data/`
- output: `output/`

## Run archived update datasets

Use `--data-dir` and `--output-dir` to target a specific dataset and output folder.

### update_1

`python3 run_ctb_layer_stats.py --data-dir data/update_1 --output-dir output/update_1`

### update_2

`python3 run_ctb_layer_stats.py --data-dir data/update_2 --output-dir output/update_2`

## Regenerate `All Stats for revision.xlsx` per run (format-safe)

After running `run_ctb_layer_stats.py` for each dataset, regenerate the run-specific Excel summaries with:

`python3 update_all_stats_workbook.py`

With no arguments, the script finds **every** subdirectory of `output/` that is ready for the full revision workbook: it must contain `tables/` **and** the cross-age Welch CSVs `stats_p12_vs_p60_welch_V1PM_layers.csv` and `stats_p12_vs_p60_welch_V1AL_layers.csv` at the run folder root (older archives without those are skipped with a stderr message). Runs are built in natural sort order (`update_2` before `update_10`). The **last** run’s workbook is copied to repo-root `All Stats for revision.xlsx`.

Use `--runs NAME ...` to restrict to specific folders (e.g. `--runs update_1` only). Use `--no-sync-root` to skip copying to repo root.

### Important formatting rule

`update_all_stats_workbook.py` is intentionally **value-only**:
- It loads the clean template from `templates/All Stats for revision.xlsx` (baseline layout without Welch tabs).
- It updates existing cell values using run CSV outputs.
- It does **not** modify styles, borders, fills, merged cells, or sheet structure.

### CSV sources used by the updater

- `output/<run>/table1_layer_occupancy_combined_100pct_anova_stars.csv`
- `output/<run>/table2_layer_occupancy_each_type_100pct_anova_stars.csv`
- `output/<run>/tables/NewTable1_combined100*.csv`
- `output/<run>/tables/NewTable2_each_type100*.csv`
- `output/<run>/stats_line165_V1PM_L5_dominant_P3_P6.csv`
- `output/<run>/stats_line171_V1PM_L23up_L5_high.csv`
- `output/<run>/stats_line172_V1AL_L23low_L5_P13_vs_P60.csv`
- `output/<run>/stats_p12_vs_p60_welch_V1PM_layers.csv`
- `output/<run>/stats_p12_vs_p60_welch_V1AL_layers.csv`
- `output/<run>/stats_p12_vs_p60_welch_combined100_V1PM_layers.csv` (same Welch layout, **combined100** / all-datapoints %)
- `output/<run>/stats_p12_vs_p60_welch_combined100_V1AL_layers.csv` (same; not used by `update_all_stats_workbook.py`)

### Welch tabs generated in workbook

`update_all_stats_workbook.py` now adds four Welch-focused tabs to each run workbook:
- `Welch_combined100`
- `Welch_each100`
- `Stats_p12p60_Welch_V1PM`
- `Stats_p12p60_Welch_V1AL`

How these are built:
- `Welch_combined100` is cloned from `Students_combined100` and populated from `NewTable1_combined100_Welch_*.csv`.
- `Welch_each100` is cloned from `students_each100` and populated from `NewTable2_each_type100_Welch_*.csv`.
- `Stats_p12p60_Welch_V1PM` and `Stats_p12p60_Welch_V1AL` are cloned from `Stats_line172_V1AL_L23low_L5_P1` and populated from the new cross-age Welch CSV outputs.

### Maintainer notes for future agents

- Keep updates label-driven (sheet row/column labels) instead of hardcoding lots of absolute coordinates.
- Preserve workbook styling by avoiding any `openpyxl` style assignments.
- If new tables are added to `run_ctb_layer_stats.py`, extend `update_all_stats_workbook.py` mappings and add a quick spot-check against source CSV values.
- If Welch output filenames or layer sets change, update both matrix-prefix mapping and cross-age Welch tab population in `update_all_stats_workbook.py`.
