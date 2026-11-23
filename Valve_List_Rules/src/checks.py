"""Quality checks after the merge. Run:  python src/checks.py [--seed N]

Exit code 0 if all checks pass, 1 if any check fails.
"""
import random
import re
import sys
from pathlib import Path

import openpyxl
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
from analysis import ROOT, load_config, load_overrides, project_name  # noqa: E402
from inventory import find_files  # noqa: E402
from merge import BASE_COLUMNS, build_columns, display_text, load_column_map, select_data_sheets  # noqa: E402
from numconv import convert_value, format_for_decimals  # noqa: E402
from readers import read_workbook_info  # noqa: E402

OUT = ROOT / "output"
failures = []


def report(name, ok, detail=""):
    print("[%s] %s %s" % ("PASS" if ok else "FAIL", name, detail))
    if not ok:
        failures.append(name)


def load_outputs():
    log = pd.read_excel(OUT / "merge_log.xlsx")
    df = pd.read_parquet(OUT / "all_valves_merged.parquet")
    return log, df


def check_row_counts(log, df):
    per_file = df.groupby("SourceFile").size()
    bad = [(r["File"], r["Rows imported"], int(per_file.get(r["File"], 0))) for _, r in log.iterrows()
           if r["Rows imported"] != per_file.get(r["File"], 0)]
    report("row count per file == merge_log", not bad and log["Rows imported"].sum() == len(df),
           "(total %d)" % len(df) if not bad else str(bad))


def check_project_names(df):
    empty = df["Project"].isna() | (df["Project"].astype(str).str.strip() == "")
    report("no empty project name", not empty.any(), "(%d empty)" % empty.sum())


def check_no_deleted_rows(log, df):
    bad = 0
    for _, r in log.iterrows():
        if pd.notna(r["Deleted from row"]):
            bad += int((df[df["SourceFile"] == r["File"]]["SourceRow"] >= r["Deleted from row"]).sum())
        bad += int((df[df["SourceFile"] == r["File"]]["SourceRow"] <= r["Header row"]).sum())
    report("no rows from deleted section / header area", bad == 0, "(%d offending rows)" % bad)


def decimals_in(text):
    m = re.search(r"[.,](\d+)$", text.strip())
    return len(m.group(1)) if m else 0


def check_numeric_cells(df):
    """Every numeric xlsx cell must match the parquet text (value and displayed decimals)."""
    xlsx = OUT / "all_valves_merged.xlsx"
    if not xlsx.exists():
        report("xlsx numeric check", False, "xlsx missing (CSV fallback?)")
        return
    wb = openpyxl.load_workbook(xlsx, read_only=True)
    ws = wb["AllValves"]
    rows = ws.iter_rows()
    header = [c.value for c in next(rows)]
    col_idx = {n: i for i, n in enumerate(header)}
    data_cols = [n for n in header if n not in BASE_COLUMNS and n != "RowFlag"]
    n_num = n_bad = n_trailing = 0
    problems = []
    texts = {n: df[n].tolist() for n in data_cols}
    for r, row in enumerate(rows):
        for n in data_cols:
            cell = row[col_idx[n]]
            text = texts[n][r]
            if cell.value is None:
                if text is not None:
                    n_bad += 1
                    problems.append((r + 2, n, "empty vs %r" % text))
                continue
            if cell.data_type != "n" or isinstance(cell.value, bool):
                continue
            n_num += 1
            if hasattr(cell.value, "year"):
                continue
            if text is None:
                n_bad += 1
                problems.append((r + 2, n, "number vs empty text"))
                continue
            d = decimals_in(text) if re.search(r"[.,]\d+$", text) else 0
            try:
                same_value = abs(float(text.replace(",", ".")) - cell.value) <= 0.5 * 10 ** -d + 1e-12
            except ValueError:
                same_value = False
            fmt_ok = cell.number_format == "General" or cell.number_format == format_for_decimals(d)
            if re.search(r"\.\d*0$", text):
                n_trailing += 1  # e.g. "0.10" must carry format 0.00 (checked by fmt_ok)
            if not (same_value and fmt_ok):
                n_bad += 1
                problems.append((r + 2, n, "%r -> %r fmt %s" % (text, cell.value, cell.number_format)))
    wb.close()
    report("numeric cells: type, value and displayed decimals match", n_bad == 0 and n_num > 0,
           "(%d numeric cells, %d with trailing-zero decimals, %d problems) %s" % (n_num, n_trailing, n_bad, problems[:5]))


def check_sparse_columns(df):
    cols = [c for c in df.columns if c not in BASE_COLUMNS + ["RowFlag"] and not c.endswith("__num")]
    share = {c: df[c].notna().mean() for c in cols}
    sparse = {c: "%.2f%%" % (100 * s) for c, s in share.items() if s < 0.01}
    print("[INFO] columns filled in <1%% of rows: %s" % (sparse or "none"))


def check_random_files(df, cfg, seed):
    rng = random.Random(seed)
    overrides = load_overrides()
    colmap, drop_len = load_column_map(OUT / "header_inventory.xlsx")
    files = find_files(cfg)
    picked = []
    for ext in (".xls", ".xlsx", ".xlsm"):  # at least one per extension
        pool = [f for f in files if f.suffix.lower() == ext]
        if pool:
            picked.append(rng.choice(pool))
    rest = [f for f in files if f not in picked]
    picked += rng.sample(rest, min(5 - len(picked), len(rest)))
    total = bad = 0
    for path in picked:
        sheets, _ = read_workbook_info(path)
        mine = df[df["SourceFile"] == path.name]
        by_row = {(r.SourceSheet, r.SourceRow): i for i, r in enumerate(mine.itertuples())}
        candidates = []
        for name, grid, header, deleted in select_data_sheets(path.name, sheets, cfg, overrides):
            cols, _, _ = build_columns(header["values"], colmap, drop_len)
            for (sheet, srow), idx in by_row.items():
                if sheet == name:
                    candidates += [(name, grid, srow, i, cname, idx) for i, cname in cols
                                   if srow - 1 < len(grid) and i < len(grid[srow - 1])]
        sample = rng.sample(candidates, min(10, len(candidates)))
        mismatches = []
        for name, grid, srow, i, cname, idx in sample:
            raw = grid[srow - 1][i]
            expected = display_text(raw, convert_value(raw, cname, cfg))
            actual = mine.iloc[idx][cname]
            actual = None if pd.isna(actual) else actual
            total += 1
            if expected != actual:
                bad += 1
                mismatches.append((srow, cname, expected, actual))
        print("       %-12s %s: %d cells compared, %d mismatches %s" % (
            project_name(path.name)[0], path.suffix, len(sample), len(mismatches), mismatches[:3]))
    report("random file/cell comparison vs source", bad == 0 and total > 0, "(%d cells in %d files)" % (total, len(picked)))


def main():
    seed = int(sys.argv[sys.argv.index("--seed") + 1]) if "--seed" in sys.argv else 42
    cfg = load_config()
    log, df = load_outputs()
    print("Total rows: %d | files: %d" % (len(df), df["SourceFile"].nunique()))
    check_row_counts(log, df)
    check_project_names(df)
    check_no_deleted_rows(log, df)
    check_numeric_cells(df)
    check_sparse_columns(df)
    check_random_files(df, cfg, seed)
    print("\nFAILED CHECKS: %s" % (failures or "none"))
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
