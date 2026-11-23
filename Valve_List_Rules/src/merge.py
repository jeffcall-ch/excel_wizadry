"""Step 2 - merge all DATA sheets into one list.

Writes output/all_valves_merged.xlsx (or .csv above max_xlsx_rows), all_valves_merged.parquet and
merge_log.xlsx. Source files are only read.
Run:  python src/merge.py
"""
import logging
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl
import pandas as pd
import yaml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from analysis import (ROOT, filled, load_config, load_overrides, load_yaml, normalize_header,  # noqa: E402
                      project_name, row_looks_deleted, text_of)
from inventory import analyse_sheet, find_files  # noqa: E402
from numconv import convert_value, decimals_from_format  # noqa: E402
from readers import ReadError, find_empty_formulas, read_workbook_info  # noqa: E402

log = logging.getLogger("merge")
BASE_COLUMNS = ["Project", "SourceFile", "SourceSheet", "SourceRow"]
ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
BLOCK_REASONS = {"blocked_column", "material_code", "thousands_ambiguous", "leading_zero", "scientific"}


# ------------------------------------------------------------ column map
def load_column_map(header_inventory_path):
    """Read src/column_map.yaml; create an identity starter from header_inventory if missing."""
    path = ROOT / "src" / "column_map.yaml"
    if not path.exists():
        ws = openpyxl.load_workbook(header_inventory_path, read_only=True).active
        raws = [(r[0], (r[3] or "").split(" || ")[0]) for r in list(ws.iter_rows(values_only=True))[1:]]
        data = {"drop_columns_with_header_longer_than": 100, "mappings": {k: v or k for k, v in raws}}
        path.write_text(yaml.safe_dump(data, allow_unicode=True, sort_keys=False), encoding="utf-8")
        log.warning("column_map.yaml did not exist: wrote identity starter version")
    data = load_yaml(path, {})
    return data.get("mappings") or {}, data.get("drop_columns_with_header_longer_than", 0)


def build_columns(header_values, colmap, drop_len):
    """Return (columns [(source_col_index, canonical_name)], unmapped names, dropped descriptions)."""
    cols, unmapped, dropped, seen = [], [], [], Counter()
    for i, raw in enumerate(header_values):
        if not raw:
            continue
        if drop_len and len(raw) > drop_len:
            dropped.append("col %d (header %d chars)" % (i + 1, len(raw)))
            continue
        name = colmap.get(raw.lower())
        if name is None:
            name = raw
            unmapped.append(raw)
        seen[name] += 1
        cols.append((i, name if seen[name] == 1 else "%s (%d)" % (name, seen[name])))
    return cols, unmapped, dropped


# ------------------------------------------------------------- row logic
def row_flags(row, cfg, rx_subtotal):
    flags = []
    texts = [text_of(c) for c in row if text_of(c)]
    if len(texts) <= cfg["note_max_filled_cells"]:
        flags.append("possible_note")
    if any(rx_subtotal.match(t) for t in texts):
        flags.append("possible_subtotal")
    if row_looks_deleted(row, cfg):
        flags.append("possible_deleted_single")
    return ";".join(flags)


def is_repeated_header(row, header_low):
    n = filled(row)
    if n < 3:
        return False
    same = sum(1 for i, c in enumerate(row) if text_of(c) and i < len(header_low)
               and normalize_header(text_of(c)).lower() == header_low[i])
    return same >= 0.7 * n


def display_text(raw, conv):
    """The cell as shown in the source (kept as text in the parquet file)."""
    v = raw.value
    if conv.kind == "empty":
        return None
    if conv.kind == "date":
        return v.strftime("%Y-%m-%d")
    if conv.kind == "bool":
        return "TRUE" if v else "FALSE"
    if isinstance(v, (int, float)):
        d = decimals_from_format(raw.number_format)
        if d is not None:
            return "%.*f" % (d, v)
        return str(int(v)) if float(v).is_integer() else format(v, ".15g")
    return ILLEGAL.sub("", str(v))


def select_data_sheets(file_name, sheets, cfg, overrides):
    """Sheets classified DATA (same logic as inventory). Returns [(name, grid, header, deleted)]."""
    out = []
    for idx, (name, grid) in enumerate(sheets.items()):
        header, deleted, cls, *_ = analyse_sheet(idx, name, grid, cfg, overrides.get(file_name))
        if cls == "DATA":
            out.append((name, grid, header, deleted))
    return out


# ------------------------------------------------------------- one file
def merge_file(path, cfg, overrides, colmap, drop_len):
    proj, flagged = project_name(path.name)
    entry = {"Project": proj, "File": path.name, "Extension": path.suffix.lower(), "Reader": "",
             "Sheet used": "", "Header row": None, "Deleted from row": None, "Rows imported": 0,
             "Rows excluded (deleted section)": 0, "Dropped: empty rows": 0, "Dropped: repeated header rows": 0,
             "Rows flagged": "", "Cells converted to numbers": 0, "Decimal-comma conversions": 0,
             "Kept as text (blocked conversion)": "", "Unmapped columns": "", "Dropped columns": "",
             "Unnamed columns with data": "", "Empty-formula warnings": "", "Notes": "flagged: no '_' prefix" if flagged else "",
             "Errors": ""}
    records = []
    try:
        sheets, reader = read_workbook_info(path)
    except ReadError as exc:
        entry["Errors"] = str(exc)
        log.error("FAILED %s: %s", path.name, exc)
        return entry, records
    entry["Reader"] = reader
    data_sheets = select_data_sheets(path.name, sheets, cfg, overrides)
    if not data_sheets:
        entry["Errors"] = "no DATA sheet found"
        return entry, records
    rx_subtotal = re.compile(cfg["subtotal_regex"], re.IGNORECASE)
    blocked, flags_count, unmapped, dropped, unnamed, empty_formulas = Counter(), Counter(), [], [], [], []
    for sheet_name, grid, header, deleted in data_sheets:
        entry["Sheet used"] += ("; " if entry["Sheet used"] else "") + sheet_name
        entry["Header row"], entry["Deleted from row"] = header["row"], deleted[0] if deleted else None
        end = deleted[0] - 1 if deleted else len(grid)
        entry["Rows excluded (deleted section)"] += len(grid) - end
        cols, un, dr = build_columns(header["values"], colmap, drop_len)
        unmapped += un
        dropped += dr
        named = {i for i, _ in cols}
        header_low = [v.lower() for v in header["values"]]
        extra = sum(1 for r in grid[header["row"]:end] for i, c in enumerate(r)
                    if i not in named and text_of(c) and header["values"][i] == "")
        if extra:
            unnamed.append("%s: %d cells" % (sheet_name, extra))
        if reader == "openpyxl":
            for r, c in find_empty_formulas(path, sheet_name, grid):
                if r > header["row"] and r <= end and c - 1 in named:
                    empty_formulas.append(dict(cols)[c - 1])
        for r in range(header["row"], end):
            row = grid[r]
            if filled(row) == 0:
                entry["Dropped: empty rows"] += 1
                continue
            if is_repeated_header(row, header_low):
                entry["Dropped: repeated header rows"] += 1
                continue
            flags = row_flags(row, cfg, rx_subtotal)
            for f in filter(None, flags.split(";")):
                flags_count[f] += 1
            cells = {}
            for i, name in cols:
                raw = row[i] if i < len(row) else None
                if raw is None:
                    continue
                conv = convert_value(raw, name, cfg)
                if conv.kind == "number":
                    entry["Cells converted to numbers"] += isinstance(raw.value, str)
                    entry["Decimal-comma conversions"] += conv.decimal_comma
                elif conv.kind == "text" and conv.reason in BLOCK_REASONS:
                    blocked[(name, conv.reason)] += 1
                cells[name] = (conv, display_text(raw, conv))
            records.append({"Project": proj, "SourceFile": path.name, "SourceSheet": sheet_name,
                            "SourceRow": r + 1, "RowFlag": flags, "cells": cells})
            entry["Rows imported"] += 1
    entry["Rows flagged"] = ", ".join("%s=%d" % kv for kv in sorted(flags_count.items()))
    entry["Kept as text (blocked conversion)"] = "; ".join("%s [%s]: %d" % (n, why, k) for (n, why), k in sorted(blocked.items()))
    entry["Unmapped columns"] = "; ".join(unmapped)
    entry["Dropped columns"] = "; ".join(dropped)
    entry["Unnamed columns with data"] = "; ".join(unnamed)
    entry["Empty-formula warnings"] = "; ".join("%s: %d" % kv for kv in sorted(Counter(empty_formulas).items()))
    if empty_formulas:
        log.warning("%s: %d formula cells without cached value", path.name, len(empty_formulas))
    return entry, records


# ---------------------------------------------------------------- output
def union_columns(records):
    order = []
    seen = set()
    for rec in records:
        for name in rec["cells"]:
            if name not in seen:
                seen.add(name)
                order.append(name)
    return order


def write_xlsx(records, columns, path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "AllValves"
    ws.append(BASE_COLUMNS + columns + ["RowFlag"])
    # track the row number ourselves: ws.max_row rescans all cells (quadratic)
    for r, rec in enumerate(records, start=2):
        for k, key in enumerate(BASE_COLUMNS, start=1):
            ws.cell(row=r, column=k, value=rec[key])
        for j, name in enumerate(columns):
            if name not in rec["cells"]:
                continue
            conv = rec["cells"][name][0]
            if conv.kind == "empty":
                continue
            cell = ws.cell(row=r, column=5 + j)
            cell.value = conv.value
            if isinstance(conv.value, str):
                cell.data_type = "s"  # text that starts with "=" must not become a formula
                cell.value = ILLEGAL.sub("", conv.value)
            elif conv.number_format != "General":
                cell.number_format = conv.number_format
        if rec["RowFlag"]:
            ws.cell(row=r, column=5 + len(columns), value=rec["RowFlag"])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:%s%d" % (openpyxl.utils.get_column_letter(5 + len(columns)), len(records) + 1)
    wb.save(path)


def to_dataframe(records, columns, cfg):
    data = defaultdict(list)
    num = defaultdict(list)
    for rec in records:
        for key in BASE_COLUMNS:
            data[key].append(rec[key])
        for name in columns:
            conv, text = rec["cells"].get(name, (None, None))
            data[name].append(text)
            num[name].append(float(conv.value) if conv is not None and conv.kind == "number" else None)
        data["RowFlag"].append(rec["RowFlag"] or None)
    df = pd.DataFrame(data)
    for name in columns:
        filled_n = df[name].notna().sum()
        n_num = sum(v is not None for v in num[name])
        if filled_n and n_num / filled_n >= cfg["parquet_num_min_share"]:
            df[name + "__num"] = pd.Series(num[name], dtype="float64")
    return df


def write_log(entries, path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "merge_log"
    cols = list(entries[0].keys())
    ws.append(cols)
    for e in entries:
        ws.append([e[c] for c in cols])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(path)


def run():
    out = ROOT / "output"
    out.mkdir(exist_ok=True)
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s",
                        handlers=[logging.StreamHandler(sys.stdout),
                                  logging.FileHandler(out / "merge.log", "w", encoding="utf-8")])
    cfg, overrides = load_config(), load_overrides()
    colmap, drop_len = load_column_map(out / "header_inventory.xlsx")
    entries, records = [], []
    for path in find_files(cfg):
        entry, recs = merge_file(path, cfg, overrides, colmap, drop_len)
        log.info("%s: %d rows imported, %d excluded as deleted section", path.name,
                 entry["Rows imported"], entry["Rows excluded (deleted section)"])
        entries.append(entry)
        records += recs
    columns = union_columns(records)
    df = to_dataframe(records, columns, cfg)
    df.to_parquet(out / "all_valves_merged.parquet", index=False)
    if len(records) > cfg["max_xlsx_rows"]:
        log.warning("MORE THAN %d ROWS (%d): writing CSV instead of xlsx", cfg["max_xlsx_rows"], len(records))
        df.to_csv(out / "all_valves_merged.csv", index=False, encoding="utf-8-sig")
    else:
        write_xlsx(records, columns, out / "all_valves_merged.xlsx")
    write_log(entries, out / "merge_log.xlsx")
    print("\nTotal rows: %d | columns: %d" % (len(records), len(columns)))
    for proj, n in df.groupby("Project").size().items():
        print("  %-18s %d" % (proj, n))
    print("Failed files:", [e["File"] for e in entries if e["Errors"]])


if __name__ == "__main__":
    run()
