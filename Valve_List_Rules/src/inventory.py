"""Step 1 - inventory of all valve-list workbooks (read-only).

Writes output/inventory.xlsx and output/header_inventory.xlsx and prints a summary.
Run:  python src/inventory.py
"""
import logging
import statistics
import sys
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
from analysis import (ROOT, count_single_deleted_rows, detect_header, filled, find_deleted_section,  # noqa: E402
                      load_config, load_overrides, normalize_header, project_name)
from readers import ReadError, read_workbook_info  # noqa: E402

log = logging.getLogger("inventory")

COLUMNS = ["file name", "relative path", "extension", "reader used", "project name", "project name flagged",
           "sheet name", "sheet index", "used rows", "used columns", "last used row", "header row",
           "header values", "classification", "confidence", "reason",
           "deleted start row", "deleted keyword", "rows in deleted section", "mid-list deleted-looking rows"]


def find_files(cfg):
    in_dir = ROOT / cfg["input_dir"]
    exts = {e.lower() for e in cfg["input_extensions"]}
    files = []
    for p in sorted(in_dir.rglob("*")):
        if not p.is_file() or p.suffix.lower() not in exts:
            continue
        if p.name.startswith("~$"):
            log.warning("skipping lock/temp file: %s", p)
            continue
        files.append(p)
    return files


def classify(idx, name, grid, header, n_data, fill_ratio, cfg, override_sheet):
    """Return (classification, confidence, reason)."""
    if override_sheet is not None:
        if name == override_sheet:
            return "DATA", 1.0, "forced by sheet_overrides.yaml"
        return "OTHER", 1.0, "another sheet forced as DATA by sheet_overrides.yaml"
    used = len(grid)
    hinted = any(h in name.lower() for h in cfg["cover_name_hints"])
    if header is None:
        if hinted or (idx == 0 and used < cfg["cover_max_rows"]):
            return "COVER", 0.8 if hinted else 0.6, "no header found; first/cover-named small sheet"
        return "OTHER", 0.7, "no header row with enough keywords"
    n_cols = sum(1 for v in header["values"] if v)
    if n_cols < cfg["data_min_columns"]:
        return "OTHER", 0.7, "header has only %d columns (lookup/helper table)" % n_cols
    if n_data >= cfg["data_min_rows"] and fill_ratio >= cfg["data_min_fill_ratio"]:
        conf = min(1.0, 0.5 + 0.1 * header["hits"] + (0.2 if n_data > 100 else 0))
        return "DATA", round(conf, 2), "header found, %d data rows, median fill %.0f%%" % (n_data, 100 * fill_ratio)
    if n_data >= cfg["unsure_min_rows"]:
        return "UNSURE", 0.4, "header found but only %d data rows / fill %.0f%%" % (n_data, 100 * fill_ratio)
    return "OTHER", 0.6, "header-like row but only %d rows below" % n_data


def analyse_sheet(idx, name, grid, cfg, ov):
    forced_header = ov.get("header_row") if ov and ov.get("sheet") == name else None
    header = detect_header(grid, cfg, forced_header)
    deleted, n_data, fill_ratio, mid = None, 0, 0.0, 0
    if header:
        hr = header["row"]
        ov_del = ov.get("deleted_from_row") if ov and ov.get("sheet") == name else None
        if ov_del is None:
            deleted = find_deleted_section(grid, hr, cfg)
        elif str(ov_del).lower() != "none":
            deleted = (int(ov_del), "(override)", len(grid) - int(ov_del) + 1)
        end = deleted[0] - 1 if deleted else len(grid)
        body = [r for r in grid[hr:end] if filled(r) > 0]
        n_data = len(body)
        width = max(sum(1 for v in header["values"] if v), 1)
        if body:
            fill_ratio = statistics.median(filled(r) for r in body) / width
        mid = count_single_deleted_rows(grid, hr + 1, end, cfg)
    cls, conf, reason = classify(idx, name, grid, header, n_data, fill_ratio, cfg, ov.get("sheet") if ov else None)
    return header, deleted, cls, conf, reason, mid


def run():
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s",
                        handlers=[logging.StreamHandler(sys.stdout),
                                  logging.FileHandler(ROOT / "output" / "inventory.log", "w", encoding="utf-8")])
    cfg, overrides = load_config(), load_overrides()
    (ROOT / cfg["output_dir"]).mkdir(exist_ok=True)
    rows, failed = [], []
    files = find_files(cfg)
    for path in files:
        proj, flagged = project_name(path.name)
        if flagged:
            log.warning("%s: no usable '_' prefix, project name set to %s", path.name, proj)
        try:
            sheets, reader = read_workbook_info(path)
        except ReadError as exc:
            log.error("FAILED %s: %s", path.name, exc)
            failed.append((path.name, str(exc)))
            continue
        base = {"file name": path.name, "relative path": str(path.relative_to(ROOT / cfg["input_dir"])),
                "extension": path.suffix.lower(), "reader used": reader, "project name": proj,
                "project name flagged": "yes" if flagged else ""}
        for idx, (name, grid) in enumerate(sheets.items()):
            header, deleted, cls, conf, reason, mid = analyse_sheet(idx, name, grid, cfg, overrides.get(path.name))
            rows.append({**base, "sheet name": name, "sheet index": idx + 1,
                         "used rows": sum(1 for r in grid if filled(r)), "used columns": len(grid[0]) if grid else 0,
                         "last used row": len(grid),
                         "header row": header["row"] if header else None,
                         "header values": " | ".join(v for v in header["values"] if v) if header else "",
                         "classification": cls, "confidence": conf, "reason": reason,
                         "deleted start row": deleted[0] if deleted else None,
                         "deleted keyword": deleted[1] if deleted else "",
                         "rows in deleted section": deleted[2] if deleted else 0,
                         "mid-list deleted-looking rows": mid,
                         "_header_list": header["values"] if header else []})
    write_inventory(rows, cfg)
    write_header_inventory(rows, cfg)
    summarize(files, rows, failed)


def write_inventory(rows, cfg):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "inventory"
    ws.append(COLUMNS)
    for r in rows:
        ws.append([r[c] for c in COLUMNS])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(ROOT / cfg["output_dir"] / "inventory.xlsx")


def write_header_inventory(rows, cfg):
    """Every distinct normalized header name over DATA/UNSURE sheets."""
    info = defaultdict(lambda: {"files": set(), "projects": set(), "raw": Counter()})
    for r in rows:
        if r["classification"] not in ("DATA", "UNSURE"):
            continue
        for raw in r["_header_list"]:
            if not raw:
                continue
            d = info[normalize_header(raw).lower()]
            d["files"].add(r["file name"])
            d["projects"].add(r["project name"])
            d["raw"][raw] += 1
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "headers"
    ws.append(["normalized header", "files", "projects", "example raw spellings"])
    for key, d in sorted(info.items(), key=lambda kv: (-len(kv[1]["files"]), kv[0])):
        ws.append([key, len(d["files"]), len(d["projects"]), " || ".join(list(d["raw"])[:5])])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(ROOT / cfg["output_dir"] / "header_inventory.xlsx")


def summarize(files, rows, failed):
    by_file = defaultdict(list)
    for r in rows:
        by_file[r["file name"]].append(r)
    n_data = {f: sum(1 for r in rs if r["classification"] == "DATA") for f, rs in by_file.items()}
    print("\n===== INVENTORY SUMMARY =====")
    print("Files found:", len(files), dict(Counter(p.suffix.lower() for p in files)))
    print("Files with exactly one DATA sheet:", sum(1 for n in n_data.values() if n == 1))
    print("Files with no DATA sheet:", [f for f, n in n_data.items() if n == 0])
    print("Files with several DATA sheets:", [f for f, n in n_data.items() if n > 1])
    print("UNSURE sheets:", [(r["file name"], r["sheet name"]) for r in rows if r["classification"] == "UNSURE"])
    print("Readers used:", dict(Counter({r["file name"]: r["reader used"] for r in rows}.values())))
    print("Fallback readers (html/xml):", sorted({r["file name"] for r in rows if r["reader used"] in ("html", "xml")}))
    deleted = [r for r in rows if r["deleted start row"] and r["classification"] in ("DATA", "UNSURE")]
    print("Sheets with a deleted section:", len(deleted),
          "| total rows to exclude:", sum(r["rows in deleted section"] for r in deleted))
    print("Failed files:", failed)
    print("\nPer DATA/UNSURE sheet:")
    for r in rows:
        if r["classification"] in ("DATA", "UNSURE"):
            print("  %-45.45s | %-22.22s | %s hdr row %s | rows %s | deleted from %s (%r) -> %s rows | mid-list %s"
                  % (r["file name"], r["sheet name"], r["classification"], r["header row"], r["used rows"],
                     r["deleted start row"], r["deleted keyword"], r["rows in deleted section"],
                     r["mid-list deleted-looking rows"]))


if __name__ == "__main__":
    run()
