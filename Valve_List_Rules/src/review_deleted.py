"""Review aid: show what the detected "deleted" section of each sheet contains.

Run:  python src/review_deleted.py
Read-only; prints to the console only.
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from analysis import ROOT, detect_header, filled, find_deleted_section, load_config, text_of  # noqa: E402
from inventory import find_files  # noqa: E402
from readers import read_workbook_info  # noqa: E402

SHOW = ["KKS", "TAG Description short", "Type Valve", "Status of Technical Data", "Remark HZI", "Remark Supplier"]
FULL_ROW = 10  # a row with this many filled cells looks like a normal list item


def cut(text, n=60):
    return text if len(text) <= n else text[: n - 1] + "…"


def row_view(grid, i, cols):
    return " | ".join("%s=%s" % (name, cut(text_of(grid[i][c]))) for name, c in cols if text_of(grid[i][c]))


def main():
    cfg = load_config()
    for path in find_files(cfg):
        sheets, _ = read_workbook_info(path)
        for name, grid in sheets.items():
            header = detect_header(grid, cfg)
            if not header or sum(1 for v in header["values"] if v) < cfg["data_min_columns"]:
                continue
            found = find_deleted_section(grid, header["row"], cfg)
            if not found:
                continue
            start, text, physical = found
            vals = [v.lower() for v in header["values"]]
            cols = [(h, vals.index(h.lower())) for h in SHOW if h.lower() in vals]
            idx = list(range(start - 1, len(grid)))
            non_empty = [i for i in idx if filled(grid[i])]
            headings = [i for i in non_empty if filled(grid[i]) <= cfg["deleted_heading_max_filled_cells"]]
            full = [i for i in non_empty if filled(grid[i]) >= FULL_ROW]
            print("=" * 100)
            print("%s [%s]" % (path.name[:60], name))
            print("heading: row %d, text %r | physical rows %d | non-empty rows %d (incl. heading)"
                  % (start, text, physical, len(non_empty)))
            print("heading-like rows in section (<=%d filled cells): %s"
                  % (cfg["deleted_heading_max_filled_cells"], [(i + 1, cut(" ".join(text_of(c) for c in grid[i] if text_of(c)), 40)) for i in headings]))
            print("full list-item-like rows (>=%d filled cells): %d" % (FULL_ROW, len(full)))
            print("first 5 non-empty rows:")
            for i in non_empty[:5]:
                print("  r%d: %s" % (i + 1, row_view(grid, i, cols) or "(no value in shown columns) " + cut(" ".join(text_of(c) for c in grid[i] if text_of(c)))))
            print("last 3 non-empty rows:")
            for i in non_empty[-3:]:
                print("  r%d: %s" % (i + 1, row_view(grid, i, cols) or "(no value in shown columns) " + cut(" ".join(text_of(c) for c in grid[i] if text_of(c)))))


if __name__ == "__main__":
    main()
