"""Shared logic for inventory and merge: config, project name, header and deleted-section detection.

All functions work only on the common grid (list of rows of RawCell).
Row numbers returned/accepted here are Excel row numbers (1-based).
"""
import re
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parent.parent


def load_yaml(path, default=None):
    path = Path(path)
    if not path.exists():
        return default
    with open(path, encoding="utf-8") as fh:
        return yaml.safe_load(fh) or default


def load_config():
    return load_yaml(ROOT / "src" / "config.yaml", {})


def load_overrides():
    return (load_yaml(ROOT / "src" / "sheet_overrides.yaml", {}) or {}).get("files") or {}


def project_name(filename: str):
    """Part before the first "_", upper case. Returns (name, flagged)."""
    stem = Path(filename).stem.strip()
    if "_" in filename:
        prefix = filename.split("_", 1)[0].strip()
        if prefix:
            return prefix.upper(), False
    return stem.upper(), True


# ------------------------------------------------------------ cell helpers
def text_of(cell):
    v = cell.value
    if v is None:
        return ""
    return v.strip() if isinstance(v, str) else str(v)


def is_empty(cell):
    return text_of(cell) == ""


def is_text(cell):
    return isinstance(cell.value, str) and cell.value.strip() != "" and not _NUM.match(cell.value.strip())


_NUM = re.compile(r"^[+-]?(\d+([.,]\d+)?|[.,]\d+)$")


def is_numeric(cell):
    v = cell.value
    if isinstance(v, bool):
        return False
    return isinstance(v, (int, float)) or (isinstance(v, str) and bool(_NUM.match(v.strip())))


def filled(row):
    return sum(1 for c in row if not is_empty(c))


def normalize_header(text):
    """Strip, remove line breaks, collapse whitespace."""
    return re.sub(r"\s+", " ", str(text).replace("\r", " ").replace("\n", " ")).strip()


# --------------------------------------------------------- header detection
def keyword_hits(row, keywords):
    """Count cells that contain a header keyword (short ones as whole words)."""
    hits = 0
    for cell in row:
        if not is_text(cell):
            continue
        low = text_of(cell).lower()
        words = set(re.findall(r"[a-zäöüß0-9]+", low))
        if any((kw in words) if (" " not in kw and len(kw) < 5) else (kw in low) for kw in keywords):
            hits += 1
    return hits


def detect_header(grid, cfg, forced_row=None):
    """Return dict(row, rows, values, hits) or None. `row` = last header row (Excel number)."""
    kws = [k.lower() for k in cfg["header_keywords"]]
    best, best_score = None, 0
    if forced_row:
        best = forced_row - 1
    else:
        for i, row in enumerate(grid[: cfg["header_search_rows"]]):
            hits = keyword_hits(row, kws)
            if hits < cfg["header_min_keyword_hits"]:
                continue
            score = sum(1 for c in row if is_text(c)) + 3 * hits
            if score > best_score:
                best, best_score = i, score
    if best is None or best >= len(grid):
        return None
    upper = grid[best]
    values = [normalize_header(text_of(c)) for c in upper]
    rows, last = [best + 1], best

    def is_second_header_row(row, reference):
        n_filled = filled(row)
        return bool(n_filled and not any(is_numeric(c) for c in row)
                    and all(is_text(c) or is_empty(c) for c in row)
                    and keyword_hits(row, kws) >= cfg["second_header_min_keyword_hits"]
                    and n_filled >= 0.5 * max(filled(reference), 1))

    def combine(top, bottom):
        return [" / ".join(x for x in (normalize_header(text_of(u)), normalize_header(text_of(l))) if x)
                for u, l in zip(top, bottom)]

    # stacked header: the best row may be the lower or the upper of two header rows -> "Upper / Lower"
    if best > 0 and not forced_row and is_second_header_row(grid[best - 1], upper):
        values = combine(grid[best - 1], upper)
        rows, last = [best, best + 1], best
    elif best + 1 < len(grid) and is_second_header_row(grid[best + 1], upper):
        values = combine(upper, grid[best + 1])
        rows, last = [best + 1, best + 2], best + 1
    return {"row": last + 1, "rows": rows, "values": values, "hits": keyword_hits(upper, kws)}


# ------------------------------------------------------------ deleted rows
def _kw_regex(keywords):
    alts = "|".join(sorted((re.escape(k) for k in keywords), key=len, reverse=True))
    # whole cell text or its start, followed by a non-letter (not a substring of a word)
    return re.compile(r"^(?:%s)(?![a-zäöüß])" % alts, re.IGNORECASE)


def find_deleted_section(grid, header_row, cfg):
    """Return (start_row, matched_text, rows_excluded) or None. Rows are Excel numbers."""
    rx = _kw_regex(cfg["deleted_keywords"])
    for i in range(header_row, len(grid)):  # grid index header_row == first row below header
        row = grid[i]
        n = filled(row)
        if n == 0 or n > cfg["deleted_heading_max_filled_cells"]:
            continue
        for cell in row:
            if is_text(cell) and rx.match(text_of(cell)):
                return i + 1, text_of(cell), len(grid) - i
    return None


def row_looks_deleted(row, cfg, rx=None):
    """True if a short cell of the row starts with a deleted keyword (status/remark column)."""
    rx = rx or _kw_regex(cfg["deleted_keywords"])
    max_len = cfg["deleted_single_row_max_cell_len"]
    return any(is_text(c) and len(text_of(c)) <= max_len and rx.match(text_of(c)) for c in row)


def count_single_deleted_rows(grid, first_row, last_row, cfg):
    """Rows between first_row..last_row (Excel numbers) with a short cell starting with a deleted keyword."""
    rx = _kw_regex(cfg["deleted_keywords"])
    return sum(1 for i in range(first_row - 1, min(last_row, len(grid))) if row_looks_deleted(grid[i], cfg, rx))
