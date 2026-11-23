"""Read any supported Excel-like file into one common structure.

read_workbook(path) -> dict[sheet_name -> 2D list of RawCell]
Row index 0 is Excel row 1, column index 0 is column A.
Read-only: source files are never modified.
"""
import datetime as dt
import logging
import warnings
from pathlib import Path
from typing import NamedTuple

log = logging.getLogger("reader")


class RawCell(NamedTuple):
    value: object          # str, int, float, bool, datetime or None
    number_format: str     # Excel number format, "General" if unknown


EMPTY = RawCell(None, "General")


class ReadError(Exception):
    """File is password-protected, corrupt or unreadable."""


def sniff_format(path: Path) -> str:
    """Find the real format from the first bytes: xlsx / xls / html / xml."""
    with open(path, "rb") as fh:
        head = fh.read(2048)
    if head.startswith(b"PK\x03\x04"):
        return "xlsx"
    if head.startswith(b"\xd0\xcf\x11\xe0"):
        return "xls"
    text = head.lstrip(b"\xef\xbb\xbf\xff\xfe \t\r\n").lower()
    if b"urn:schemas-microsoft-com:office:spreadsheet" in head.lower() or b"<workbook" in text:
        return "xml"
    if text.startswith((b"<html", b"<!doctype", b"<table", b"<head", b"<meta")) or b"<table" in head.lower():
        return "html"
    if text.startswith(b"<?xml"):
        return "xml"
    raise ReadError("unknown file signature %r" % head[:8])


def _trim(grid):
    """Drop fully empty trailing rows and columns."""
    while grid and all(c.value is None for c in grid[-1]):
        grid.pop()
    width = 0
    for row in grid:
        for i in range(len(row) - 1, -1, -1):
            if row[i].value is not None:
                width = max(width, i + 1)
                break
    return [row[:width] + [EMPTY] * (width - len(row)) for row in grid]


# ---------------------------------------------------------------- openpyxl
def _read_openpyxl(path: Path):
    import openpyxl

    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        # data_only -> cached formula results; no keep_vba -> macros never touched
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        sheets = {}
        for ws in wb.worksheets:
            grid = []
            for row in ws.iter_rows():
                grid.append([
                    RawCell(c.value, getattr(c, "number_format", "General") or "General")
                    if getattr(c, "value", None) is not None else EMPTY
                    for c in row
                ])
            sheets[ws.title] = _trim(grid)
        return sheets
    finally:
        wb.close()


# -------------------------------------------------------------------- xlrd
def _read_xlrd(path: Path):
    import xlrd

    try:
        book = xlrd.open_workbook(path, formatting_info=True, on_demand=True)
    except xlrd.XLRDError as exc:
        raise ReadError("xlrd: %s" % exc)
    sheets = {}
    try:
        for sh in book.sheets():
            grid = []
            for r in range(sh.nrows):
                row = []
                for c in range(sh.ncols):
                    cell = sh.cell(r, c)
                    t = cell.ctype
                    if t in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK, xlrd.XL_CELL_ERROR):
                        row.append(EMPTY)
                        continue
                    fmt = "General"
                    try:
                        xf = book.xf_list[cell.xf_index]
                        fmt = book.format_map[xf.format_key].format_str or "General"
                    except (IndexError, KeyError):
                        pass
                    val = cell.value
                    if t == xlrd.XL_CELL_DATE:
                        try:
                            val = xlrd.xldate.xldate_as_datetime(val, book.datemode)
                        except Exception:
                            pass
                    elif t == xlrd.XL_CELL_BOOLEAN:
                        val = bool(val)
                    elif t == xlrd.XL_CELL_NUMBER and float(val).is_integer() and "." not in fmt:
                        val = int(val)
                    row.append(RawCell(val, fmt))
                grid.append(row)
            sheets[sh.name] = _trim(grid)
            book.unload_sheet(sh.name)
    finally:
        book.release_resources()
    return sheets


# -------------------------------------------------------------------- html
def _read_html(path: Path):
    import pandas as pd

    try:
        tables = pd.read_html(path, header=None, dtype=str, keep_default_na=False)
    except Exception as exc:
        raise ReadError("html: %s" % exc)
    sheets = {}
    for i, df in enumerate(tables, 1):
        grid = []
        for rec in df.itertuples(index=False):
            grid.append([RawCell(v, "General") if isinstance(v, str) and v.strip() else EMPTY for v in rec])
        sheets["Table%d" % i] = _trim(grid)
    if not sheets:
        raise ReadError("html: no tables found")
    return sheets


# --------------------------------------------------------------------- xml
def _read_xml(path: Path):
    from lxml import etree

    ns = {"ss": "urn:schemas-microsoft-com:office:spreadsheet"}
    ssq = "{%s}" % ns["ss"]
    try:
        root = etree.parse(str(path), etree.XMLParser(recover=False, huge_tree=True)).getroot()
    except etree.XMLSyntaxError as exc:
        raise ReadError("xml: %s" % exc)
    styles = {}
    for st in root.iterfind(".//ss:Styles/ss:Style", ns):
        nf = st.find("ss:NumberFormat", ns)
        if nf is not None and nf.get(ssq + "Format"):
            styles[st.get(ssq + "ID")] = nf.get(ssq + "Format")
    sheets = {}
    for ws in root.iterfind("ss:Worksheet", ns):
        grid = []
        for row in ws.iterfind("ss:Table/ss:Row", ns):
            if row.get(ssq + "Index"):
                while len(grid) < int(row.get(ssq + "Index")) - 1:
                    grid.append([])
            cells, col = [], 0
            for cell in row.iterfind("ss:Cell", ns):
                if cell.get(ssq + "Index"):
                    while col < int(cell.get(ssq + "Index")) - 1:
                        cells.append(EMPTY)
                        col += 1
                data = cell.find("ss:Data", ns)
                if data is None or data.text is None and not len(data):
                    cells.append(EMPTY)
                else:
                    text = "".join(data.itertext())
                    typ = data.get(ssq + "Type")
                    val = text
                    try:
                        if typ == "Number":
                            val = float(text)
                            if val.is_integer():
                                val = int(val)
                        elif typ == "DateTime":
                            val = dt.datetime.fromisoformat(text.rstrip("Z"))
                        elif typ == "Boolean":
                            val = text.strip() == "1"
                    except ValueError:
                        val = text
                    cells.append(RawCell(val, styles.get(cell.get(ssq + "StyleID"), "General")))
                col += 1
                for _ in range(int(cell.get(ssq + "MergeAcross", 0))):
                    cells.append(EMPTY)
                    col += 1
            grid.append(cells)
        width = max((len(r) for r in grid), default=0)
        sheets[ws.get(ssq + "Name")] = _trim([r + [EMPTY] * (width - len(r)) for r in grid])
    if not sheets:
        raise ReadError("xml: no worksheets found")
    return sheets


_READERS = {"xlsx": ("openpyxl", _read_openpyxl), "xls": ("xlrd", _read_xlrd),
            "html": ("html", _read_html), "xml": ("xml", _read_xml)}


def read_workbook_info(path):
    """Return (sheets, reader_name). Raises ReadError on protected/corrupt files."""
    path = Path(path)
    fmt = sniff_format(path)
    name, func = _READERS[fmt]
    try:
        sheets = func(path)
    except ReadError:
        raise
    except Exception as exc:  # corrupt, encrypted, unsupported ...
        raise ReadError("%s: %s: %s" % (name, type(exc).__name__, exc))
    log.info("%s: read with %s", path.name, name)
    return sheets, name


def read_workbook(path):
    """dict[sheet_name -> 2D list of RawCell(value, number_format)]."""
    return read_workbook_info(path)[0]


def find_empty_formulas(path, sheet_name, grid):
    """(row, col) of formula cells whose cached value is empty (file never saved by Excel).

    Only possible for xlsx/xlsm: xlrd does not expose formulas.
    """
    import openpyxl

    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
    found = []
    try:
        for r, row in enumerate(wb[sheet_name].iter_rows()):
            for c, cell in enumerate(row):
                if getattr(cell, "data_type", None) != "f":
                    continue
                cached = grid[r][c].value if r < len(grid) and c < len(grid[r]) else None
                if cached is None or (isinstance(cached, str) and not cached.strip()):
                    found.append((r + 1, c + 1))
    finally:
        wb.close()
    return found
