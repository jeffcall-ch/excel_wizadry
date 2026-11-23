"""Number and date handling for the merge output (pure functions, no file access).

convert_value(raw_cell, header, cfg) -> Converted(value, number_format, kind, reason)
  kind: "empty" | "number" | "date" | "text" | "bool"
  reason (for text kept as text): why the conversion was blocked, else "".
"""
import datetime as dt
import re
from decimal import Decimal, InvalidOperation
from typing import NamedTuple

from analysis import normalize_header
from readers import RawCell


class Converted(NamedTuple):
    value: object
    number_format: str
    kind: str
    reason: str = ""
    decimal_comma: bool = False


def decimals_from_format(fmt):
    """Number of decimals shown by an Excel number format, or None if General/unknown."""
    if not fmt or fmt.lower() == "general":
        return None
    section = fmt.split(";")[0]
    section = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.|_.', "", section)
    if re.search(r"[%@eE/]", section) or not re.search(r"[0#]", section):
        return None  # percent, text, scientific, fraction: keep as General
    m = re.search(r"\.([0#?]*)", section)
    return len(m.group(1)) if m else 0


def format_for_decimals(decimals):
    if decimals is None:
        return "General"
    return "0" if decimals == 0 else "0." + "0" * decimals


def _header_matches(header, names):
    """Whole-word match of any configured name in the normalized header."""
    h = normalize_header(header or "").lower()
    return any(re.search(r"(?<![a-z0-9])%s(?![a-z0-9])" % re.escape(n.lower()), h) for n in names)


def is_blocked_column(header, cfg):
    return _header_matches(header, cfg["never_convert_columns"])


def is_material_column(header, cfg):
    return _header_matches(header, cfg["material_header_keywords"])


def parse_text_number(text, header, cfg):
    """Try to read text as a number. Returns (value|None, number_format|None, reason, used_decimal_comma)."""
    s = text.strip()
    if not s:
        return None, None, "empty", False
    looks_numeric = bool(re.match(cfg["number_regex"], s) or re.match(cfg["decimal_comma_regex"], s))
    if is_material_column(header, cfg) and re.match(cfg["material_code_regex"], s):
        return None, None, "material_code", False
    # only report a block when the text would otherwise have become a number
    if is_blocked_column(header, cfg):
        return None, None, ("blocked_column" if looks_numeric else "not_a_number"), False
    if re.match(cfg["scientific_regex"], s):
        return None, None, "scientific", False
    if re.match(cfg["thousands_regex"], s) and not re.match(r"^[+-]?0,\d{3}$", s):  # "0,125" is a decimal
        return None, None, "thousands_ambiguous", False
    if re.match(cfg["leading_zero_regex"], s) and not re.match(r"^[+-]?0[.,]\d", s):
        return None, None, "leading_zero", False
    comma = False
    if re.match(cfg["number_regex"], s):
        norm = s
    elif re.match(cfg["decimal_comma_regex"], s):
        norm, comma = s.replace(",", "."), True
    else:
        return None, None, "not_a_number", False
    try:
        d = Decimal(norm)
    except InvalidOperation:
        return None, None, "not_a_number", False
    decimals = len(norm.split(".")[1]) if "." in norm else 0
    # float(Decimal) is correctly rounded, so "0.10" gives exactly the float 0.1
    value = int(d) if decimals == 0 else float(d)
    return value, format_for_decimals(decimals), "", comma


def convert_value(raw: RawCell, header, cfg):
    v = raw.value
    if v is None or (isinstance(v, str) and not v.strip()):
        return Converted(None, "General", "empty")
    if isinstance(v, bool):
        return Converted(v, "General", "bool")
    if isinstance(v, (dt.datetime, dt.date)):
        return Converted(v, cfg["date_number_format"], "date")
    if isinstance(v, (int, float)):
        return Converted(v, format_for_decimals(decimals_from_format(raw.number_format)), "number")
    value, fmt, reason, comma = parse_text_number(str(v), header, cfg)
    if value is None:
        return Converted(v, "General", "text", reason)
    return Converted(value, fmt, "number", "", comma)
