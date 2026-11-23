"""Render the rule book of one valve family to an Excel workbook (5 sheets), or INDEX.md to INDEX.xlsx.

Usage: ..\\.venv\\Scripts\\python.exe src\\rules\\render_xlsx.py "Ball"      (family or Base Object, e.g. "Ball Valve")
       ..\\.venv\\Scripts\\python.exe src\\rules\\render_xlsx.py INDEX

Reads  docs/valve_rules/INDEX.md                    (family of a Base Object, folder of the family)
       docs/valve_rules/COMMON.md                   (common inputs, preparation, global decisions, checks)
       docs/valve_rules/<family>/RULEBOOK.md        (family sections 2 Inputs, 3 Preparation, 4 Procedure,
                                                    6 Checks, 7 Locks, Matrix, Exceptions and open items)
       docs/valve_rules/catalogues/*.md            ("Code in data" tables)
       docs/valve_rules/STATUS.md                  ("Missing datasheets" table)
       docs/valve_rules/VOCABULARY.md              (sheet "Vocabulary": Type Valve and actuator tables)
Writes output/rules/<Family>_Rules.xlsx (Ball keeps the name Ball_Valve_Rules.xlsx) with the sheets
       "Rule book", "Matrix", "Exceptions & open items", "Order code key", "Vocabulary"
(layout of Ball_Valve_Rules_PROPOSED_LAYOUT.xlsx); INDEX writes output/rules/INDEX.xlsx (one sheet).

Mechanical conversion only: the MD files are the master, never edit the xlsx except the
columns Answer / Answered by / Date. Those three columns are read from the existing xlsx
and carried over by ID when the file is regenerated, so answers are never lost.
If the xlsx is locked (open in Excel) it writes <name>_new.xlsx instead.
"""
import json
import re
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[2]
DOCS = ROOT / "docs" / "valve_rules"
OUT = ROOT / "output" / "rules"

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
NOTE_FONT = Font(color="595959")
ANSWER_FILL = PatternFill("solid", fgColor="FFFFE5")
STATUS_COLORS = {
    "APPROVED": "C6EFCE",
    "PROPOSED": "C6EFCE",
    "OK": "C6EFCE",
    "AMBIGUOUS": "FFD8A8",
    "INFERRED": "FFF2B3",
    "ALTERNATIVE": "DDEBF7",
    "PROJECT-SPECIFIC": "E0E0E0",
    "MANUAL": "E0E0E0",
}
# worst status wins when a matrix cell names several steps
STATUS_RANK = ["AMBIGUOUS", "INFERRED", "PROPOSED", "OK", "APPROVED"]
NOT_COVERED_FILL = "E0E0E0"
SHEET_OPEN = "Exceptions & open items"


def load_projects():
    path = ROOT / "config" / "local_names.json"
    try:
        return json.loads(path.read_text(encoding="utf-8"))["projects"]
    except FileNotFoundError as exc:
        raise FileNotFoundError(f"Local names configuration not found: {path}") from exc


PROJECTS = load_projects()
NUMBER_RE = re.compile(r"-?\d+(\.\d+)?")
RULE_ID_RE = re.compile(r"\bS\d+\b")


# ----------------------------------------------------------------------------- parsing
def plain(text):
    """Strip markdown symbols so cells read as plain text."""
    text = text.replace("**", "").replace("`", "")
    return re.sub(r"\s+", " ", text).strip()


def sections(text):
    """Map '## heading' -> lines; '' holds the preamble. Heading key = text before ' – '."""
    out, cur = {"": []}, ""
    for line in text.splitlines():
        if line.startswith("## "):
            cur = line[3:].split(" – ")[0].strip()
            out[cur] = []
        else:
            out[cur].append(line)
    return out


def tables(lines):
    """All markdown tables in the lines, each a list of rows (header first)."""
    result, cur = [], []
    for line in lines:
        s = line.strip()
        if s.startswith("|"):
            if re.fullmatch(r"[|\s:-]+", s):
                continue
            cur.append([plain(c) for c in s.strip("|").split("|")])
        elif cur:
            result.append(cur)
            cur = []
    if cur:
        result.append(cur)
    return result


def first_table(lines):
    found = tables(lines)
    return found[0] if found else []


def section_starting(secs, prefix):
    for key, lines in secs.items():
        if key.startswith(prefix):
            return lines
    return []


def num(value):
    """Numeric-looking text becomes a number."""
    if isinstance(value, str) and NUMBER_RE.fullmatch(value):
        return float(value) if "." in value else int(value)
    return value


# ----------------------------------------------------------------------------- sheet helpers
def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center")


def write_rows(ws, start_row, rows):
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            cell = ws.cell(row=start_row + r, column=c + 1, value=num(val) if r else val)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    style_header(ws, start_row, len(rows[0]))


def fit_widths(ws, max_width=60, min_width=8):
    widths = {}
    for row in ws.iter_rows(min_row=3):
        for cell in row:
            if cell.value is not None:
                longest = max(len(p) for p in str(cell.value).split("\n"))
                widths[cell.column] = max(widths.get(cell.column, min_width), min(longest + 2, max_width))
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w


def note(ws, text, row=1):
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = NOTE_FONT


def fill(cell, color):
    cell.fill = PatternFill("solid", fgColor=color)


# ----------------------------------------------------------------------------- sheets
def sheet_rulebook(wb, blocks):
    """blocks = [(heading, rows)]; rows = table (header first) or list of text lines (1 column)."""
    ws = wb.active
    ws.title = "Rule book"
    note(ws, "Executable procedure, in the order an engineer works: Inputs, Preparation, Procedure (S1, S2, ...), Checks, Locks. Source: RULEBOOK.md (master).")
    row = 3
    status_by_step = {}
    for heading, rows in blocks:
        cell = ws.cell(row=row, column=1, value=heading)
        cell.font = Font(bold=True, size=12)
        row += 1
        write_rows(ws, row, rows)
        if heading.startswith("Procedure") and rows[0] and rows[0][0] == "Step":
            s_col = rows[0].index("Status") + 1
            for i, r in enumerate(rows[1:], start=1):
                status_by_step[r[0]] = r[rows[0].index("Status")].upper()
                color = STATUS_COLORS.get(r[rows[0].index("Status")].upper())
                if color:
                    fill(ws.cell(row=row + i, column=s_col), color)
        row += len(rows) + 1
    ws.freeze_panes = "A3"
    fit_widths(ws)
    return status_by_step


def matrix_status(cell_text, rule_status):
    ids = RULE_ID_RE.findall(cell_text)
    found = [rule_status[i] for i in ids if i in rule_status]
    for status in STATUS_RANK:
        if status in found:
            return status
    return None


def sheet_matrix(wb, vtype, matrix, rule_status):
    ws = wb.create_sheet("Matrix")
    ws.cell(row=1, column=1, value=f"{vtype} – selection matrix (order code, connection and rule ID per pipe class / case and DN)").font = Font(bold=True, size=13)
    note(ws, "Cell = rule result. Colour = rule status. Rule IDs in brackets: details on sheet 'Rule book'. Empty DN columns are not analysed yet.", 2)
    write_rows(ws, 4, matrix)
    ws.freeze_panes = "C5"
    for r in range(5, len(matrix) + 4):
        ws.cell(row=r, column=1).font = Font(bold=True)
        for c in range(3, len(matrix[0]) + 1):
            cell = ws.cell(row=r, column=c)
            if not cell.value:
                continue
            text = str(cell.value)
            status = matrix_status(text, rule_status)
            if status:
                fill(cell, STATUS_COLORS[status])
            elif "not covered" in text.lower():
                fill(cell, NOT_COVERED_FILL)
    legend_row = len(matrix) + 6
    ws.cell(row=legend_row, column=1, value="Legend").font = Font(bold=True)
    for i, (label, color) in enumerate([
        ("APPROVED / PROPOSED", STATUS_COLORS["APPROVED"]),
        ("AMBIGUOUS - ask colleagues", STATUS_COLORS["AMBIGUOUS"]),
        ("INFERRED - no catalogue proof", STATUS_COLORS["INFERRED"]),
        ("NOT COVERED", NOT_COVERED_FILL),
    ], start=1):
        fill(ws.cell(row=legend_row + i, column=1), color)
        ws.cell(row=legend_row + i, column=2, value=label)
    fit_widths(ws, max_width=34)
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 36
    return ws


def missing_datasheets():
    status = DOCS / "STATUS.md"
    if not status.exists():
        return []
    secs = sections(status.read_text(encoding="utf-8"))
    rows = first_table(secs.get("Missing datasheets", []))
    out = []
    for i, r in enumerate(rows[1:], start=1):
        if len(r) < 4:
            continue
        supplier, codes, unknown, state = r[0], r[1], r[2], r[3]
        valves = re.search(r"(\d+) valves", unknown)
        projects = "; ".join(p for p in PROJECTS if p in unknown)
        out.append([
            f"M{i}", "", "Missing datasheet", "OPEN" if state.lower().startswith("open") else "CLOSED", "",
            f"{supplier} {codes}", unknown, projects, "", valves.group(1) if valves else "",
        ])
    return out


def load_answers(path_candidates):
    """ID -> (Answer, Answered by, Date) from the newest existing workbook."""
    existing = [p for p in path_candidates if p.exists()]
    if not existing:
        return {}
    source = max(existing, key=lambda p: p.stat().st_mtime)
    try:
        wb = load_workbook(source, data_only=True)
    except Exception as exc:  # unreadable or locked: do not lose answers silently
        raise SystemExit(f"Cannot read existing answers from {source.name}: {exc}")
    if SHEET_OPEN not in wb.sheetnames:
        return {}
    ws = wb[SHEET_OPEN]
    header_row = next((r for r in range(1, 8) if ws.cell(row=r, column=1).value == "ID"), None)
    if header_row is None:
        return {}
    headers = {str(c.value): c.column for c in ws[header_row] if c.value}
    cols = [headers.get(n) for n in ("Answer", "Answered by", "Date")]
    if not all(cols):
        return {}
    answers = {}
    for r in range(header_row + 1, ws.max_row + 1):
        key = ws.cell(row=r, column=1).value
        vals = [ws.cell(row=r, column=c).value for c in cols]
        if key and any(v not in (None, "") for v in vals):
            answers[str(key)] = vals
    return answers


def sheet_open_items(wb, items, answers):
    ws = wb.create_sheet(SHEET_OPEN)
    note(ws, "Fill in the columns Answer / Answered by / Date. Answers are kept by ID when the file is regenerated and become decisions in DECISIONS.md on the next run.")
    header = items[0] + ["Answer", "Answered by", "Date"]
    rows = [header]
    known = set()
    for row in items[1:]:
        known.add(row[0])
        rows.append(row + (answers.get(row[0]) or ["", "", ""]))
    for key, vals in answers.items():  # answer whose ID left the rule book: keep it
        if key not in known:
            blank = [key] + [""] * (len(items[0]) - 1)
            blank[items[0].index("Type")] = "Answer kept (ID no longer in rule book)"
            rows.append(blank + list(vals))
    write_rows(ws, 3, rows)
    n = len(items[0])
    for r in range(4, len(rows) + 3):
        for c in range(n + 1, n + 4):
            fill(ws.cell(row=r, column=c), "FFFFE5")
    for c in range(n + 1, n + 4):
        ws.cell(row=3, column=c).fill = HEADER_FILL
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:{get_column_letter(len(header))}{len(rows) + 2}"
    fit_widths(ws, max_width=50)
    ws.column_dimensions[get_column_letter(n + 1)].width = 32
    return len(rows) - 1


def catalogue_codes():
    """Rows of every 'Code in data' table in catalogues/*.md."""
    out = []
    for md in sorted((DOCS / "catalogues").glob("*.md")):
        text = md.read_text(encoding="utf-8-sig")
        title = text.splitlines()[0].lstrip("# ").split(" – ")[0].strip()
        for heading, lines in sections(text).items():
            src = next((plain(l) for l in lines if l.startswith("Source:")), "")
            pdf = re.search(r"([\w .\-]+\.pdf)", src)
            page = re.search(r"\(([^;)]*)", src)
            source = f"{pdf.group(1).strip() if pdf else md.name}" + (f" ({page.group(1).strip()})" if page else "")
            for tbl in tables(lines):
                if tbl[0][0] == "Code in data":
                    for row in tbl[1:]:
                        out.append([row[0], title, heading, row[1], row[2] if len(row) > 2 else "", source])
    return out


def sheet_order_codes(wb, extra_rows):
    ws = wb.create_sheet("Order code key")
    note(ws, "Decoded order codes seen in the data (catalogues\\*.md). Codes marked 'rule book' are decoded with the catalogue rules but not yet listed in the catalogue file.")
    rows = [["Order code", "Manufacturer", "Series", "Decoded", "Confirmed", "Source (PDF + page)"]]
    seen = set()
    for r in catalogue_codes():
        if r[0] not in seen:
            seen.add(r[0])
            rows.append(r)
    for r in extra_rows:
        if r[0] not in seen:
            seen.add(r[0])
            rows.append([r[0], r[1], r[2], r[3], r[4], "rule book (catalogue file lacks the row)"])
    write_rows(ws, 3, rows)
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:F{len(rows) + 2}"
    fit_widths(ws, max_width=70)


def sheet_vocabulary(wb):
    """Type Valve vocabulary and actuator tables from docs/valve_rules/VOCABULARY.md."""
    path = DOCS / "VOCABULARY.md"
    if not path.exists():
        return 0
    secs = sections(path.read_text(encoding="utf-8-sig"))
    ball, other, act = (tables(section_starting(secs, p)) for p in ("1.", "2.", "3."))
    blocks = []
    if len(ball) > 1:
        blocks += [("Series to Type Valve (output of the rule book)", ball[0]), ("Ball valves: all Type Valve / manufacturer / order code combinations seen", ball[1])]
    if other:
        blocks.append(("Other valve types: Type Valve and manufacturer seen", other[0]))
    if act:
        blocks.append(("ACTUATOR: End ball valves with actuator (valve series, actuator, limit switch, pilot valve)", act[0]))
    if len(act) > 1:
        blocks.append(("ACTUATOR: other manufacturers and valve types", act[1]))
    ws = wb.create_sheet("Vocabulary")
    note(ws, "Source: VOCABULARY.md (master). Canonical Type Valve = most frequent spelling; Type Valve is an OUTPUT of the rule book (check C7). Counts from the 14,203 old valves.")
    row = 3
    for heading, rows in blocks:
        ws.cell(row=row, column=1, value=heading).font = Font(bold=True, size=12)
        write_rows(ws, row + 1, rows)
        row += len(rows) + 3
    ws.freeze_panes = "A3"
    fit_widths(ws, max_width=45)
    return len(blocks)


# ----------------------------------------------------------------------------- families (INDEX.md)
LEGACY_FOLDERS = {"ball": ("ball_valve", "Ball_Valve")}  # keeps folder and xlsx name (engineer's answers live in the xlsx)


def slug(text):
    return re.sub(r"[^a-z0-9]+", "_", text.lower()).strip("_")


def family_paths(family):
    """(rule book folder, xlsx base name) of a family."""
    folder, xlsx = LEGACY_FOLDERS.get(family.lower(), (slug(family), re.sub(r"[^A-Za-z0-9]+", "_", family).strip("_")))
    return DOCS / folder, xlsx


def index_tables():
    """Tables of INDEX.md in file order (header row first); [] if the file is missing."""
    path = DOCS / "INDEX.md"
    return tables(path.read_text(encoding="utf-8").splitlines()) if path.exists() else []


def index_rows():
    """Dicts of the valve type table of INDEX.md (columns: Base Object, valves, projects, family (PROPOSED), scope (PROPOSED), ...)."""
    found = [t for t in index_tables() if t and t[0][0] == "Base Object"]
    if not found:
        raise SystemExit("INDEX.md: valve type table (first column Base Object) not found")
    head = [h.split(" (")[0] for h in found[0][0]]
    return [dict(zip(head, row)) for row in found[0][1:]]


def resolve_family(name):
    """Family name or Base Object name -> (family, [base objects], scope)."""
    rows = index_rows()
    key = name.strip().lower()
    by_family = [r for r in rows if r["family"].lower() == key]
    if not by_family:
        by_family = [r for r in rows if r["Base Object"].lower() == key]
        if by_family:
            by_family = [r for r in rows if r["family"] == by_family[0]["family"]]
            single = [r["Base Object"] for r in rows if r["Base Object"].lower() == key]
            return by_family[0]["family"], single, by_family[0]["scope"]
    if not by_family:
        raise SystemExit(f"'{name}' is neither a family nor a Base Object in INDEX.md")
    return by_family[0]["family"], [r["Base Object"] for r in by_family], by_family[0]["scope"]


def sheet_index(wb):
    ws = wb.active
    ws.title = "Index"
    note(ws, "Source: INDEX.md (master). Families and scopes decided by the engineer (DECISIONS.md).")
    row = 3
    count = 0
    for tbl in index_tables():
        ws.cell(row=row, column=1, value={"Base Object": "Valve types", "Family": "Families", "Rule": "Routing rules (step 0a)"}.get(tbl[0][0], "Hypothesis check")).font = Font(bold=True, size=12)
        write_rows(ws, row + 1, tbl)
        row += len(tbl) + 2
        count += len(tbl) - 1
    ws.freeze_panes = "A3"
    fit_widths(ws, max_width=60)
    return count


def render_index():
    wb = Workbook()
    n = sheet_index(wb)
    OUT.mkdir(parents=True, exist_ok=True)
    target = OUT / "INDEX.xlsx"
    try:
        wb.save(target)
    except PermissionError:
        target = target.with_name("INDEX_new.xlsx")
        wb.save(target)
        print("Original is locked (open in Excel); wrote the _new file instead.")
    print(f"written: {target}")
    print(f"rows: {n}")


# ----------------------------------------------------------------------------- main
def render(name):
    family, _, _ = resolve_family(name)
    folder, xlsx_name = family_paths(family)
    rulebook = folder / "RULEBOOK.md"
    if not rulebook.exists():
        raise SystemExit(f"No RULEBOOK.md in {folder} (family {family} has no rule book yet)")
    secs = sections(rulebook.read_text(encoding="utf-8"))
    common = DOCS / "COMMON.md"
    csecs = sections(common.read_text(encoding="utf-8")) if common.exists() else {}
    blocks = []
    for label, prefix, ctable in [("Inputs", "2.", "2."), ("Preparation", "3.", "3."), ("Procedure", "4.", None), ("Checks", "6.", "5.")]:
        if ctable:
            ctbl = first_table(section_starting(csecs, ctable))
            if ctbl:
                blocks.append((f"{label} (COMMON, all valve types)", ctbl))
                if label == "Preparation":
                    gtbl = first_table(section_starting(csecs, "4."))
                    if gtbl:
                        blocks.append(("Global decisions (COMMON, all valve types)", gtbl))
        tbl = first_table(section_starting(secs, prefix))
        if not tbl:
            if label == "Procedure":
                raise SystemExit(f"RULEBOOK.md: no table in the section starting with '{prefix}'")
            continue
        if label == "Procedure":
            label = "Procedure - valve selection (first step answered YES ends the selection)"
        elif csecs:
            label = f"{label} ({family} family)"
        blocks.append((label, tbl))
    lock_lines = [plain(l.lstrip("- ")) for l in section_starting(secs, "7.") if l.strip().startswith("-")]
    lock_lines = [l for l in lock_lines if l]
    blocks.append(("Locks", [["Lock rule"]] + [[l] for l in lock_lines]))
    matrix = first_table(secs.get("Matrix", []))
    items = first_table(secs.get("Exceptions and open items", []))
    if not (matrix and items):
        raise SystemExit("RULEBOOK.md needs the sections Matrix and Exceptions and open items")

    target = OUT / f"{xlsx_name}_Rules.xlsx"
    new_target = target.with_name(target.stem + "_new.xlsx")
    answers = load_answers([target, new_target])

    wb = Workbook()
    rule_status = sheet_rulebook(wb, blocks)
    sheet_matrix(wb, family, matrix, rule_status)
    n_items = sheet_open_items(wb, items[:1] + items[1:] + missing_datasheets(), answers)
    sheet_order_codes(wb, [])
    n_vocab = sheet_vocabulary(wb)
    OUT.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(target)
    except PermissionError:
        target = new_target
        wb.save(target)
        print("Original is locked (open in Excel); wrote the _new file instead.")
    n_steps = next(len(b[1]) - 1 for b in blocks if b[0].startswith("Procedure"))
    print(f"written: {target}")
    print(f"procedure steps: {n_steps}, open items: {n_items}, answers kept: {len(answers)}, vocabulary blocks: {n_vocab}")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit('Usage: render_xlsx.py "<family or Base Object>"  |  render_xlsx.py INDEX')
    if sys.argv[1].strip().lower() == "index":
        render_index()
    else:
        render(sys.argv[1])

