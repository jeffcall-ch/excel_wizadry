"""Export an analyst pack (rule docs + data) for a valve family or a single Base Object.

Usage: python src/rules/export_pack.py "<family or Base Object>" "<range>" [--test]
       python src/rules/export_pack.py CATALOGUE      (catalogue pack: output/pack/CATALOGUE/ATTACH)
  family      a family of docs/valve_rules/INDEX.md; rows are routed to it by INDEX step 0 (Base Object, and for the mixed
              Base Objects Manufacturer Valve / Type Valve; see route_families), e.g. "Ball", "Solenoid"
  Base Object a single valve type of INDEX.md, e.g. "Butterfly Valve"
  range       "DN20-50", "DN15" or "all"
Recreates output/pack/<family>-<range>[-TEST]/ with
  ATTACH/        exactly 5 files for the chat: ANALYST_INSTRUCTIONS.txt, CONTEXT.txt, <name>_grouped.xlsx,
                 <name>_rows.xlsx, Valves.docx
  PACK_README.txt
CONTEXT.txt sections (header "##### SECTION: <NAME>"): PACK INFO (MODE = EXTEND or NEW, SCOPE = FULL or LIGHT), COMMON,
RULEBOOK (the family's or empty), RULEBOOK_EXAMPLE (only if the family has no rule book: the ball valve rule book), INDEX,
DECISIONS, NOTES_DIGEST, VOCABULARY, OPEN_ITEMS, DATASHEET_INDEX, MISSING_DATASHEETS, CATALOGUE_INSTRUCTIONS,
CATALOGUE <Supplier> (one per catalogues/*.md), TYPE PROFILE.
With --test (family Ball only) our derived results for DN 20-50 are removed from the rule texts and written to
_ANSWER_KEY.txt (never attach that file in the chat).
Mechanical step only - no analysis.
"""
import re
import shutil
import sys
import unicodedata
from datetime import date
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
import extract  # noqa: E402
import render_xlsx  # noqa: E402

ROOT = Path(__file__).resolve().parents[2]
DOCS = ROOT / "docs" / "valve_rules"
PACK = ROOT / "output" / "pack"
NOTES_DOCX = ROOT / "OneNote_input" / "Valves.docx"
DATASHEETS = ROOT / "Datasheets_TBY"
MARK = "[REMOVED FOR TEST]"
EXAMPLE_FAMILY = "Ball"
DROP_COLUMNS = ("SourceFile", "SourceSheet", "SourceRow", "SystemUID")
TOP = 25

# ----------------------------------------------------------------------------- blinding (--test, family Ball)
REMOVED_STEPS = ("S5", "S6", "S7", "S19", "S20", "S21", "S22", "S23", "S24")
C1_DN15 = (
    "| C1 Connection | Expected connection of the step (COMMON C1 compares it with the input): S8 and S9 welded; S11 to S13 "
    "threaded; S3: welded if P3 Instrumentation = no AND weld trigger P10, otherwise threaded; S14, S15, S16, S17 welded "
    "if P10 Weld trigger = yes, otherwise threaded. | CHECK connection: input <x>, expected <y> (<reason>) | "
    "[REMOVED FOR TEST] |"
)
MERMAID_DROP = re.compile(r"\bS(5|6|7|19|2[0-4])\b|^\s*BR\b|^\s*B -->|^\s*B\s*\[")
ROW_STEP = re.compile(r"^\| (" + "|".join(REMOVED_STEPS) + r") \|")
YAML_STEP = re.compile(r"^\s+- \{id: (" + "|".join(REMOVED_STEPS) + r"),")
PROSE_DROP = (
    "- Result on the historical data", "- DN 10 and DN 15 are APPROVED", "Proof that every valve",
    "Entering, Captured and Remaining", "Step order (reason", "Changes against v2", "Flanged ZK and ZK45",
    "Catalogue size limits", "Examples, one per series", 'The historical code "+ SC020714"',
    "| S5, S20 and S21 at DN 50", "| S6, S22 and S23 at DN 50", "| P13 ", "| C8 ",
    "  weld_trigger_2050:", "  size_digits_zk_flanged:",
)
DECISION_DROP = re.compile(r"nitrogen|ZK31|ZK45|actuator package|OE6\d{5}|SM2M|HM6\d{5}", re.I)


class Blinder:
    def __init__(self):
        self.out, self.removed = [], []

    def drop(self, line):
        self.removed.append(line)
        if not self.out or self.out[-1] != MARK:
            self.out.append(MARK)

    def keep(self, line):
        self.out.append(line)


def blind_rulebook(text):
    b = Blinder()
    in_mermaid = in_examples = skip_block = in_matrix = skip_yaml = mermaid_marked = False
    for line in text.split("\n"):
        if line.startswith("## "):
            in_matrix = line.startswith("## Matrix")
            in_examples = "WORKED EXAMPLES" in line
            skip_block = False
        if in_matrix:
            b.drop(line)
            continue
        if line.startswith("```mermaid"):
            in_mermaid = True
        elif in_mermaid and line.startswith("```"):
            in_mermaid = False
        if in_mermaid and MERMAID_DROP.search(line):
            if not mermaid_marked:
                b.out.append("    %% " + MARK)
                b.out.append("    S4 -- no --> A[Branch DN 10 and 15: S8 to S18]")
                mermaid_marked = True
            b.removed.append(line)
            continue
        if line.startswith("ACTUATOR PACKAGE"):
            skip_block = True
        elif skip_block and not line.startswith("|") and line.strip():
            skip_block = False
        if line.startswith("actuator_package:"):
            skip_yaml = True
        elif skip_yaml and not line.startswith(" "):
            skip_yaml = False
        if skip_block or skip_yaml:
            b.drop(line)
            continue
        if line.startswith("| C1 Connection"):
            b.removed.append(line)
            b.keep(C1_DN15)
            continue
        if ROW_STEP.match(line) or YAML_STEP.match(line) or line.startswith(PROSE_DROP):
            b.drop(line)
            continue
        if in_examples and re.match(r"^\| (6|7|8|9|10|11) \|", line):
            b.drop(line)
            continue
        m = re.match(r"^\| ([EADQMW]\d+) \| ([^|]*) \|", line)
        if m and any(int(n) >= 20 for n in re.findall(r"\d+", m.group(2))):
            b.drop(line)
            continue
        b.keep(line)
    return "\n".join(b.out), b.removed


def blind_vocabulary(text):
    lines = text.split("\n")
    out, removed = [], []
    for i, line in enumerate(lines):
        if line.startswith("## 3. ACTUATOR"):
            removed = lines[i:]
            out.append(MARK)
            break
        if "ACTUATOR section" in line and line.startswith("|"):
            removed.append(line)
            out.append(MARK)
            continue
        out.append(line)
    return "\n".join(out), removed


def blind_decisions(text):
    out, removed = [], []
    for line in text.split("\n"):
        if line.startswith("| 20") and DECISION_DROP.search(line):
            removed.append(line)
        else:
            out.append(line)
    return "\n".join(out), removed


# ----------------------------------------------------------------------------- data
def parse_range(spec):
    if spec.strip().lower() == "all":
        return None, None
    m = re.fullmatch(r"DN(\d+)(?:-(\d+))?", spec.strip())
    if not m:
        raise SystemExit('Range must look like "DN20-50", "DN15" or "all"')
    lo = int(m.group(1))
    return lo, int(m.group(2) or lo)


def material_group(pipe_class):
    base = str(pipe_class).upper().split("-")[0].strip()
    if base in {"EFDX", "EFDJ", "EHDX", "EHDQ", "EEDX", "EEDQ", "EHGN", "EHFD"}:
        return "SS"
    if base in {"ECDM", "ECDE"}:
        return "CS"
    return "unknown"


def clean(series):
    return series.fillna("").astype(str).str.strip()


def code_series(codes):
    """First 5 characters of the order code, add-on after '+' removed (a profile aid, not a decoding)."""
    return clean(codes).str.replace(r"\s*\+.*", "", regex=True).str.replace(r"\s+", " ", regex=True).str[:5]


def norm(series):
    return series.fillna("").astype(str).str.strip().str.lower()


def route_families(df):
    """Family and routing flag of every row (INDEX.md step 0): the family of the Base Object, overridden by the
    manufacturer / Type Valve rules of the mixed Base Objects (solenoid, pressure reducer, Gemue diaphragm)."""
    base = {r["Base Object"]: r["family"] for r in render_xlsx.index_rows()}
    bo = df["Base Object (editable)"].fillna("").astype(str).str.strip()
    fam = bo.map(base).fillna("Unknown")
    flag = pd.Series("", index=df.index)
    mfr, tv = norm(df["Manufacturer Valve"]), norm(df["Type Valve"])
    solenoid_key = mfr.str.contains("bürkert|burkert") | (tv == "magnetic valve 2/2 way")
    reducer_key = mfr.str.contains("berluto") | (tv == "pressure reducer")

    sol = bo.isin(["Diaphragm Valve", "Shut-Off Valve"]) & solenoid_key
    fam[sol], flag[sol] = "Solenoid", "CHECK base object: solenoid valve"
    fam[bo == "Solenoid Valve"] = "Solenoid"
    red = (bo == "Compressed Air Pressure Regulator") & reducer_key
    fam[red], flag[red] = "Pressure reducer", "CHECK base object: pressure reducer"
    dia = (bo == "Diaphragm Valve") & ~solenoid_key & (mfr != "") & ~mfr.str.contains("gemü|gemu")
    fam[dia], flag[dia] = "Out", "MANUAL: CHECK base object (diaphragm valve of another manufacturer)"
    ball = (bo == "Shut-Off Valve") & ~solenoid_key & (mfr == "end") & tv.str.startswith("ball valve")
    fam[ball], flag[ball] = "Out", "CHECK base object: ball valve"
    globe = (bo == "Globe Valve") & tv.str.contains("globe") & mfr.str.contains("persta")
    flag[globe] = "MANUAL: true globe valve"
    return fam, flag


def family_rows(family, base_objects, single_bo):
    df = extract.load_source()
    df["Family"], df["Routing flag"] = route_families(df)
    sel = df[df["Family"] == family].copy()
    if single_bo:
        sel = sel[sel["Base Object (editable)"].isin(base_objects)]
    if sel.empty:
        raise SystemExit(f"No rows for {', '.join(base_objects)}")
    sel["_dn"] = pd.to_numeric(sel["DN"].astype(str).str.extract(r"(\d+)")[0], errors="coerce")
    ts, ps = extract.resolve(sel, ["TS [", "PS ["])
    ls = [extract.resolve(sel, [n])[0] for n in ("Manufacturer Limit Switch", "Type Limit Switch", "Order Code Limit Switch")]
    sel["KKS System"] = sel["KKS"].map(extract.kks_system)
    sel["Actuator class"] = sel.apply(extract.actuator_class, axis=1)
    sel["Lock"] = sel.apply(extract.lock_kind, axis=1)
    sel["Limit switch"] = sel[ls].fillna("").astype(str).apply(
        lambda r: " ".join(x.strip() for x in r if x.strip() not in ("", "-")), axis=1)
    sel["Material group"] = sel["Pipe Class"].fillna("").map(material_group)
    return sel, ts, ps


def in_range(sel, lo, hi):
    if lo is None:
        return sel
    out = sel[sel["_dn"].between(lo, hi)]
    if out.empty:
        raise SystemExit(f"No valves for DN {lo}-{hi} in this family")
    return out


def build_grouped(sel, ts, ps):
    casing = extract.resolve(sel, ["Casing Material"])[0]
    names = {
        "Base Object (editable)": "Base Object", "DN": "DN", "ATEX ZONE": "ATEX", "Pipe Class": "Pipe Class",
        "Material group": "material group", "KKS System": "KKS System", "Medium": "Medium", ts: "TS", ps: "PS",
        "PN": "PN", "Connection Type": "Connection Type", "Actuator class": "actuator (yes/no/lock)",
        "Continuous Control": "Continuous Control", "Typical": "Typical", "Manufacturer Valve": "Manufacturer Valve",
        "Type Valve": "Type Valve", "Order Code Valve": "Order Code Valve", casing: "casing material",
        "Manufacturer Actuator": "Manufacturer Actuator", "Type Actuator": "Type Actuator",
        "Order Code Actuator": "Order Code Actuator", "Limit switch": "limit switch",
    }
    keys = list(names)
    g = sel.copy()
    g[keys] = g[keys].fillna("").astype(str).apply(lambda s: s.str.strip())
    return (
        g.groupby(keys + ["_dn"], dropna=False)
        .agg(Count=("KKS", "size"), Projects=("Project", lambda s: "; ".join(sorted(set(s)))),
             **{"Example KKS": ("KKS", "first")})
        .reset_index()
        .sort_values(["_dn", "Count"], ascending=[True, False])
        .drop(columns="_dn")
        .rename(columns=names)
    )


def build_rows(sel):
    cols = [c for c in sel.columns if c not in DROP_COLUMNS and not c.startswith("_")]
    return sel[cols].fillna("").astype(str)


def write_xlsx(table, path, sheet):
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        table.to_excel(xw, sheet_name=sheet, index=False)
        ws = xw.sheets[sheet]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for col in ws.columns:
            width = max(len(str(cell.value or "")) for cell in col[:200])
            ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 8), 40)


# ----------------------------------------------------------------------------- type profile
def counts_table(series, label, top=TOP):
    vc = clean(series)
    vc = vc[~vc.isin(["", "-", "nan"])].value_counts()
    lines = [f"{label} (top {min(top, len(vc))} of {len(vc)}):", f"| {label} | valves |", "|---|---|"]
    lines += [f"| {k} | {v} |" for k, v in vc.head(top).items()]
    return lines


def type_profile(sel, base_objects, lo, hi):
    n, n_proj = len(sel), sel["Project"].nunique()
    out = [f"TYPE PROFILE of the family data: {n} valves, {n_proj} projects, all DNs "
           f"(pack range: {'all' if lo is None else f'DN {lo} to {hi}'}). Counts are facts from the merged list; no interpretation.", ""]
    out += ["Base objects included:", "| Base Object | valves | projects | DN in data |", "|---|---|---|---|"]
    for bo in base_objects:
        d = sel[sel["Base Object (editable)"] == bo]
        if d.empty:
            continue
        dn = d["_dn"].dropna()
        out.append(f"| {bo} | {len(d)} | {d['Project'].nunique()} | {'-' if dn.empty else f'{int(dn.min())} to {int(dn.max())}'} |")
    out += ["", "Fill rate of every column (filled = not empty and not '-'):", "| Column | filled | % |", "|---|---|---|"]
    for c in sel.columns:
        if c in DROP_COLUMNS or c.startswith("_"):
            continue
        filled = int((~clean(sel[c]).isin(["", "-", "nan"])).sum())
        out.append(f"| {c} | {filled} | {100 * filled / n:.1f} |")
    out += [""] + counts_table(sel["Manufacturer Valve"], "Manufacturer Valve")
    out += [""] + counts_table(code_series(sel["Order Code Valve"]), "Code series (first 5 characters of Order Code Valve, add-on after '+' removed)")
    out += [""] + counts_table(sel["Type Valve"], "Type Valve")
    combo = sel.assign(mfr=clean(sel["Manufacturer Valve"]), tv=clean(sel["Type Valve"]), ser=code_series(sel["Order Code Valve"]))
    combo = combo.groupby(["mfr", "tv", "ser"]).agg(valves=("KKS", "size"), projects=("Project", "nunique")).reset_index()
    combo = combo.sort_values("valves", ascending=False)
    out += ["", f"Manufacturer / Type Valve / code series combinations (top {min(TOP, len(combo))} of {len(combo)}):",
            "| Manufacturer | Type Valve | code series | valves | projects |", "|---|---|---|---|---|"]
    out += [f"| {r.mfr} | {r.tv} | {r.ser} | {r.valves} | {r.projects} |" for r in combo.head(TOP).itertuples()]
    ac = sel["Actuator class"].value_counts()
    out += ["", "Actuated share (Actuator filled with actuator data = yes; lock text = lock; otherwise no):",
            "| class | valves | share |", "|---|---|---|",
            f"| actuated (yes) | {ac.get('yes', 0)} | {100 * ac.get('yes', 0) / n:.1f} % |",
            f"| lock | {ac.get('lock', 0)} | {100 * ac.get('lock', 0) / n:.1f} % |",
            f"| no actuator | {ac.get('no', 0)} | {100 * ac.get('no', 0) / n:.1f} % |"]
    dn = sel["_dn"].dropna().astype(int).value_counts().sort_index()
    out += ["", "DN distribution:", "| DN | valves | % |", "|---|---|---|"]
    out += [f"| DN {k} | {v} | {100 * v / n:.1f} |" for k, v in dn.items()]
    if sel["_dn"].isna().any():
        out.append(f"| no DN | {int(sel['_dn'].isna().sum())} | {100 * sel['_dn'].isna().sum() / n:.1f} |")
    conn = counts_table(sel["Connection Type"], "Connection Type", 10)
    return out + [""] + conn


# ----------------------------------------------------------------------------- pack
def read(path):
    return path.read_text(encoding="utf-8-sig")


def section(name, body):
    return ["", "#" * 78, f"##### SECTION: {name}", "#" * 78, body.rstrip(), ""]


# ----------------------------------------------------------------------------- datasheets and open items
def fold(text):
    """Lower case, umlauts and accents removed, only letters and digits."""
    text = unicodedata.normalize("NFKD", str(text)).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]", "", text.lower())


def datasheet_files():
    return sorted(p for p in DATASHEETS.rglob("*.pdf"))


def datasheet_index():
    files = datasheet_files()
    lines = [f"Every PDF in Datasheets_TBY\\ ({len(files)} files). Path is relative to Datasheets_TBY\\.",
             "| path | size (bytes) |", "|---|---|"]
    lines += [f"| {p.relative_to(DATASHEETS)} | {p.stat().st_size} |" for p in files]
    return "\n".join(lines)


def code_key(code):
    """Series of an order code: letters plus up to two digits of the code without spaces (a search key, not a decoding)."""
    s = re.sub(r"\s*\+.*", "", str(code)).replace(" ", "").upper()
    m = re.match(r"[A-Z]+\d{0,2}", s)
    return m.group(0) if m else s[:4]


def catalogue_texts():
    return {p.stem: fold(read(p)) for p in sorted((DOCS / "catalogues").glob("*.md"))}


def missing_datasheets(sel):
    """Codes of the data that no catalogue decodes: (role, manufacturer, key) with valves affected and candidate PDFs."""
    roles = [("valve", "Manufacturer Valve", "Order Code Valve"), ("actuator", "Manufacturer Actuator", "Order Code Actuator"),
             ("limit switch", "Manufacturer Limit Switch", "Order Code Limit Switch"),
             ("positioner", "Manufacturer Positioner", "Order Code Positioner")]
    cats = catalogue_texts()
    folders = {}
    for p in datasheet_files():
        folders.setdefault(p.relative_to(DATASHEETS).parts[0], []).append(p)
    rows = []
    for role, mcol, ccol in roles:
        if mcol not in sel.columns or ccol not in sel.columns:
            continue
        d = sel[[mcol, ccol]].fillna("").astype(str).apply(lambda s: s.str.strip())
        d = d[~d[ccol].isin(["", "-", "nan"])]
        d["key"] = d[ccol].map(code_key)
        d["mfr"] = d[mcol].str.upper().replace("", "(none)")
        for (mfr, key), g in d.groupby(["mfr", "key"]):
            first = fold(mfr.split()[0]) if mfr != "(none)" else ""
            own = [t for n, t in cats.items() if first and fold(n).startswith(first[:4])]
            if any(fold(key) in t for t in own):
                continue
            folder = [f for f in folders if first and (fold(f).startswith(first[:4]) or first.startswith(fold(f)[:4]))]
            files = [p for f in folder for p in folders[f]]
            alpha = (re.match(r"[A-Z]+", key) or re.match(r"", key)).group(0)
            hits = [p for p in files if len(alpha) >= 2 and fold(alpha) in fold(p.name)]
            shown = hits or files
            cand = "; ".join(str(p.relative_to(DATASHEETS)) for p in shown[:4]) if shown else "no PDF in folder"
            if shown and not hits:
                cand += " (supplier folder, no file name matches the code)"
            rows.append((len(g), role, mfr, key, g[ccol].iloc[0], cand))
    rows.sort(key=lambda r: (-r[0], r[2], r[3]))
    return rows


def missing_text(sel):
    rows = missing_datasheets(sel)
    if not rows:
        return "No code of this pack is missing in the catalogues."
    lines = [f"Codes of this pack that are not decoded in any CATALOGUE section: {len(rows)} lines, sorted by valves affected "
             "(search key = letters plus up to two digits of the order code; a code may still be decoded in a PDF the "
             "catalogue files do not cover).",
             "| valves affected | role | manufacturer | code key | example order code | candidate PDFs |", "|---|---|---|---|---|---|"]
    lines += [f"| {n} | {role} | {m} | {k} | {ex} | {c} |" for n, role, m, k, ex, c in rows]
    return "\n".join(lines)


def open_items_text(rulebook_path, xlsx_name):
    """Open and answered items of the family rule book (answers from the engineer's xlsx)."""
    if not rulebook_path.exists():
        return "(no rule book yet, so no open items. Questions and uncovered groups of a new proposal become items with IDs in 'Exceptions & open items'.)"
    secs = render_xlsx.sections(read(rulebook_path))
    items = render_xlsx.first_table(secs.get("Exceptions and open items", []))
    if not items:
        return "(no open items table)"
    target = render_xlsx.OUT / f"{xlsx_name}_Rules.xlsx"
    answers = render_xlsx.load_answers([target, target.with_name(target.stem + "_new.xlsx")])
    lines = ["Open and answered items (answers = engineer's entries in the xlsx; an answered item is not asked again).",
             "| " + " | ".join(items[0] + ["Answer", "Answered by", "Date"]) + " |", "|" + "---|" * (len(items[0]) + 3)]
    for r in items[1:]:
        a = answers.get(r[0]) or ["", "", ""]
        lines.append("| " + " | ".join(r + [str(x or "") for x in a]) + " |")
    return "\n".join(lines)


def catalogue_sections():
    out = []
    for p in sorted((DOCS / "catalogues").glob("*.md")):
        out += section(f"CATALOGUE {p.stem}", read(p))
    return out


def main_catalogue():
    dest = PACK / "CATALOGUE"
    attach = dest / "ATTACH"
    if dest.exists():
        shutil.rmtree(dest)
    attach.mkdir(parents=True)
    shutil.copyfile(DOCS / "CATALOGUE_INSTRUCTIONS.txt", attach / "CATALOGUE_INSTRUCTIONS.txt")
    context = ["CONTEXT for the catalogue pack. Sections are marked '##### SECTION: <NAME>'."]
    context += section("VOCABULARY", read(DOCS / "VOCABULARY.md"))
    context += catalogue_sections()
    context += section("DATASHEET_INDEX", datasheet_index())
    (attach / "CONTEXT_CATALOGUE.txt").write_text("\n".join(context) + "\n", encoding="utf-8")
    files = sorted(attach.iterdir())
    (dest / "PACK_README.txt").write_text("\n".join(
        [f"Catalogue pack - {date.today().isoformat()}", "Attach these files in the chat (folder ATTACH) plus the PDFs to decode:"]
        + [f"- {p.name} ({p.stat().st_size:,} bytes)" for p in files]) + "\n", encoding="utf-8")
    print(f"pack: {dest}")
    for p in files:
        print(f"- {p.name} ({p.stat().st_size:,} bytes)")


def main(arg, spec, test):
    family, base_objects, scope = render_xlsx.resolve_family(arg)
    single_bo = arg.strip().lower() != family.lower()
    lo, hi = parse_range(spec)
    folder, xlsx_name = render_xlsx.family_paths(family)
    rulebook_path = folder / "RULEBOOK.md"
    has_rulebook = rulebook_path.exists()
    if test and family != EXAMPLE_FAMILY:
        raise SystemExit("--test (blinding) is only defined for the family Ball")
    name = f"{render_xlsx.slug(arg)}-{spec}" + ("-TEST" if test else "")
    dest = PACK / name
    attach = dest / "ATTACH"
    if dest.exists():
        shutil.rmtree(dest)
    attach.mkdir(parents=True)

    full, ts, ps = family_rows(family, base_objects, single_bo)
    sel = in_range(full, lo, hi)
    mode = "EXTEND" if has_rulebook else "NEW"
    present = sorted(full["Base Object (editable)"].dropna().unique())

    texts = {
        "COMMON": read(DOCS / "COMMON.md"),
        "RULEBOOK": read(rulebook_path) if has_rulebook else "(empty: the family has no rule book yet, MODE = NEW)",
        "RULEBOOK_EXAMPLE": ("(not included: the family has a rule book)" if has_rulebook
                             else read(render_xlsx.family_paths(EXAMPLE_FAMILY)[0] / "RULEBOOK.md")),
        "INDEX": read(DOCS / "INDEX.md"),
        "DECISIONS": read(DOCS / "DECISIONS.md"),
        "NOTES_DIGEST": read(DOCS / "NOTES_DIGEST.md"),
        "VOCABULARY": read(DOCS / "VOCABULARY.md"),
        "OPEN_ITEMS": open_items_text(rulebook_path, xlsx_name),
        "DATASHEET_INDEX": datasheet_index(),
        "MISSING_DATASHEETS": missing_text(sel),
        "CATALOGUE_INSTRUCTIONS": read(DOCS / "CATALOGUE_INSTRUCTIONS.txt"),
    }
    key = {}
    if test:
        texts["RULEBOOK"], key["RULEBOOK"] = blind_rulebook(texts["RULEBOOK"])
        texts["VOCABULARY"], key["VOCABULARY"] = blind_vocabulary(texts["VOCABULARY"])
        texts["DECISIONS"], key["DECISIONS"] = blind_decisions(texts["DECISIONS"])

    rb_text = f"docs\\valve_rules\\{rulebook_path.parent.name}\\RULEBOOK.md" if has_rulebook else "none yet"
    info = [
        f"FAMILY = {family}",
        f"BASE OBJECTS = {', '.join(present)} (rows routed to the family by INDEX.md step 0; column 'Routing flag' in the rows file)",
        f"DN RANGE = {'all' if lo is None else f'DN {lo} to {hi}'}",
        f"MODE = {mode}",
        f"SCOPE = {scope}",
        f"RULE BOOK = {rb_text}",
        f"VALVES IN RANGE = {len(sel)} ({sel['Project'].nunique()} projects)",
        f"VALVES IN FAMILY (all DN) = {len(full)} ({full['Project'].nunique()} projects)",
        f"DATE = {date.today().isoformat()}",
        "",
        "MODE = EXTEND: extend the family RULEBOOK (steps, order code construction) for the DN range of this pack.",
        "MODE = NEW: write a new family rule book modelled on RULEBOOK_EXAMPLE; inputs, preparation, global decisions and "
        "common checks come from COMMON and are not repeated.",
        "SCOPE = FULL: full rules including order code. SCOPE = LIGHT: manufacturer / type / material only, then "
        "\"MANUAL - sizing required\".",
    ]
    context = ["CONTEXT for the analyst pack. Sections are marked '##### SECTION: <NAME>'."]
    context += section("PACK INFO", "\n".join(info))
    for sec in ("COMMON", "RULEBOOK", "RULEBOOK_EXAMPLE", "INDEX", "DECISIONS", "NOTES_DIGEST", "VOCABULARY", "OPEN_ITEMS",
                "DATASHEET_INDEX", "MISSING_DATASHEETS", "CATALOGUE_INSTRUCTIONS"):
        context += section(sec, texts[sec])
    context += catalogue_sections()
    context += section("TYPE PROFILE", "\n".join(type_profile(full, present, lo, hi)))
    (attach / "CONTEXT.txt").write_text("\n".join(context) + "\n", encoding="utf-8")

    instr = DOCS / "ANALYST_INSTRUCTIONS.txt"
    shutil.copyfile(instr, attach / instr.name)
    if not NOTES_DOCX.exists():
        raise SystemExit(f"MISSING: {NOTES_DOCX}")
    shutil.copyfile(NOTES_DOCX, attach / NOTES_DOCX.name)
    base = f"{render_xlsx.slug(arg)}_{spec}"
    grouped = build_grouped(sel, ts, ps)
    write_xlsx(grouped, attach / f"{base}_grouped.xlsx", "Data")
    write_xlsx(build_rows(sel), attach / f"{base}_rows.xlsx", "Rows")

    files = sorted(p for p in attach.iterdir())
    if len(files) != 5:
        raise SystemExit(f"ATTACH must hold exactly 5 files, has {len(files)}: {[p.name for p in files]}")
    per_dn = sel.groupby(sel["_dn"].fillna(-1).astype(int)).size()
    readme = [f"Pack {name} - {date.today().isoformat()}", f"Family {family}, MODE {mode}, SCOPE {scope}", "",
              "Attach these 5 files in the chat (folder ATTACH):"]
    readme += [f"- {p.name} ({p.stat().st_size:,} bytes)" for p in files]
    readme += ["", f"Rows in {base}_grouped.xlsx: {len(grouped)}; valves: {len(sel)}",
               "Per DN (valves): " + ", ".join(f"DN {k if k >= 0 else '-'}: {v}" for k, v in per_dn.items())]
    (dest / "PACK_README.txt").write_text("\n".join(readme) + "\n", encoding="utf-8")

    if test:
        parts = ["ANSWER KEY - do NOT attach in the chat.",
                 f"Verified {spec} results of the rule book that were removed from the pack ({date.today().isoformat()}).",
                 "Counts are in the removed rows (Valves entering / Captured / Coverage / Exceptions)."]
        for sec, lines in key.items():
            parts += ["", "=" * 70, f"REMOVED FROM {sec}", "=" * 70] + lines
        (dest / "_ANSWER_KEY.txt").write_text("\n".join(parts) + "\n", encoding="utf-8")
    print(f"pack: {dest}")
    print("\n".join(readme[2:]))


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if a != "--test"]
    if len(args) == 1 and args[0].strip().upper() == "CATALOGUE":
        main_catalogue()
        raise SystemExit(0)
    if len(args) != 2:
        raise SystemExit('Usage: export_pack.py "<family or Base Object>" "<range e.g. DN20-50 or all>" [--test]  |  export_pack.py CATALOGUE')
    main(args[0], args[1], "--test" in sys.argv)
