"""Export the active Ball version: python src\\rules\\export_iterate.py "Ball".

The eight ATTACH files are copied without changing source workbooks or answers.
Existing nonempty packs are refused, never silently replaced.
"""
import argparse
from datetime import date
import re
import shutil
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[2]
DOCS = ROOT / "docs" / "valve_rules"


def family_paths(family):
    if family.strip().lower() not in ("ball", "ball valve"):
        raise ValueError(f"No versioned rule book configured for family {family!r}")
    return "Ball", DOCS / "ball_valve"


def current_version(folder):
    text = (folder / "CURRENT.md").read_text(encoding="utf-8-sig")
    match = re.search(r"^Current version: v(\d+)\s*$", text, re.M)
    if not match:
        raise ValueError("CURRENT.md must name exactly one current version")
    if len(re.findall(r"^Current version:", text, re.M)) != 1:
        raise ValueError("CURRENT.md contains multiple active version pointers")
    return int(match.group(1))


def exclusive_copy(source, destination):
    with Path(source).open("rb") as src, Path(destination).open("xb") as dst:
        shutil.copyfileobj(src, dst)


def vocabulary_ball(text):
    sections = re.findall(r"(?ms)^## .+?(?=^## |\Z)", text)
    ball = next(s for s in sections if s.startswith("## 1. Ball valves"))
    actuator = next(s for s in sections if s.startswith("## 3. ACTUATOR"))
    actuator = re.split(r"(?m)^### 3\.2 ", actuator, maxsplit=1)[0]
    return ball.rstrip() + "\n\n" + actuator.rstrip() + "\n"


def export(family):
    family, folder = family_paths(family)
    version = current_version(folder)
    versions = folder / "versions"
    pack = ROOT / "output" / "pack" / f"{family}-ITERATE-v{version}"
    attach = pack / "ATTACH"
    if pack.exists() and any(pack.iterdir()):
        raise FileExistsError(f"Pack already exists: {pack}. Archive it explicitly before re-exporting.")
    sources = {
        "ITERATE_INSTRUCTIONS.txt": DOCS / "ITERATE_INSTRUCTIONS.txt",
        f"rules_v{version}_yaml.txt": versions / f"rules_v{version}.yaml",
        "run_rules_py.txt": Path(__file__).with_name("run_rules.py"),
        f"BASELINE_v{version}.txt": versions / f"METRICS_v{version}.json",
        "all_valves.xlsx": ROOT / "output" / "all_valves_merged_w_ATEX_zone.xlsx",
        "Valves.docx": ROOT / "OneNote_input" / "Valves.docx",
    }
    workbook = ROOT / "output" / "rules" / "Ball_Valve_Rules.xlsx"
    for path in [*sources.values(), versions / f"RULEBOOK_v{version}.md", workbook]:
        if not path.is_file():
            raise FileNotFoundError(path)
    sections = [
        ("PACK INFO", f"Family: {family}\nCurrent version: v{version}\nDate: {date.today().isoformat()}\n"
         "Active snapshot: CURRENT.md; all measurements use the attached reference runner unchanged."),
        ("INDEX", (DOCS / "INDEX.md").read_text(encoding="utf-8-sig")),
        ("COMMON", (DOCS / "COMMON.md").read_text(encoding="utf-8-sig")),
        (f"RULEBOOK v{version}", (versions / f"RULEBOOK_v{version}.md").read_text(encoding="utf-8-sig")),
        ("NOTES_DIGEST", (DOCS / "NOTES_DIGEST.md").read_text(encoding="utf-8-sig")),
        ("VOCABULARY Ball", vocabulary_ball((DOCS / "VOCABULARY.md").read_text(encoding="utf-8-sig"))),
    ]
    for supplier in ("End", "Klinger Schoenenberg"):
        sections.append((f"CATALOGUE {supplier}", (DOCS / "catalogues" / f"{supplier}.md").read_text(encoding="utf-8-sig")))
    wb = load_workbook(workbook)
    if "Exceptions & open items" not in wb.sheetnames:
        raise ValueError("Family workbook has no Exceptions & open items sheet")
    for sheet in list(wb):
        if sheet.title != "Exceptions & open items":
            wb.remove(sheet)
    # Keep the sheet itself (including all answer cells), not a lossy dataframe view.
    attach.mkdir(parents=True)
    for name, source in sources.items():
        exclusive_copy(source, attach / name)
    with (attach / "RULES.txt").open("x", encoding="utf-8") as handle:
        handle.write("\n\n".join(f"##### SECTION: {name}\n{text.rstrip()}" for name, text in sections) + "\n")
    wb.save(attach / "ANSWERS.xlsx")
    wb.close()
    files = sorted(attach.iterdir(), key=lambda p: p.name)
    if len(files) != 8 or any(not p.is_file() for p in files):
        raise RuntimeError(f"ATTACH must contain exactly eight files: {attach}")
    listing = [f"{p.name}: {p.stat().st_size} bytes" for p in files]
    with (pack / "PACK_README.txt").open("x", encoding="utf-8") as handle:
        handle.write(f"Date: {date.today().isoformat()}\nFamily: {family}\nVersion: v{version}\n\nATTACH (exactly 8 files)\n"
                     + "\n".join(listing) + "\n")
    print("\n".join(listing))
    return pack


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("family")
    export(parser.parse_args().family)
