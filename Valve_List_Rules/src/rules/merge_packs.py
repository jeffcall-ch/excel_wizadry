"""Merge exported analyst packs without modifying their source folders."""

import hashlib
import re
import shutil
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook


ROOT = Path(__file__).resolve().parents[2]
HEADER = re.compile(r"^##### SECTION: (.+?)\s*$", re.MULTILINE)


def required_file(folder, name):
    if not folder.is_dir():
        raise SystemExit(f"Expected pack attachment folder is missing: {folder}")
    matches = [p for p in folder.iterdir() if p.name.casefold() == name.casefold()]
    if len(matches) != 1 or not matches[0].is_file():
        raise SystemExit(f"Expected exactly one {name} in {folder}; found {len(matches)}")
    return matches[0]


def context_parts(path):
    text = path.read_text(encoding="utf-8")
    matches = list(HEADER.finditer(text))
    prefix = text[:matches[0].start()] if matches else text
    sections = {}
    for i, match in enumerate(matches):
        end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
        name = match.group(1).strip()
        if name in sections:
            raise SystemExit(f"Duplicate context section {name!r} in {path}")
        sections[name] = text[match.end():end].lstrip("\r\n")
    return prefix, sections


def unique_sheet_name(name, used):
    base = re.sub(r"[\[\]:*?/\\]", "_", name)[:31] or "Sheet"
    candidate, number = base, 2
    while candidate.casefold() in used:
        suffix = f"_{number}"
        candidate = base[:31 - len(suffix)] + suffix
        number += 1
    used.add(candidate.casefold())
    return candidate


def merge_books(packs, out_path, kind):
    result = Workbook()
    result.remove(result.active)
    used = set()
    for group, attach in packs:
        matches = [p for p in attach.glob("*.xlsx") if p.stem.endswith(f"_{kind}")]
        if len(matches) != 1:
            raise SystemExit(f"Expected exactly one *_{kind}.xlsx in {attach}; found {len(matches)}")
        source = load_workbook(matches[0], data_only=True, read_only=True)
        try:
            for sheet in source.worksheets:
                target = result.create_sheet(unique_sheet_name(f"{group}-{sheet.title}", used))
                for row in sheet.iter_rows(values_only=True):
                    target.append(row)
        finally:
            source.close()
    result.save(out_path)
    result.close()


def main(args):
    if len(args) < 3:
        raise SystemExit("Usage: merge_packs.py <OUT_NAME> <pack folder> <pack folder> ...")
    out_name, *folders = args
    packs = []
    for raw in folders:
        folder = Path(raw).resolve()
        attach = folder if folder.name.casefold() == "attach" else folder / "ATTACH"
        required_file(attach, "CONTEXT.txt")
        required_file(attach, "ANALYST_INSTRUCTIONS.txt")
        required_file(attach, "Valves.docx")
        for kind in ("grouped", "rows"):
            matches = [p for p in attach.glob("*.xlsx") if p.stem.endswith(f"_{kind}")]
            if len(matches) != 1:
                raise SystemExit(f"Expected exactly one *_{kind}.xlsx in {attach}; found {len(matches)}")
        group = folder.name[:-4] if folder.name.endswith("-all") else folder.name
        packs.append((group, attach))

    out = ROOT / "output" / "pack" / out_name
    if any(out.resolve() == attach.resolve() for _, attach in packs):
        raise SystemExit(f"Output would overwrite an input pack: {out}")
    contexts = [context_parts(required_file(a, "CONTEXT.txt")) for _, a in packs]
    instructions = [required_file(a, "ANALYST_INSTRUCTIONS.txt").read_bytes() for _, a in packs]
    if any(value != instructions[0] for value in instructions[1:]):
        print("WARNING: ANALYST_INSTRUCTIONS.txt differs between packs")
    docs = [required_file(a, "Valves.docx") for _, a in packs]
    hashes = []
    for path in docs:
        digest = hashlib.sha256()
        with path.open("rb") as stream:
            for block in iter(lambda: stream.read(1024 * 1024), b""):
                digest.update(block)
        hashes.append(digest.hexdigest())
    if any(value != hashes[0] for value in hashes[1:]):
        print("WARNING: Valves.docx differs between packs (copying first pack)")

    names = list(dict.fromkeys(name for _, sections in contexts for name in sections))
    merged = [contexts[0][0].rstrip(), "##### SECTION: MERGED PACK INFO"]
    merged += [f"- {group}" for group, _ in packs]
    merged += ["Sections tagged [<group>] belong to that group only; untagged sections are shared.",
               "Excel sheets are named <group>-<original sheet>."]
    for name in names:
        values = [sections.get(name) for _, sections in contexts]
        if all(value is not None for value in values) and all(v == values[0] for v in values[1:]):
            merged += [f"##### SECTION: {name}", values[0].rstrip()]
        else:
            for (group, _), value in zip(packs, values):
                if value is not None:
                    merged += [f"##### SECTION: {name} [{group}]", value.rstrip()]

    attach_out = out / "ATTACH"
    attach_out.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(required_file(packs[0][1], "ANALYST_INSTRUCTIONS.txt"),
                    attach_out / "ANALYST_INSTRUCTIONS.txt")
    shutil.copyfile(docs[0], attach_out / "Valves.docx")
    (attach_out / "CONTEXT.txt").write_text("\n\n".join(merged).rstrip() + "\n", encoding="utf-8")
    merge_books(packs, attach_out / f"{out_name}_grouped.xlsx", "grouped")
    merge_books(packs, attach_out / f"{out_name}_rows.xlsx", "rows")


if __name__ == "__main__":
    main(sys.argv[1:])
