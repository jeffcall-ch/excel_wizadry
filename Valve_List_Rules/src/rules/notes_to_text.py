"""Extract the colleague notes (Word export of OneNote) to text when the file changed.

Purpose: compare SHA-256 of OneNote_input/Valves.docx with
output/rules/notes_text/manifest.json. If new or changed, write the text
(headings, paragraphs, tables; no images) to output/rules/notes_text/Valves.txt
and update the manifest.
Prints one of: NOTES CHANGED / NOTES UNCHANGED / NO EXPORT.
Usage: ..\\.venv\\Scripts\\python.exe src\\rules\\notes_to_text.py
Requires: pip install python-docx
"""
import hashlib
import json
from datetime import date
from pathlib import Path

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph

ROOT = Path(__file__).resolve().parents[2]
SOURCE = ROOT / "OneNote_input" / "Valves.docx"
OUT_DIR = ROOT / "output" / "rules" / "notes_text"
OUT_TXT = OUT_DIR / "Valves.txt"
MANIFEST = OUT_DIR / "manifest.json"


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def iter_blocks(doc):
    """Yield paragraphs and tables in document order."""
    for child in doc.element.body.iterchildren():
        if child.tag.endswith("}p"):
            yield Paragraph(child, doc)
        elif child.tag.endswith("}tbl"):
            yield Table(child, doc)


def extract_text(path: Path) -> str:
    doc = Document(str(path))
    lines = []
    for block in iter_blocks(doc):
        if isinstance(block, Paragraph):
            text = block.text.strip()
            if not text:
                continue
            style = block.style.name if block.style is not None else ""
            if style.lower().startswith("heading") or style == "Title":
                level = "".join(c for c in style if c.isdigit()) or "1"
                lines.append("")
                lines.append("#" * int(level) + " " + text)
            else:
                lines.append(text)
        else:
            lines.append("[TABLE]")
            for row in block.rows:
                cells = []
                for cell in row.cells:
                    t = " ".join(cell.text.split())
                    if not cells or cells[-1] != t:  # skip merged-cell repeats
                        cells.append(t)
                lines.append(" | ".join(cells))
            lines.append("[/TABLE]")
    return "\n".join(lines).strip() + "\n"


def main() -> int:
    if not SOURCE.exists():
        print("NO EXPORT")
        return 0
    digest = sha256(SOURCE)
    old = {}
    if MANIFEST.exists():
        try:
            old = json.loads(MANIFEST.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            old = {}
    if old.get("sha256") == digest and OUT_TXT.exists():
        print("NOTES UNCHANGED")
        return 0
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    OUT_TXT.write_text(extract_text(SOURCE), encoding="utf-8")
    MANIFEST.write_text(
        json.dumps(
            {
                "source": SOURCE.name,
                "sha256": digest,
                "extracted": date.today().isoformat(),
            },
            indent=2,
        ),
        encoding="utf-8",
    )
    print("NOTES CHANGED")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
