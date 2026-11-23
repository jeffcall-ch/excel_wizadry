"""Convert supplier PDFs to cached text (one .txt per PDF, pages marked).

Usage: python src/rules/pdf_to_text.py "<Supplier>" [file-name-substring]
Output: output/rules/pdf_text/<Supplier>/<pdf name>.txt ; existing files are skipped.
Requires: pip install pdfplumber
"""
import sys
from pathlib import Path

import pdfplumber

ROOT = Path(__file__).resolve().parents[2]
PDFS = ROOT / "Datasheets_TBY"
OUT = ROOT / "output" / "rules" / "pdf_text"


def convert(pdf: Path, dest: Path) -> int:
    chars = 0
    with pdfplumber.open(pdf) as doc, open(dest, "w", encoding="utf-8") as f:
        for i, page in enumerate(doc.pages, 1):
            text = page.extract_text() or ""
            chars += len(text)
            f.write(f"\n=== PAGE {i} ===\n{text}\n")
    return chars


def main(supplier, pattern=""):
    src = PDFS / supplier
    if not src.is_dir():
        raise SystemExit(f"Supplier folder not found: {src}")
    dest_dir = OUT / supplier
    dest_dir.mkdir(parents=True, exist_ok=True)
    for pdf in sorted(src.rglob("*.pdf")):
        if pattern.lower() not in pdf.name.lower():
            continue
        dest = dest_dir / (pdf.stem + ".txt")
        if dest.exists():
            print(f"cached  {pdf.name}")
            continue
        n = convert(pdf, dest)
        print(f"{'OK     ' if n > 100 else 'NO TEXT (scanned?)'} {pdf.name} chars={n}")


if __name__ == "__main__":
    if len(sys.argv) not in (2, 3):
        raise SystemExit("Usage: pdf_to_text.py <Supplier> [name-substring]")
    main(*sys.argv[1:])
