"""Make a text copy (.md) for every library PDF that does not have one yet.

Run from the repo root in VS Code's terminal:
    python scripts/make_text_copies.py            lists the PDFs without a text copy, changes nothing
    python scripts/make_text_copies.py --apply    writes the missing text copies

What it does, step by step:
  1. Goes through every PDF in 01_literature/library/01_Original/01_pdf (all topic folders).
  2. Checks 01_Original/02_md for a file with exactly the same name ending in .md (the naming rule).
  3. For each one missing, reads the PDF's text page by page with pypdf and writes it to the .md file,
     with a form-feed character between pages (the same layout as the existing text copies).
  4. A PDF with almost no text is probably a scan: it is listed for OCR instead of being written as an empty copy.
Existing text copies are never overwritten.
"""
import sys

from pypdf import PdfReader

from thesis_paths import MD_DIR, PDF_DIR

MIN_CHARS = 200  # fewer characters than this for the whole PDF means it is probably a scanned image


def main(apply):
    written, missing, scans = 0, 0, []
    for pdf in sorted(PDF_DIR.rglob("*.pdf")):
        md = MD_DIR / f"{pdf.stem}.md"
        if md.exists():
            continue
        missing += 1
        text = "\f".join((page.extract_text() or "") for page in PdfReader(pdf).pages)
        if len(text.strip()) < MIN_CHARS:
            scans.append(pdf.name)
            continue
        print(f"text copy needed: {md.name}")
        if apply:
            md.write_text(text, encoding="utf-8")
            written += 1
    print()
    print(f"PDFs without a text copy: {missing}. Written now: {written}."
          + ("" if apply else "  (nothing written: add --apply to write them)"))
    for name in scans:
        print(f"Looks scanned, needs OCR (not written): {name}")


if __name__ == "__main__":
    if not PDF_DIR.exists():
        sys.exit(f"Library folder not found: {PDF_DIR}")
    main(apply="--apply" in sys.argv)
