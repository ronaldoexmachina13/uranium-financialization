"""Keep the proof list (03_data/source_documents/source_manifest.csv) complete and correct.

Run from the repo root in VS Code's terminal:
    python scripts/update_proof_list.py            checks the list and changes nothing
    python scripts/update_proof_list.py --apply    adds a row for each unlisted proof document

What it does, step by step:
  1. Reads the proof list.
  2. Checks every listed file: it must still exist, and its SHA-256 fingerprint must match the one in the list.
     A changed or missing file is reported, never "fixed" silently.
  3. Finds proof documents in the folder that are not in the list (readme files and saved-page asset folders,
     whose names end in _files, are skipped).
  4. With --apply, adds one row per unlisted file with its size, fingerprint and page count filled in. The columns that
     need a person's judgement (issuer, document, date, where it came from, what was used, workbook items, raw data file)
     are set to TO FILL, for Ronaldo or the Data agent.
  5. Says whether the repo's copy (data/source_manifest.csv) still matches the Drive list.
"""
import csv
import hashlib
import sys

from thesis_paths import PROOF_DIR, PROOF_LIST, REPO

JUDGEMENT = ["issuer", "document", "document_date", "where_from", "what_was_used", "workbook_items", "raw_data_file"]


def fingerprint(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


def page_count(path):
    if path.suffix.lower() != ".pdf":
        return ""
    try:
        from pypdf import PdfReader
        return str(len(PdfReader(path).pages))
    except Exception:
        return ""


def main(apply):
    with open(PROOF_LIST, encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        columns, rows = reader.fieldnames, list(reader)
    listed = {r["file"] for r in rows}

    changed, gone = [], []
    for r in rows:
        p = PROOF_DIR / r["file"]
        if not p.exists():
            gone.append(r["file"])
        elif r.get("sha256") and fingerprint(p) != r["sha256"]:
            changed.append(r["file"])

    on_disk = []
    for p in sorted(PROOF_DIR.rglob("*")):
        rel = p.relative_to(PROOF_DIR).as_posix()
        if (not p.is_file() or p == PROOF_LIST or p.name.lower().startswith("readme")
                or any(part.endswith("_files") for part in p.relative_to(PROOF_DIR).parts[:-1])):
            continue
        on_disk.append(rel)
    unlisted = [f for f in on_disk if f not in listed]

    print(f"Rows in the list: {len(rows)}. Files missing: {len(gone)}. Files changed since listed: {len(changed)}. "
          f"Unlisted proof files: {len(unlisted)}.")
    for f in gone:
        print(f"  listed but missing: {f}")
    for f in changed:
        print(f"  fingerprint changed: {f}")
    for f in unlisted:
        print(f"  not listed: {f}")

    if apply and unlisted:
        with open(PROOF_LIST, "a", encoding="utf-8", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=columns)
            for rel in unlisted:
                p = PROOF_DIR / rel
                row = {c: "" for c in columns}
                row.update({c: "TO FILL" for c in JUDGEMENT if c in columns})
                row.update(file=rel, pages=page_count(p), bytes=str(p.stat().st_size), sha256=fingerprint(p))
                writer.writerow(row)
        print(f"Added {len(unlisted)} rows. Fill in the TO FILL columns before relying on them.")
    elif unlisted:
        print("(nothing added: add --apply to add rows)")

    repo_copy = REPO / "data" / "source_manifest.csv"
    if repo_copy.exists():
        same = repo_copy.read_bytes() == PROOF_LIST.read_bytes()
        print("Repo copy data/source_manifest.csv: " + ("matches the Drive list." if same else
              "differs from the Drive list (copy it across when Ronaldo next commits)."))


if __name__ == "__main__":
    if not PROOF_LIST.exists():
        sys.exit(f"Proof list not found: {PROOF_LIST}")
    main(apply="--apply" in sys.argv)
