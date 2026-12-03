"""Bring the supervisors' shared folder (01_Literatura) up to date with the Drive library.

Run from the repo root in VS Code's terminal:
    python scripts/sync_library.py            shows what it would do and changes nothing
    python scripts/sync_library.py --apply    copies the files and checks every copy

What it does, step by step:
  1. Goes through every file in the Drive library (01_literature/library).
  2. Looks for the same file in the shared copy: same folder, same citekey (titles may be shorter there).
  3. If the file is missing there, or its content differs (checked with a SHA-256 fingerprint), it is copied across.
  4. If the full path in the shared folder would pass 259 characters, the title is shortened in the shared copy only:
     first the subtitle is dropped, then the title is cut at a word. The citekey is never shortened, and a PDF and its
     text copy always get the same short name.
  5. After copying, each copy is checked again by its fingerprint.
  6. Files that are in the shared folder but not on the Drive are listed. They are never deleted: Ronaldo decides.
"""
import hashlib
import shutil
import sys
from pathlib import Path

from thesis_paths import LIBRARY, MAX_PATH, SHARED_LIBRARY


def fingerprint(path):
    """SHA-256 of a file: two files with the same fingerprint have exactly the same content."""
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


def citekey(name):
    """'Pedregal2020 - Forecasting ....pdf' gives 'Pedregal2020'. Files without ' - ' are matched by their full name."""
    return name.split(" - ", 1)[0] if " - " in name else None


def shorten(stem, room):
    """Make 'Citekey - Title – Subtitle' fit in `room` characters without touching the citekey."""
    if len(stem) <= room:
        return stem
    key, title = stem.split(" - ", 1)
    no_subtitle = f"{key} - {title.split(' – ')[0]}"
    if len(no_subtitle) <= room:
        return no_subtitle
    words, out = no_subtitle.split(" "), ""
    for w in words:
        if len(out) + len(w) + (1 if out else 0) > room:
            break
        out = f"{out} {w}" if out else w
    return out.rstrip(" ,;–-")


def main(apply):
    files = sorted(p for p in LIBRARY.rglob("*") if p.is_file())
    # A PDF and its text copy share a stem; the short name must fit the longer of their two paths.
    room_by_stem = {}
    for p in files:
        rel_dir = p.parent.relative_to(LIBRARY)
        ext = len(p.suffix)
        room = MAX_PATH - len(str(SHARED_LIBRARY / rel_dir)) - 1 - ext
        room_by_stem[p.stem] = min(room, room_by_stem.get(p.stem, room))

    copied, same, problems = 0, 0, []
    for p in files:
        rel_dir = p.parent.relative_to(LIBRARY)
        target_dir = SHARED_LIBRARY / rel_dir
        key = citekey(p.name)
        existing = None
        if target_dir.exists():
            for q in target_dir.iterdir():
                if q.is_file() and q.suffix == p.suffix and (
                        q.name == p.name or (key and q.name.startswith(f"{key} - "))):
                    existing = q
                    break
        if existing and fingerprint(existing) == fingerprint(p):
            same += 1
            continue
        if existing:
            target = existing  # keep the name already used in the shared folder
            action = "update"
        else:
            stem = p.stem if not key else shorten(p.stem, room_by_stem[p.stem])
            target = target_dir / f"{stem}{p.suffix}"
            action = "new" if stem == p.stem else "new (title shortened)"
        print(f"{action:22} {target.relative_to(SHARED_LIBRARY)}")
        if apply:
            target_dir.mkdir(parents=True, exist_ok=True)
            shutil.copy2(p, target)
            if fingerprint(target) != fingerprint(p):
                problems.append(str(target))
        copied += 1

    # Files in the shared copy with no matching file on the Drive: listed only, never deleted.
    drive_keys = {(f.parent.relative_to(LIBRARY), citekey(f.name) or f.name, f.suffix) for f in files}
    extra = [q for q in SHARED_LIBRARY.rglob("*") if q.is_file() and
             (q.parent.relative_to(SHARED_LIBRARY), citekey(q.name) or q.name, q.suffix) not in drive_keys]

    print()
    print(f"Already identical: {same}. To copy: {copied}." + ("" if apply else "  (nothing copied: add --apply to copy)"))
    for q in extra:
        print(f"Only in the shared folder (not deleted): {q.relative_to(SHARED_LIBRARY)}")
    if problems:
        print("COPY CHECK FAILED for:", *problems, sep="\n  ")
        sys.exit(1)
    if apply:
        print("Every copy checked by fingerprint: all match.")


if __name__ == "__main__":
    if not LIBRARY.exists() or not SHARED_LIBRARY.exists():
        sys.exit(f"Folder not found. Drive library: {LIBRARY}  Shared copy: {SHARED_LIBRARY}")
    main(apply="--apply" in sys.argv)
