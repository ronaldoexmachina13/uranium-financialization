"""Where the thesis folders live on Ronaldo's PC. The helper scripts in this folder all import these paths.

If a folder moves, change it here once (or set the environment variable named next to it).
"""
import os
from pathlib import Path

# The thesis folder on Google Drive (Mirror mode), documents and evidence.
DRIVE = Path(os.environ.get("THESIS_DRIVE", r"C:\Users\ronal\My Drive\Uranium_Thesis"))

# The ISCAP OneDrive folder shared with the supervisors.
SHARED = Path(os.environ.get("THESIS_SHARED", r"C:\Users\ronal\OneDrive - Instituto Politécnico do Porto\Tese – Urânio (partilha)"))

# This repo (code and data): the folder above scripts/.
REPO = Path(__file__).resolve().parents[1]

LIBRARY = DRIVE / "01_literature" / "library"
PDF_DIR = LIBRARY / "01_Original" / "01_pdf"
MD_DIR = LIBRARY / "01_Original" / "02_md"
SHARED_LIBRARY = SHARED / "01_Literatura"
PROOF_DIR = DRIVE / "03_data" / "source_documents"
PROOF_LIST = PROOF_DIR / "source_manifest.csv"

# Windows cannot open a file whose full path is longer than this.
MAX_PATH = 259
