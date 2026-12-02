"""Check that the artifact can run: Python version, openpyxl, and study files.

Usage:
    python3 scripts/check_environment.py
"""
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
REQUIRED = [
    "study_materials/README.txt",
    "study_materials/coded_response_matrix_H_G_ids.xlsx",
    "study_materials/codebook.xlsx",
    "study_materials/interview_protocols_EN_AR.docx",
    "study_materials/interview_protocols_EN_AR.pdf",
]

ok = True
if sys.version_info < (3, 8):
    print(f"Python 3.8 or newer is needed; found {sys.version.split()[0]}")
    ok = False
try:
    import openpyxl
    print(f"openpyxl {openpyxl.__version__} found")
except ImportError:
    print("openpyxl is missing: run  pip install -r requirements.txt")
    ok = False
for f in REQUIRED:
    if not (ROOT / f).is_file():
        print(f"Missing file: {f}")
        ok = False

if ok:
    print("Environment OK")
else:
    sys.exit(1)
