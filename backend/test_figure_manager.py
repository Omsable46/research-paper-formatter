
from pathlib import Path
from docx import Document

from app.services.figure_manager import inspect_figure_layout

INPUT_FILE = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

if not INPUT_FILE.exists():
    raise SystemExit("Manuscript not found.")

document = Document(INPUT_FILE)

results = inspect_figure_layout(document, columns=2)

print("\n========== FIGURE LAYOUT ANALYSIS ==========")

for item in results:
    print(item)
