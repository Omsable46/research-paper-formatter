
from pathlib import Path

from docx import Document

from app.services.section_manager import manage_sections


UPLOAD_DIR = Path("../storage/uploads")
OUTPUT_DIR = Path("../storage/outputs")

OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

files = list(UPLOAD_DIR.glob("*.docx"))

if not files:
    raise SystemExit("No DOCX files found in storage/uploads.")

# Use the first DOCX file for the initial test.
input_file = UPLOAD_DIR / "563fc7ebb997401393fac1143c5b489b.docx"

if not input_file.exists():
    raise SystemExit(f"Manuscript not found: {input_file}")

document = Document(input_file)

result = manage_sections(document, columns=2)

output_file = OUTPUT_DIR / "section_manager_test.docx"
document.save(output_file)

print("Input:", input_file.name)
print("Result:", result)
print("Output:", output_file)
print("Sections detected after formatting:", len(document.sections))
