
from pathlib import Path
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

from app.services.reference_manager import (
    format_references_from_file,
    extract_reference_paragraphs
)


INPUT_FILE = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

OUTPUT_DIR = Path("../storage/outputs")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

OUTPUT_FILE = OUTPUT_DIR / "reference_formatting_test.docx"


# Format references
report = format_references_from_file(
    input_path=INPUT_FILE,
    output_path=OUTPUT_FILE,
    font_name="Times New Roman",
    font_size=9
)

print("\n========== REFERENCE FORMATTING ==========")

print(
    "Formatted references:",
    report["formatted_references"]
)

print("Output:", report["output_file"])


# Verify output
document = Document(OUTPUT_FILE)

references = extract_reference_paragraphs(document)

print("\n========== VERIFICATION ==========")

print("References after formatting:", len(references))

correct_font = 0
correct_indent = 0
correct_alignment = 0

for item in references:
    paragraph = item["paragraph"]

    if all(
        run.font.name == "Times New Roman"
        and run.font.size is not None
        and run.font.size.pt == 9
        for run in paragraph.runs
        if run.text.strip()
    ):
        correct_font += 1

    if (
        paragraph.paragraph_format.left_indent
        and paragraph.paragraph_format.first_line_indent
    ):
        correct_indent += 1

    if paragraph.alignment == WD_ALIGN_PARAGRAPH.LEFT:
        correct_alignment += 1


print("Correct font:", correct_font)
print("Correct indentation:", correct_indent)
print("Correct alignment:", correct_alignment)

print(
    "All references formatted:",
    len(references) == report["formatted_references"]
)

print(
    "All references have expected font:",
    correct_font == len(references)
)

print(
    "All references have hanging indentation:",
    correct_indent == len(references)
)
