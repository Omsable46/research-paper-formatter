
from pathlib import Path
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

from app.services.equation_manager import (
    format_equations_from_file,
    get_equation_elements,
    get_equation_text
)


INPUT_FILE = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

OUTPUT_DIR = Path("../storage/outputs")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

OUTPUT_FILE = OUTPUT_DIR / "equation_formatting_test.docx"


report = format_equations_from_file(
    input_path=INPUT_FILE,
    output_path=OUTPUT_FILE,
    alignment=WD_ALIGN_PARAGRAPH.CENTER,
    space_before=3,
    space_after=3
)

print("\n========== EQUATION FORMATTING TEST ==========")

print(
    "Formatted equation paragraphs:",
    report["formatted_equation_paragraphs"]
)

print(
    "Skipped empty equation paragraphs:",
    report["skipped_empty_equation_paragraphs"]
)

print("Output:", report["output_file"])


# Verify output
document = Document(OUTPUT_FILE)

equation_count = 0
centered_count = 0
equation_text_count = 0

for paragraph in document.paragraphs:
    equations = get_equation_elements(paragraph)

    if not equations:
        continue

    equation_count += len(equations)

    has_text = any(
        get_equation_text(eq).strip()
        for eq in equations
    )

    if has_text:
        equation_text_count += 1

        if paragraph.alignment == WD_ALIGN_PARAGRAPH.CENTER:
            centered_count += 1

print("\n========== VERIFICATION ==========")
print("Native equation objects:", equation_count)
print("Non-empty equation paragraphs:", equation_text_count)
print("Centered equation paragraphs:", centered_count)

print(
    "All non-empty equation paragraphs centered:",
    centered_count == equation_text_count
)

