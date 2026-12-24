
from pathlib import Path
from docx import Document

from app.services.table_manager import (
    format_table_structure,
)

INPUT_FILE = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

OUTPUT_DIR = Path("../storage/outputs")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

OUTPUT_FILE = OUTPUT_DIR / "table_formatting_test.docx"

# Load original manuscript
document = Document(INPUT_FILE)

# Count original tables and cell text
original_table_count = len(document.tables)

original_content = [
    cell.text
    for table in document.tables
    for row in table.rows
    for cell in row.cells
]

# Apply table formatting
results = format_table_structure(
    document,
    repeat_headers=True,
    no_row_split=True
)

# Save as a separate document
document.save(OUTPUT_FILE)

# Reopen formatted document
formatted = Document(OUTPUT_FILE)

formatted_content = [
    cell.text
    for table in formatted.tables
    for row in table.rows
    for cell in row.cells
]

print("\n========== TABLE FORMATTING TEST ==========")

print("Original tables:", original_table_count)
print("Formatted tables:", len(formatted.tables))

print(
    "Table count preserved:",
    original_table_count == len(formatted.tables)
)

print(
    "Cell content preserved:",
    original_content == formatted_content
)

print("\nFormatting results:")

for item in results:
    print(item)

print("\nHeader row verification:")

for index, table in enumerate(formatted.tables, start=1):
    tr_pr = table.rows[0]._tr.trPr

    header = (
        tr_pr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tblHeader")
        if tr_pr is not None else None
    )

    print(f"Table {index}: Header repeats =", header is not None)

print("\nOutput saved:", OUTPUT_FILE)
