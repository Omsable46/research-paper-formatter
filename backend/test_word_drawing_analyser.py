
import json
from pathlib import Path
from docx import Document

from app.services.word_drawing_analyser import (
    analyse_word_drawings
)

INPUT_FILE = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

OUTPUT_FILE = Path(
    "../storage/outputs/word_drawing_report.json"
)

if not INPUT_FILE.exists():
    raise SystemExit("Manuscript not found.")

document = Document(INPUT_FILE)

report = analyse_word_drawings(document)

OUTPUT_FILE.parent.mkdir(
    parents=True,
    exist_ok=True
)

with open(OUTPUT_FILE, "w", encoding="utf-8") as file:
    json.dump(report, file, indent=4, ensure_ascii=False)

print("\n========== WORD DRAWING ANALYSIS ==========")

print("Total drawings:", report["total_drawings"])
print("Embedded images:", report["embedded_images"])
print("Editable drawings:", report["editable_drawings"])
print("Decorative shapes:", report["decorative_shapes"])

for drawing in report["drawings"]:

    print("\nParagraph:", drawing["paragraph_index"])
    print("Name:", drawing["name"])
    print("Type:", drawing["object_type"])
    print("Image count:", drawing["embedded_image_count"])
    print("Text boxes:", drawing["text_box_count"])

    for text in drawing["text_box_content"]:
        print("Text preview:", text[:250])

print("\nReport saved:", OUTPUT_FILE)
