
import json
from pathlib import Path

from app.services.reference_manager import (
    analyse_references_from_file
)


INPUT_FILE = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

OUTPUT_DIR = Path("../storage/outputs")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

OUTPUT_FILE = OUTPUT_DIR / "reference_analysis_report.json"


report = analyse_references_from_file(INPUT_FILE)

with open(OUTPUT_FILE, "w", encoding="utf-8") as file:
    json.dump(
        report,
        file,
        indent=4,
        ensure_ascii=False
    )


print("\n========== REFERENCE ANALYSIS ==========")

print("Total references:", report["total_references"])
print("Numbered references:", report["numbered_references"])
print("Unnumbered references:", report["unnumbered_references"])
print("References with DOI:", report["references_with_doi"])
print("References with URL:", report["references_with_url"])
print("Detected style:", report["reference_style_hint"])

for reference in report["references"]:

    print("\n--------------------------------")

    print("Paragraph:", reference["paragraph_index"])
    print("Number:", reference["number"])
    print("DOI:", reference["doi"])
    print("URLs:", reference["urls"])
    print("Text:", reference["text"][:180])

print("\nReport saved:", OUTPUT_FILE)
