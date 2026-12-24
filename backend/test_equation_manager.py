
import json
from pathlib import Path

from app.services.equation_manager import (
    analyse_equations_from_file
)


INPUT_FILE = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

OUTPUT_DIR = Path("../storage/outputs")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

OUTPUT_FILE = OUTPUT_DIR / "equation_analysis_report.json"


report = analyse_equations_from_file(INPUT_FILE)

with open(OUTPUT_FILE, "w", encoding="utf-8") as file:
    json.dump(
        report,
        file,
        indent=4,
        ensure_ascii=False
    )


print("\n========== EQUATION ANALYSIS ==========")

print("Equation paragraphs:", report["total_equation_paragraphs"])
print("Total equations:", report["total_equations"])

print(
    "Numbered equation paragraphs:",
    report["numbered_equation_paragraphs"]
)

print(
    "Unnumbered equation paragraphs:",
    report["unnumbered_equation_paragraphs"]
)

for item in report["equations"]:
    print("\n--------------------------------")
    print("Paragraph:", item["paragraph_index"])
    print("Alignment:", item["alignment"])
    print("Equation count:", item["equation_count"])
    print("Detected number:", item["detected_number"])

    for equation in item["equations"]:
        print("Equation preview:", equation["text_preview"][:120])

print("\nReport saved:", OUTPUT_FILE)
