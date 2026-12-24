
import json
from pathlib import Path

from app.services.document_preservation_validator import (
    compare_document_objects
)

ORIGINAL_FILE = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

FORMATTED_FILE = Path(
    "../storage/outputs/section_manager_test.docx"
)

OUTPUT_FILE = Path(
    "../storage/outputs/preservation_report.json"
)

if not ORIGINAL_FILE.exists():
    raise SystemExit("Original manuscript not found.")

if not FORMATTED_FILE.exists():
    raise SystemExit("Formatted manuscript not found.")

report = compare_document_objects(
    ORIGINAL_FILE,
    FORMATTED_FILE
)

OUTPUT_FILE.parent.mkdir(
    parents=True,
    exist_ok=True
)

with open(OUTPUT_FILE, "w", encoding="utf-8") as file:
    json.dump(report, file, indent=4)

print("\n========== DOCUMENT PRESERVATION ==========")

print("Status:", report["status"])

for name, result in report["comparisons"].items():

    status = "PASS" if result["preserved"] else "WARNING"

    print(
        f"{name}: {result['original']} -> "
        f"{result['formatted']} [{status}]"
    )

print("\nAll objects preserved:", report["all_objects_preserved"])
print("Report saved:", OUTPUT_FILE)
