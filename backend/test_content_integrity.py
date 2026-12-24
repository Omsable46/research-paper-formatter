
import json
from pathlib import Path

from app.services.content_integrity_validator import (
    validate_content_integrity
)

ORIGINAL_FILE = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

FORMATTED_FILE = Path(
    "../storage/outputs/section_manager_test.docx"
)

OUTPUT_FILE = Path(
    "../storage/outputs/content_integrity_report.json"
)

if not ORIGINAL_FILE.exists():
    raise SystemExit("Original manuscript not found.")

if not FORMATTED_FILE.exists():
    raise SystemExit("Formatted manuscript not found.")

report = validate_content_integrity(
    ORIGINAL_FILE,
    FORMATTED_FILE
)

OUTPUT_FILE.parent.mkdir(
    parents=True,
    exist_ok=True
)

with open(OUTPUT_FILE, "w", encoding="utf-8") as file:
    json.dump(report, file, indent=4, ensure_ascii=False)

print("\n========== CONTENT INTEGRITY VALIDATION ==========")

print("Overall status:", report["status"])

for name, result in report["checks"].items():

    status = "PASS" if result["identical"] else "WARNING"

    print(f"\n{name}: [{status}]")

    print("Original count:", result["original_count"])
    print("Formatted count:", result["formatted_count"])

    if "missing" in result:
        print("Missing:", result["missing"])
        print("Additional:", result["additional"])

print("\nAll content preserved:", report["all_content_preserved"])
print("Report saved:", OUTPUT_FILE)
