
import json
from pathlib import Path

from app.services.object_analyser import analyse_document_objects


INPUT_FILE = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

OUTPUT_DIR = Path("../storage/outputs")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

if not INPUT_FILE.exists():
    raise SystemExit(f"Manuscript not found: {INPUT_FILE}")

print("Analysing manuscript objects...")

report = analyse_document_objects(INPUT_FILE)

output_file = OUTPUT_DIR / "object_analysis_report.json"

with open(output_file, "w", encoding="utf-8") as file:
    json.dump(report, file, indent=4, ensure_ascii=False)

print("\n========== OBJECT ANALYSIS ==========")
print(json.dumps(report["summary"], indent=4))

print("\n========== TABLE DETAILS ==========")
for table in report["tables"]:
    print(table)

print("\n========== FIGURE DETAILS ==========")
for figure in report["figures"]["figures"]:
    print(figure)

print("\n========== EQUATION DETAILS ==========")
for equation in report["equations"]["equations"]:
    print(equation)

print("\n========== CAPTION DETAILS ==========")
for caption in report["captions"]:
    print(caption)

print("\nFull report saved at:", output_file)
