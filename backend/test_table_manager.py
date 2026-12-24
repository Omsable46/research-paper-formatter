
import json
from pathlib import Path

from app.services.table_manager import analyse_tables_from_file


INPUT_FILE = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

OUTPUT_DIR = Path("../storage/outputs")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

OUTPUT_FILE = OUTPUT_DIR / "table_analysis_report.json"


report = analyse_tables_from_file(INPUT_FILE)

with open(OUTPUT_FILE, "w", encoding="utf-8") as file:
    json.dump(
        report,
        file,
        indent=4,
        ensure_ascii=False
    )

print("\n========== TABLE ANALYSIS ==========")

print("Total tables:", report["total_tables"])

for table in report["tables"]:
    print("\n--------------------------------")
    print("Table:", table["table_number"])
    print("Rows:", table["rows"])
    print("Columns:", table["columns"])
    print("Style:", table["style"])
    print("Column widths:", table["column_widths_inches"])
    print("Borders defined:", table["borders"]["defined"])
    print("Width analysis:", table["width_analysis"])

    for row in table["row_details"]:
        print(
            f"Row {row['row_number']}:",
            "Repeat header:", row["repeats_on_new_page"],
            "| Allows split:", row["allows_page_split"],
            "| Merged cells:", len(row["merged_cells"])
        )

print("\nReport saved:", OUTPUT_FILE)
