
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

from app.services.section_manager import manage_sections
from app.services.adaptive_table_layout_manager import (
    apply_adaptive_layout_to_wide_tables,
)
from app.services.content_integrity_validator import (
    validate_content_integrity,
)


INPUT_FILE = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

OUTPUT_FILE = Path(
    "../storage/outputs/adaptive_all_tables_test.docx"
)


def inspect_sections(document):

    print("\n========== SECTION INSPECTION ==========")

    for index, section in enumerate(document.sections, start=1):

        cols = section._sectPr.find(qn("w:cols"))

        count = (
            int(cols.get(qn("w:num"), "1"))
            if cols is not None
            else 1
        )

        print(f"Section {index}: {count} column(s)")


def main():

    original = Document(INPUT_FILE)
    original_table_count = len(original.tables)

    print("Original tables:", original_table_count)

    # Establish the journal's normal layout first.
    section_report = manage_sections(
        original,
        columns=2,
    )

    print("\nMain section report:")
    print(section_report)

    # Automatically adapt all oversized tables.
    layout_report = apply_adaptive_layout_to_wide_tables(
        original,
        columns=2,
        spacing_inches=0.2,
    )

    print("\n========== ADAPTIVE TABLE REPORT ==========")
    print("Total tables:", layout_report["total_tables"])
    print("Column width:", layout_report["column_width_inches"])
    print("Full-width tables:", layout_report["full_width_applied"])

    for item in layout_report["reports"]:
        print(item)

    OUTPUT_FILE.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    original.save(str(OUTPUT_FILE))

    # Reopen saved output.
    formatted = Document(OUTPUT_FILE)

    print("\n========== OBJECT VALIDATION ==========")
    print("Original tables:", original_table_count)
    print("Formatted tables:", len(formatted.tables))
    print("Formatted sections:", len(formatted.sections))

    if len(formatted.tables) != original_table_count:
        raise AssertionError("Table count changed!")

    inspect_sections(formatted)

    # Compare original and formatted content.
    integrity = validate_content_integrity(
        str(INPUT_FILE),
        str(OUTPUT_FILE),
    )

    print("\n========== CONTENT INTEGRITY ==========")
    print(integrity)

    print("\nOutput:", OUTPUT_FILE)


if __name__ == "__main__":
    main()
