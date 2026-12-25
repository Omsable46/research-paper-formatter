
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

from app.services.section_manager import manage_sections
from app.services.adaptive_layout_manager import (
    apply_adaptive_figure_layout
)


INPUT_FILE = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

OUTPUT_FILE = Path(
    "../storage/outputs/adaptive_figure_test_v2.docx"
)


def inspect_sections(document):

    print("\n========== SECTION INSPECTION ==========")

    for index, section in enumerate(document.sections, start=1):

        cols = section._sectPr.find(qn("w:cols"))

        column_count = (
            int(cols.get(qn("w:num"), "1"))
            if cols is not None
            else 1
        )

        print(f"\nSection {index}")
        print("Columns:", column_count)
        print("Page width:", round(section.page_width.inches, 3))
        print("Page height:", round(section.page_height.inches, 3))


def main():

    if not INPUT_FILE.exists():
        raise FileNotFoundError(INPUT_FILE)

    document = Document(INPUT_FILE)

    print("Original sections:", len(document.sections))

    # First: create one-column front matter
    # and two-column main content.
    section_report = manage_sections(
        document,
        columns=2
    )

    print("\n========== MAIN SECTION REPORT ==========")
    print(section_report)

    # Second: isolate Figure 4 and its caption
    # in a temporary one-column section.
    adaptive_report = apply_adaptive_figure_layout(
        document,
        figure_body_position=146,
        caption_body_position=147,
        restore_columns=2
    )

    print("\n========== ADAPTIVE LAYOUT REPORT ==========")
    print(adaptive_report)

    OUTPUT_FILE.parent.mkdir(
        parents=True,
        exist_ok=True
    )

    document.save(str(OUTPUT_FILE))

    # Reopen the saved document to validate it.
    validated_document = Document(OUTPUT_FILE)

    inspect_sections(validated_document)

    print("\nTotal sections:", len(validated_document.sections))
    print("Output:", OUTPUT_FILE)


if __name__ == "__main__":
    main()
