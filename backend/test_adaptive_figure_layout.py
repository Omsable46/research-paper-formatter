
from pathlib import Path

from docx import Document

from app.services.section_manager import manage_sections
from app.services.adaptive_table_layout_manager import (
    apply_adaptive_layout_to_wide_tables,
)
from app.services.figure_caption_mapper import (
    map_figures_to_captions,
)
from app.services.figure_manager import inspect_images
from app.services.adaptive_figure_layout_manager import (
    apply_adaptive_layout_to_figures,
    get_embedded_picture_elements,
)
from app.services.content_integrity_validator import (
    validate_content_integrity,
)


BASE_DIR = Path(__file__).resolve().parent.parent

INPUT_FILE = (
    BASE_DIR
    / "storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

OUTPUT_FILE = (
    BASE_DIR
    / "storage/outputs/adaptive_figure_layout_test.docx"
)


def main():

    print("\n========== ADAPTIVE FIGURE LAYOUT TEST ==========")

    document = Document(str(INPUT_FILE))

    # 1. Establish document sections.
    section_report = manage_sections(
        document,
        columns=2,
    )
    print("\nSection management:")
    print(section_report)

    # 2. Process wide tables first.
    table_report = apply_adaptive_layout_to_wide_tables(
        document,
        columns=2,
        spacing_inches=0.2,
    )
    print("\nTable layout:")
    print(table_report)

    # 3. Map figures after table section changes.
    mapping_report = map_figures_to_captions(document)
    figure_mappings = mapping_report.get("figure_mappings", [])

    image_reports = inspect_images(
        document,
        columns=2,
        spacing_inches=0.2,
    )

    print("\nEmbedded picture elements:")
    print(len(get_embedded_picture_elements(document)))

    print("\nFigure mappings:")
    for index, mapping in enumerate(figure_mappings, start=1):
        print(
            index,
            mapping.get("caption"),
            "image position:",
            mapping.get("object_position"),
            "caption position:",
            mapping.get("caption_position"),
        )

    print("\nImage inspection:")
    for report in image_reports:
        print(report)

    # 4. Apply figure resizing and adaptive sections.
    figure_report = apply_adaptive_layout_to_figures(
        document=document,
        figure_mappings=figure_mappings,
        image_reports=image_reports,
        columns=2,
    )

    print("\nFigure layout report:")
    print(figure_report)

    # 5. Save test output separately.
    OUTPUT_FILE.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    document.save(str(OUTPUT_FILE))

    print("\nSaved:", OUTPUT_FILE)

    # 6. Validate content preservation.
    integrity_report = validate_content_integrity(
        str(INPUT_FILE),
        str(OUTPUT_FILE),
    )

    print("\nContent integrity:")
    print(integrity_report)

    print("\n========== TEST COMPLETE ==========")


if __name__ == "__main__":
    main()
