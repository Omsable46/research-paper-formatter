
from pathlib import Path
from io import BytesIO

from docx import Document

from app.services.template_manuscript_mapper import (
    build_template_manuscript_mapping,
)
from app.services.formatting_engine_v2 import (
    get_target_column_layout,
    get_object_geometry_resolver,
    apply_page_format,
    apply_template_columns,
)
from app.services.adaptive_table_layout_manager import (
    analyse_table_layout,
    adjust_table_column_widths,
)
from app.services.figure_caption_mapper import (
    map_figures_to_captions,
)
from app.services.figure_manager import inspect_images
from app.services.adaptive_figure_layout_manager import (
    get_embedded_picture_elements,
    resize_figure,
)
from app.services.document_layout_coordinator import (
    coordinate_document_layout,
)


BASE = Path(__file__).resolve().parent

MANUSCRIPT_PATH = (
    BASE.parent
    / "storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

TEMPLATE_DIR = BASE / "tests/fixtures/templates"
OUTPUT_DIR = BASE.parent / "storage/outputs/coordinator_validation"

TEMPLATES = [
    "aetic.docx",
    "ecti_cit.docx",
    "ijimai.docx",
    "ijirt.docx",
    "tcsst.docx",
]


def count_media(path):
    from zipfile import ZipFile

    with ZipFile(path) as archive:
        return len([
            name for name in archive.namelist()
            if name.startswith("word/media/")
        ])


def resize_images(document, figure_mappings, image_reports):
    """Preserve the existing proportional image-resizing behaviour."""

    picture_elements = get_embedded_picture_elements(document)

    if len(picture_elements) != len(image_reports):
        raise ValueError(
            "Picture and image-report counts differ: "
            f"{len(picture_elements)} != {len(image_reports)}"
        )

    offset = 0

    for mapping in figure_mappings:
        count = int(mapping.get("object_count", 1))
        reports = image_reports[offset:offset + count]
        pictures = picture_elements[offset:offset + count]

        if len(reports) != count or len(pictures) != count:
            raise ValueError("Figure image mapping is incomplete.")

        for report, picture in zip(reports, pictures):
            if report.get("needs_resize"):
                resize_figure(
                    picture,
                    report["recommended_width"],
                    report["recommended_height"],
                )

        offset += count

    if offset != len(image_reports):
        raise ValueError("Unmapped image reports remain.")


def main():
    manuscript_bytes = MANUSCRIPT_PATH.read_bytes()

    original = Document(BytesIO(manuscript_bytes))
    original_text = [
        p.text for p in original.paragraphs
    ]
    original_tables = [
        [[cell.text for cell in row.cells] for row in table.rows]
        for table in original.tables
    ]

    original_media = count_media(MANUSCRIPT_PATH)

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    print("Original paragraphs:", len(original_text))
    print("Original tables:", len(original_tables))
    print("Original media:", original_media)

    results = []

    for template_name in TEMPLATES:
        print("\n" + "=" * 65)
        print("TESTING:", template_name)
        print("=" * 65)

        try:
            template_path = TEMPLATE_DIR / template_name

            mapping = build_template_manuscript_mapping(
                template_path.read_bytes(),
                manuscript_bytes,
                include_layout=True,
            )

            if mapping.get("status") != "success":
                raise RuntimeError(
                    f"Template mapping failed: {mapping.get('warnings')}"
                )

            profile = mapping["template_analysis"]
            page_profile = profile.get("page", {})

            layout = get_target_column_layout(page_profile)
            main_columns = layout["main_columns"]

            document = Document(BytesIO(manuscript_bytes))

            apply_page_format(document, page_profile)

            apply_template_columns(
                document,
                layout["sections"],
            )

            table_resolver = get_object_geometry_resolver(
                mapping,
                "TABLE",
            )

            table_reports = analyse_table_layout(
                document,
                columns=main_columns,
                spacing_inches=0.2,
                geometry_resolver=table_resolver,
            )

            figure_mapping_result = map_figures_to_captions(document)
            figure_mappings = figure_mapping_result.get(
                "figure_mappings", []
            )

            figure_resolver = get_object_geometry_resolver(
                mapping,
                "FIGURE",
            )

            image_reports = inspect_images(
                document,
                columns=main_columns,
                spacing_inches=0.2,
                geometry_resolver=figure_resolver,
            )

            # Resize images without creating independent figure sections.
            resize_images(
                document,
                figure_mappings,
                image_reports,
            )

            coordinator_report = coordinate_document_layout(
                document=document,
                table_reports=table_reports,
                figure_mappings=figure_mappings,
                image_reports=image_reports,
                normal_columns=main_columns,
            )

            table_width_report = adjust_table_column_widths(document)

            output_path = (
                OUTPUT_DIR / f"{template_path.stem}_coordinated.docx"
            )

            document.save(output_path)

            # Reopen the saved document and verify content.
            formatted = Document(output_path)

            formatted_text = [
                p.text for p in formatted.paragraphs
            ]

            formatted_tables = [
                [[cell.text for cell in row.cells] for row in table.rows]
                for table in formatted.tables
            ]

            formatted_media = count_media(output_path)

            original_nonempty = [
                text.strip() for text in original_text if text.strip()
            ]

            formatted_nonempty = [
                text.strip() for text in formatted_text if text.strip()
            ]

            text_preserved = original_nonempty == formatted_nonempty
            tables_preserved = original_tables == formatted_tables
            media_preserved = original_media == formatted_media

            print("Output:", output_path)
            print("Columns:", main_columns)
            print("Regions detected:", coordinator_report["regions_detected"])
            print("Regions applied:", coordinator_report["regions_applied"])
            print("Regions skipped:", coordinator_report["regions_skipped"])
            print("Text preserved:", text_preserved)
            print("Tables preserved:", tables_preserved)
            print("Media preserved:", media_preserved)
            print("Table width report:", table_width_report)

            results.append({
                "template": template_name,
                "status": "success",
                "regions": coordinator_report["regions_applied"],
                "skipped": coordinator_report["regions_skipped"],
                "text_preserved": text_preserved,
                "tables_preserved": tables_preserved,
                "media_preserved": media_preserved,
                "original_paragraph_count": len(original_text),
                "formatted_paragraph_count": len(formatted_text),
            })

        except Exception as error:
            print("FAILED:", type(error).__name__, str(error))

            results.append({
                "template": template_name,
                "status": "failed",
                "error": str(error),
            })

    print("\n" + "=" * 65)
    print("COORDINATOR VALIDATION SUMMARY")
    print("=" * 65)

    for result in results:
        print(result)

    successful = sum(
        result["status"] == "success"
        for result in results
    )

    print(f"\nSuccessful templates: {successful}/{len(TEMPLATES)}")


if __name__ == "__main__":
    main()

