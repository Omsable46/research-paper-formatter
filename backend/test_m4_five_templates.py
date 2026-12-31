
from pathlib import Path
from zipfile import ZipFile
from docx import Document

from app.services.template_manuscript_mapper import (
    build_template_manuscript_mapping,
)
from app.services.formatting_engine_v2 import (
    format_manuscript_v2,
)


BASE = Path(__file__).resolve().parent

MANUSCRIPT_PATH = (
    BASE.parent
    / "storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

TEMPLATE_DIR = BASE / "tests/fixtures/templates"
OUTPUT_DIR = BASE.parent / "storage/outputs/m4_validation"

TEMPLATES = [
    "aetic.docx",
    "ecti_cit.docx",
    "ijimai.docx",
    "ijirt.docx",
    "tcsst.docx",
]


def document_content(document):
    paragraphs = [
        paragraph.text.strip()
        for paragraph in document.paragraphs
        if paragraph.text.strip()
    ]

    tables = []

    for table in document.tables:
        for row in table.rows:
            tables.append([
                cell.text for cell in row.cells
            ])

    return paragraphs, tables


def count_media(path):
    with ZipFile(path) as archive:
        return len([
            name for name in archive.namelist()
            if name.startswith("word/media/")
        ])


def main():
    manuscript_bytes = MANUSCRIPT_PATH.read_bytes()
    original_document = Document(MANUSCRIPT_PATH)

    original_paragraphs, original_tables = (
        document_content(original_document)
    )
    original_media = count_media(MANUSCRIPT_PATH)

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    print("Original paragraphs:", len(original_paragraphs))
    print("Original tables:", len(original_tables))
    print("Original media files:", original_media)

    results = []

    for template_name in TEMPLATES:
        print("\n" + "=" * 60)
        print("TESTING:", template_name)
        print("=" * 60)

        template_path = TEMPLATE_DIR / template_name
        output_path = OUTPUT_DIR / (
            template_path.stem + "_formatted.docx"
        )

        try:
            mapping = build_template_manuscript_mapping(
                template_path.read_bytes(),
                manuscript_bytes,
                include_layout=True,
            )

            if mapping.get("status") != "success":
                raise RuntimeError(
                    f"Mapping failed: {mapping.get('warnings')}"
                )

            formatting_profile = mapping["template_analysis"]

            report = format_manuscript_v2(
                manuscript_bytes=manuscript_bytes,
                formatting_profile=formatting_profile,
                output_path=str(output_path),
                mapping_result=mapping,
            )

            formatted_document = Document(output_path)

            formatted_paragraphs, formatted_tables = (
                document_content(formatted_document)
            )

            formatted_media = count_media(output_path)

            text_preserved = (
                original_paragraphs == formatted_paragraphs
                and original_tables == formatted_tables
            )

            media_preserved = original_media == formatted_media

            paragraph_report = report.get(
                "paragraph_formatting", {}
            )

            print("Output:", output_path)
            print("Text and table content preserved:", text_preserved)
            print("Media files preserved:", media_preserved)
            print(
                "Matched paragraphs:",
                paragraph_report.get("matched", 0),
            )
            print(
                "Unmatched paragraphs:",
                paragraph_report.get("unmatched", 0),
            )
            print(
                "Aggregated properties applied:",
                paragraph_report.get(
                    "aggregated_properties_applied", 0
                ),
            )

            results.append({
                "template": template_name,
                "status": "success",
                "text_preserved": text_preserved,
                "media_preserved": media_preserved,
                "output": str(output_path),
            })

        except Exception as exc:
            print("FAILED:", type(exc).__name__, str(exc))

            results.append({
                "template": template_name,
                "status": "failed",
                "error": str(exc),
            })

    print("\n" + "=" * 60)
    print("FINAL M4 VALIDATION SUMMARY")
    print("=" * 60)

    for item in results:
        print(item)

    successful = sum(
        item["status"] == "success"
        for item in results
    )

    print(f"\nSuccessful templates: {successful}/{len(TEMPLATES)}")


if __name__ == "__main__":
    main()

