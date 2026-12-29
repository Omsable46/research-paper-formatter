
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from app.services.page_balancing_manager import analyze_page_balance
from app.services.adaptive_table_layout_manager import (
    apply_adaptive_layout_to_wide_tables,
    adjust_table_column_widths,
)
from app.services.adaptive_figure_layout_manager import (
    apply_adaptive_layout_to_figures,
)
from app.services.figure_caption_mapper import (
    map_figures_to_captions,
)
from app.services.figure_manager import inspect_images

from app.services.template_analyser_v2 import (
    classify_paragraph,
    get_alignment,
    extract_run_formatting,
)
from app.services.reference_manager import format_reference_paragraphs
from app.services.section_manager import (
    manage_sections,
    set_column_count,
)


ALIGNMENTS = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


def get_target_column_layout(page_profile):
    """
    Read the target journal's section column configuration.

    Returns the first section's column count and the main
    content column count.
    """

    sections = page_profile.get("sections", [])

    if not sections:
        return {
            "sections": [],
            "front_columns": 1,
            "main_columns": 1,
        }

    front_columns = sections[0].get("columns", 1)
    main_columns = sections[-1].get("columns", front_columns)

    front_columns = max(1, min(int(front_columns or 1), 3))
    main_columns = max(1, min(int(main_columns or 1), 3))

    return {
        "sections": sections,
        "front_columns": front_columns,
        "main_columns": main_columns,
    }


def apply_role_format(paragraph, rule):
    if not rule:
        return

    font_name = rule.get("font")
    font_size = rule.get("font_size_pt")
    alignment = rule.get("alignment")

    if alignment in ALIGNMENTS:
        paragraph.alignment = ALIGNMENTS[alignment]

    for run in paragraph.runs:
        if font_name:
            run.font.name = font_name

        if font_size:
            run.font.size = Pt(font_size)


def apply_page_format(document, page_profile):
    """
    Apply target journal page dimensions and margins.
    """

    sections = page_profile.get("sections", [])

    if not sections:
        return

    for index, section in enumerate(document.sections):
        template_section = sections[min(index, len(sections) - 1)]

        width = template_section.get("width_inches")
        height = template_section.get("height_inches")
        margins = template_section.get("margins_inches", {})

        if width:
            section.page_width = Inches(width)

        if height:
            section.page_height = Inches(height)

        if margins.get("top") is not None:
            section.top_margin = Inches(margins["top"])

        if margins.get("bottom") is not None:
            section.bottom_margin = Inches(margins["bottom"])

        if margins.get("left") is not None:
            section.left_margin = Inches(margins["left"])

        if margins.get("right") is not None:
            section.right_margin = Inches(margins["right"])


def apply_template_columns(document, template_sections):
    """
    Apply the target journal's column count to each document section.

    If the manuscript has more sections than the template,
    the final template section's layout is reused.
    """

    if not template_sections:
        return

    report = []

    for index, section in enumerate(document.sections):
        template_section = template_sections[
            min(index, len(template_sections) - 1)
        ]

        columns = int(template_section.get("columns", 1) or 1)
        columns = max(1, min(columns, 3))

        set_column_count(section._sectPr, columns)

        report.append({
            "document_section": index + 1,
            "columns_applied": columns,
        })

    return report


def format_manuscript_v2(
    manuscript_bytes: bytes,
    formatting_profile: dict,
    output_path: str,
    reference_rules: dict = None
):
    if not formatting_profile:
        raise ValueError("Formatting profile is empty.")

    document = Document(BytesIO(manuscript_bytes))

    page_profile = formatting_profile.get("page", {})

    # 1. Determine the target journal's layout.
    column_layout = get_target_column_layout(page_profile)

    front_columns = column_layout["front_columns"]
    main_columns = column_layout["main_columns"]
    template_sections = column_layout["sections"]

    # 2. Create a front-matter/main-content section split only
    #    when the template actually has this layout.
    if (
        len(template_sections) > 1
        and front_columns == 1
        and main_columns > 1
    ):
        section_report = manage_sections(
            document,
            columns=main_columns,
        )
    else:
        section_report = {
            "status": "skipped",
            "message": (
                "No automatic front-matter split required "
                "by the detected journal layout."
            ),
        }

    # 3. Apply target page dimensions and margins BEFORE
    #    calculating table and figure widths.
    apply_page_format(document, page_profile)

    # 4. Apply the journal's actual column configuration.
    column_report = apply_template_columns(
        document,
        template_sections,
    )

    # 5. Process wide tables using the target column count.
    table_layout_report = apply_adaptive_layout_to_wide_tables(
        document,
        columns=main_columns,
        spacing_inches=0.2,
    )

    print("Adaptive table layout:", table_layout_report)

    # 6. Recalculate figure positions after table section changes.
    figure_mapping_report = map_figures_to_captions(document)

    figure_mappings = figure_mapping_report.get(
        "figure_mappings",
        [],
    )

    image_reports = inspect_images(
        document,
        columns=main_columns,
        spacing_inches=0.2,
    )

    # 7. Apply figure resizing and full-width sections.
    figure_layout_report = apply_adaptive_layout_to_figures(
        document=document,
        figure_mappings=figure_mappings,
        image_reports=image_reports,
        columns=main_columns,
    )

    print("Adaptive figure layout:", figure_layout_report)

    # 8. Adjust table column widths after final page dimensions.
    table_width_report = adjust_table_column_widths(document)

    print("Table width adjustment:", table_width_report)

    # 9. Apply paragraph role formatting.
    role_rules = formatting_profile.get("role_rules", {})

    for paragraph in document.paragraphs:
        if not paragraph.text.strip():
            continue

        runs = extract_run_formatting(paragraph)

        role = classify_paragraph(
            paragraph.text,
            get_alignment(paragraph),
            runs,
        )

        rule = role_rules.get(role)

        if rule:
            apply_role_format(paragraph, rule)

    # 10. Apply reference formatting.
    reference_report = None

    if reference_rules:
        reference_report = format_reference_paragraphs(
            document,
            formatting_rules=reference_rules,
        )

    # 11. Save formatted document.
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)

    document.save(str(output))

    # 12. Analyse rendered page balance (diagnostic only).
    try:
        page_balance_report = analyze_page_balance(output)
    except Exception as exc:
        page_balance_report = {
            "status": "error",
            "message": f"Page balance analysis failed: {type(exc).__name__}",
        }

    return {
        "output_file": str(output),
        "section_management": section_report,
        "column_layout": {
            "front_matter_columns": front_columns,
            "main_content_columns": main_columns,
            "sections": column_report,
        },
        "adaptive_table_layout": table_layout_report,
        "figure_mapping": figure_mapping_report,
        "figure_layout": figure_layout_report,
        "reference_formatting": reference_report,
        "table_width_adjustment": table_width_report,
        "page_balance": page_balance_report,
    }
