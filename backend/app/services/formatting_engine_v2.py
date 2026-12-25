
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from app.services.adaptive_table_layout_manager import (
    apply_adaptive_layout_to_wide_tables,
)

from app.services.template_analyser_v2 import (
    classify_paragraph,
    get_alignment,
    extract_run_formatting,
)

from app.services.reference_manager import (
    format_reference_paragraphs,
)

from app.services.section_manager import manage_sections


ALIGNMENTS = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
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
    sections = page_profile.get("sections", [])

    if not sections:
        return

    for index, section in enumerate(document.sections):
        template_section = sections[
            min(index, len(sections) - 1)
        ]

        section.page_width = Inches(
            template_section["width_inches"]
        )
        section.page_height = Inches(
            template_section["height_inches"]
        )

        margins = template_section["margins_inches"]

        section.top_margin = Inches(margins["top"])
        section.bottom_margin = Inches(margins["bottom"])
        section.left_margin = Inches(margins["left"])
        section.right_margin = Inches(margins["right"])


def format_manuscript_v2(
    manuscript_bytes: bytes,
    formatting_profile: dict,
    output_path: str,
    reference_rules: dict = None
):
    """
    Format a manuscript using extracted journal rules.

    Processing order:
    1. Create the front-matter and main-content sections.
    2. Apply journal page settings.
    3. Apply paragraph role formatting.
    4. Apply reference-specific formatting.
    5. Save the formatted manuscript.
    """

    if not formatting_profile:
        raise ValueError("Formatting profile is empty.")

    document = Document(BytesIO(manuscript_bytes))

    # 1. Create one-column front matter and
    # two-column main content.
    section_report = manage_sections(
        document,
        columns=2
    )

        # Automatically move oversized tables into full-width sections.
    table_layout_report = apply_adaptive_layout_to_wide_tables(
        document,
        columns=2,
        spacing_inches=0.2,
    )

    print("Adaptive table layout:", table_layout_report)
    # 2. Apply journal page dimensions and margins
    # after section creation so both sections receive them.
    apply_page_format(
        document,
        formatting_profile.get("page", {})
    )

    # 3. Apply general paragraph role formatting.
    role_rules = formatting_profile.get("role_rules", {})

    for paragraph in document.paragraphs:

        if not paragraph.text.strip():
            continue

        runs = extract_run_formatting(paragraph)

        role = classify_paragraph(
            paragraph.text,
            get_alignment(paragraph),
            runs
        )

        rule = role_rules.get(role)

        if rule:
            apply_role_format(paragraph, rule)

    # 4. Apply journal-specific reference formatting.
    reference_report = None

    if reference_rules:
        reference_report = format_reference_paragraphs(
            document,
            formatting_rules=reference_rules
        )

    # 5. Save the final formatted document.
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)

    document.save(str(output))

    return {
        "output_file": str(output),
        "section_management": section_report,
        "adaptive_table_layout": table_layout_report,
        "reference_formatting": reference_report
    }
