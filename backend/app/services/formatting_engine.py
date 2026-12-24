
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH


ALIGNMENTS = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


def apply_style_settings(style, settings):
    """Apply available formatting properties to a Word style."""

    if not settings:
        return

    font = settings.get("font")
    font_size = settings.get("font_size_pt")

    if font:
        style.font.name = font

    if font_size:
        style.font.size = Pt(font_size)

    if settings.get("bold") is not None:
        style.font.bold = settings["bold"]

    if settings.get("italic") is not None:
        style.font.italic = settings["italic"]

    paragraph_format = style.paragraph_format

    alignment = settings.get("alignment")
    if alignment in ALIGNMENTS:
        paragraph_format.alignment = ALIGNMENTS[alignment]

    if settings.get("space_before_pt") is not None:
        paragraph_format.space_before = Pt(
            settings["space_before_pt"]
        )

    if settings.get("space_after_pt") is not None:
        paragraph_format.space_after = Pt(
            settings["space_after_pt"]
        )

    if settings.get("line_spacing") is not None:
        paragraph_format.line_spacing = settings["line_spacing"]


def apply_page_settings(document, profile):
    """Apply page dimensions, margins and orientation."""

    page_data = profile.get("page", {})
    sections_data = page_data.get("sections", [])

    if not sections_data:
        return

    # Use the first section's settings as the initial page layout.
    page = sections_data[0]

    for section in document.sections:
        width = page.get("width_inches")
        height = page.get("height_inches")

        if width and height:
            section.page_width = Inches(width)
            section.page_height = Inches(height)

        margins = page.get("margins_inches", {})

        if margins.get("top") is not None:
            section.top_margin = Inches(margins["top"])

        if margins.get("bottom") is not None:
            section.bottom_margin = Inches(margins["bottom"])

        if margins.get("left") is not None:
            section.left_margin = Inches(margins["left"])

        if margins.get("right") is not None:
            section.right_margin = Inches(margins["right"])


def apply_document_styles(document, profile):
    """Apply journal typography and paragraph styles."""

    styles = profile.get("styles", {})

    # Fallback because the sample's Normal style has missing font data.
    normal_style = document.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(12)
    normal_style.paragraph_format.alignment = (
        WD_ALIGN_PARAGRAPH.JUSTIFY
    )

    # Apply detected journal styles where available.
    for style_name, settings in styles.items():
        try:
            style = document.styles[style_name]
        except KeyError:
            continue

        apply_style_settings(style, settings)

    # Apply the journal's default body font to existing runs.
    # Bold and italic properties are deliberately preserved.
    for paragraph in document.paragraphs:
        for run in paragraph.runs:
            if not run.font.name:
                run.font.name = "Times New Roman"

            if run.font.size is None:
                run.font.size = Pt(12)


def format_manuscript(
    manuscript_bytes: bytes,
    formatting_profile: dict,
    output_path: str
):
    """
    Format a DOCX manuscript using an extracted journal profile.

    Returns the output file path.
    """

    if not formatting_profile:
        raise ValueError("Journal formatting profile is empty.")

    document = Document(BytesIO(manuscript_bytes))

    apply_page_settings(document, formatting_profile)
    apply_document_styles(document, formatting_profile)

    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)

    document.save(str(output))

    return str(output)
