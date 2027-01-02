from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from io import BytesIO

from app.services.reference_manager import format_reference_paragraphs
from app.services.reference_template_analyser import analyse_reference_template


def make_document():
    document = Document()
    document.add_paragraph("References")
    reference = document.add_paragraph()
    run = reference.add_run("[1] Author. Research title.")
    run.bold = True
    run.italic = True
    return document, reference, run


def test_unknown_reference_rules_leave_existing_format_unchanged():
    document, reference, run = make_document()

    report = format_reference_paragraphs(
        document,
        formatting_rules={
            "font_name": None,
            "font_size_pt": None,
            "alignment": None,
            "left_indent_inches": None,
            "first_line_indent_inches": None,
            "space_after_pt": None,
            "numbering_style": "NUMBERED",
        },
    )

    assert reference.alignment is None
    assert reference.paragraph_format.left_indent is None
    assert run.font.name is None
    assert run.font.size is None
    assert run.bold is True
    assert run.italic is True
    assert report["applied_rules"]["font_name"] is None


def test_reference_formatting_applies_only_observed_properties():
    document, reference, run = make_document()

    format_reference_paragraphs(
        document,
        formatting_rules={
            "font_name": "Arial",
            "font_size_pt": 10,
            "alignment": "JUSTIFY",
            "left_indent_inches": 0.2,
            "first_line_indent_inches": -0.2,
            "space_after_pt": 4,
        },
    )

    assert reference.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
    assert reference.paragraph_format.left_indent == Inches(0.2)
    assert reference.paragraph_format.first_line_indent == Inches(-0.2)
    assert reference.paragraph_format.space_after == Pt(4)
    assert run.font.name == "Arial"
    assert run.font.size == Pt(10)
    assert run.bold is True
    assert run.italic is True


def test_reference_template_analysis_accepts_unnumbered_publisher_style():
    document = Document()
    heading = document.add_paragraph("Reference List")
    heading.style = "Heading 1"
    for text in (
        "Adams, J. (2025). Research evidence. Journal of Studies.",
        "Baker, R. (2024). Another paper. Methods Review.",
    ):
        paragraph = document.add_paragraph(text)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        for run in paragraph.runs:
            run.font.name = "Arial"
            run.font.size = Pt(10)
    appendix = document.add_paragraph("Appendix")
    appendix.style = "Heading 1"
    document.add_paragraph("Not a reference entry")

    stream = BytesIO()
    document.save(stream)

    result = analyse_reference_template(stream.getvalue())

    assert result["success"] is True
    assert result["reference_count_analysed"] == 2
    assert result["formatting_rules"]["numbering_style"] == "AUTHOR_DATE_OR_UNNUMBERED"
    assert result["formatting_rules"]["font_name"] == "Arial"
    assert result["formatting_rules"]["font_size_pt"] == 10
