from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from app.services.document_layout_coordinator import (
    coordinate_document_layout,
)


def test_coordinator_preserves_existing_next_page_section_break():
    document = Document()

    document.add_paragraph("Introduction")

    existing_boundary = document.add_paragraph("Existing section boundary")
    sect_pr = OxmlElement("w:sectPr")

    section_type = OxmlElement("w:type")
    section_type.set(qn("w:val"), "nextPage")
    sect_pr.append(section_type)

    existing_boundary._p.get_or_add_pPr().append(sect_pr)

    caption = document.add_paragraph("Table 1. Results")
    table = document.add_table(rows=1, cols=2)
    table.cell(0, 0).text = "Metric"
    table.cell(0, 1).text = "Value"

    document.add_paragraph("Conclusion")

    reports = [{
        "action": "full_width",
        "caption": "Table 1. Results",
        "element": table._tbl,
        "caption_element": caption._p,
    }]

    coordinate_document_layout(
        document,
        reports,
        [],
        [],
        normal_columns=2,
    )

    existing_type = existing_boundary._p.pPr.find(
        qn("w:sectPr")
    ).find(qn("w:type"))

    assert existing_type.get(qn("w:val")) == "nextPage"


def test_coordinator_preserves_next_page_break_after_full_width_table(
    tmp_path,
):
    document = Document()

    document.add_paragraph("Introduction")

    caption = document.add_paragraph("Table 1. Results")
    table = document.add_table(rows=1, cols=2)
    table.cell(0, 0).text = "Metric"
    table.cell(0, 1).text = "Value"

    following = document.add_paragraph("Next section content")

    # Existing publisher section break immediately after the table.
    sect_pr = OxmlElement("w:sectPr")
    section_type = OxmlElement("w:type")
    section_type.set(qn("w:val"), "nextPage")
    sect_pr.append(section_type)
    following._p.get_or_add_pPr().append(sect_pr)

    document.add_paragraph("Final content")

    reports = [{
        "action": "full_width",
        "caption": "Table 1. Results",
        "element": table._tbl,
        "caption_element": caption._p,
    }]

    result = coordinate_document_layout(
        document,
        reports,
        [],
        [],
        normal_columns=2,
    )

    assert result["regions_applied"] == 1
    assert result["regions_skipped"] == 0

    output_path = tmp_path / "existing_after_table.docx"
    document.save(output_path)

    reopened = Document(output_path)

    following_paragraph = next(
        p for p in reopened.paragraphs
        if p.text == "Next section content"
    )

    existing_sect_pr = following_paragraph._p.pPr.find(
        qn("w:sectPr")
    )

    assert existing_sect_pr is not None

    existing_type = existing_sect_pr.find(qn("w:type"))

    assert existing_type is not None
    assert existing_type.get(qn("w:val")) == "nextPage"

    assert reopened.tables[0].cell(0, 0).text == "Metric"
