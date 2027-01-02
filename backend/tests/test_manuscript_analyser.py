from io import BytesIO

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from app.services.manuscript_analyser import analyse_manuscript


def make_document_bytes():
    document = Document()
    title = document.add_paragraph("Research Paper Title")
    title.alignment = 1
    document.add_paragraph("First Author")
    document.add_paragraph("Department of Research University")
    document.add_paragraph("Abstract")
    document.add_paragraph("Abstract content.")
    document.add_paragraph("Keywords: local, formatting")
    document.add_paragraph("1. Introduction")
    document.add_paragraph("Main research text.")
    document.add_paragraph("Acknowledgements")
    document.add_paragraph("Appendix")
    document.add_paragraph("Figure 1: Sample figure")

    outer = document.add_table(rows=1, cols=1)
    outer.cell(0, 0).text = "Outer result"
    outer.cell(0, 0).add_table(rows=1, cols=1).cell(0, 0).text = "Nested result"

    equation_paragraph = document.add_paragraph()
    equation = OxmlElement("m:oMath")
    equation_run = OxmlElement("m:r")
    equation_text = OxmlElement("m:t")
    equation_text.text = "x+y=z"
    equation_run.append(equation_text)
    equation.append(equation_run)
    equation_paragraph._p.append(equation)

    document.sections[0].header.paragraphs[0].text = "Journal header"
    footer_run = document.sections[0].footer.paragraphs[0].add_run()
    page_field = OxmlElement("w:fldSimple")
    page_field.set(qn("w:instr"), "PAGE")
    footer_run._r.append(page_field)

    stream = BytesIO()
    document.save(stream)
    return stream.getvalue()


def test_manuscript_analysis_inventories_research_elements():
    result = analyse_manuscript(make_document_bytes())

    assert result["title"] == "Research Paper Title"
    assert result["statistics"]["table_count"] == 2
    assert result["statistics"]["equation_count"] == 1
    assert result["statistics"]["caption_count"] == 1
    assert result["statistics"]["author_information_candidate_count"] >= 1
    assert result["statistics"]["word_count"] > 25
    assert result["document_elements"]["text_inventory"][
        "includes_tables_text_boxes_and_equations"
    ] is True
    assert result["document_elements"]["headers_footers_by_section"][0][
        "header"
    ] == ["Journal header"]
    assert result["document_elements"]["page_number_fields"][0][
        "instruction"
    ] == "PAGE"


def test_manuscript_analysis_recognizes_appendices_and_acknowledgements():
    result = analyse_manuscript(make_document_bytes())
    section_types = {
        section["section_type"] for section in result["sections"]
    }

    assert "appendix" in section_types
    assert "acknowledgements" in section_types
