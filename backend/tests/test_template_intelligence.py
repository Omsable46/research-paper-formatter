from io import BytesIO

import pytest
from docx import Document
from docx.shared import Inches, Pt, RGBColor

from app.services.template_intelligence import (
    analyse_template_intelligence,
    analyse_journal_template_complete,
)


def make_docx():
    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.8)
    section.header.paragraphs[0].text = "Journal Header"
    section.footer.paragraphs[0].text = "Page Footer"

    title = document.add_paragraph()
    run = title.add_run("Sample Research Title")
    run.bold = True
    run.font.name = "Arial"
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(12, 34, 56)

    body = document.add_paragraph("Body paragraph for inspection.")
    body.paragraph_format.space_after = Pt(8)

    table = document.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    table.cell(0, 0).text = "Heading A"
    table.cell(0, 1).text = "Heading B"

    stream = BytesIO()
    document.save(stream)
    return stream.getvalue()


def test_extracts_content_styles_sections_and_header_footer():
    profile = analyse_template_intelligence(make_docx())

    assert profile["schema_version"] == "1.0.0"
    assert profile["summary"]["body_paragraph_count"] >= 2
    assert profile["summary"]["body_table_count"] == 1
    assert profile["sections"][0]["margins_inches"]["top"] == pytest.approx(0.8, abs=0.01)
    assert profile["headers_footers"][0]["default_header"]["paragraphs"][0]["text"] == "Journal Header"
    assert profile["headers_footers"][0]["default_footer"]["paragraphs"][0]["text"] == "Page Footer"
    assert profile["tables"][0]["rows"] == 1
    assert profile["tables"][0]["columns"] == 2


def test_extracts_run_font_size_and_explicit_color():
    profile = analyse_template_intelligence(make_docx())
    paragraphs = profile["document_content"]["paragraphs"]
    title = next(p for p in paragraphs if "Sample Research Title" in p["text"])
    run = title["runs"][0]

    assert run["font"] == "Arial"
    assert run["font_size_pt"] == pytest.approx(18.0)
    assert run["bold"] is True
    assert run["color"]["rgb"] == "0C2238"


def test_compatibility_wrapper_preserves_v2_fields():
    profile = analyse_journal_template_complete(make_docx())

    assert "paragraph_profiles" in profile
    assert "role_rules" in profile
    assert "deep_inspection" in profile
    assert profile["deep_inspection"]["summary"]["body_table_count"] == 1


def test_rejects_non_docx_bytes():
    with pytest.raises(ValueError, match="valid DOCX"):
        analyse_template_intelligence(b"not a docx")



def test_extracts_page_field_from_footer():
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    document = Document()
    footer = document.sections[0].footer
    run = footer.paragraphs[0].add_run()

    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")

    instruction = OxmlElement("w:instrText")
    instruction.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instruction.text = " PAGE \\* MERGEFORMAT "

    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")

    text = OxmlElement("w:t")
    text.text = "1"

    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")

    for element in (begin, instruction, separate, text, end):
        run._r.append(element)

    stream = BytesIO()
    document.save(stream)

    profile = analyse_template_intelligence(stream.getvalue())

    fields = profile["page_number_fields"]

    assert any(
        field["field_type"] == "PAGE"
        and field["part"] == "word/footer1.xml"
        and field["field_kind"] == "complex"
        for field in fields
    )


def test_compatibility_wrapper_exposes_footer_page_fields():
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    document = Document()
    run = document.sections[0].footer.paragraphs[0].add_run()

    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "NUMPAGES")
    run._r.append(field)

    stream = BytesIO()
    document.save(stream)

    profile = analyse_journal_template_complete(stream.getvalue())

    assert any(
        item["field_type"] == "NUMPAGES"
        and item["field_kind"] == "simple"
        for item in profile["page_number_fields"]
    )


from pathlib import Path


FIXTURE_DIR = Path(__file__).parent / "fixtures" / "templates"


def test_ecti_template_detects_legacy_vml_picture():
    from app.services.template_intelligence import analyse_template_intelligence

    result = analyse_template_intelligence(
        (FIXTURE_DIR / "ecti_cit.docx").read_bytes()
    )

    assert result["object_summary"]["legacy_vml_count"] >= 1
    assert any(
        item["object_type"] == "LEGACY_VML_PICTURE"
        for item in result["visual_objects"]
    )


def test_ijimai_detects_text_boxes_and_compatibility_groups():
    from app.services.template_intelligence import analyse_template_intelligence

    result = analyse_template_intelligence(
        (FIXTURE_DIR / "ijimai.docx").read_bytes()
    )

    objects = result["visual_objects"]

    assert len(objects) == 9

    groups = {
        item["compatibility_group"]
        for item in objects
        if item.get("compatibility_group")
    }

    assert len(groups) == 3

    flagged = [
        item for item in objects
        if item.get("possible_compatibility_duplicate")
    ]

    assert len(flagged) == 6


def test_ijimai_detects_native_equation():
    from app.services.template_intelligence import analyse_template_intelligence

    result = analyse_template_intelligence(
        (FIXTURE_DIR / "ijimai.docx").read_bytes()
    )

    assert result["summary"]["equation_count"] >= 1


def test_tcsst_detects_native_equation():
    from app.services.template_intelligence import analyse_template_intelligence

    result = analyse_template_intelligence(
        (FIXTURE_DIR / "tcsst.docx").read_bytes()
    )

    assert result["summary"]["equation_count"] >= 1