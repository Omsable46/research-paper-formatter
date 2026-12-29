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


def test_formatting_evidence_reports_direct_run_formatting():
    profile = analyse_template_intelligence(make_docx())

    evidence = profile["formatting_evidence"]
    title = next(
        item for item in evidence["paragraphs"]
        if "Sample Research Title" in item["text"]
    )
    run = title["runs"][0]

    assert run["properties"]["font_name"]["value"] == "Arial"
    assert run["properties"]["font_name"]["source"] == "direct_formatting"

    assert run["properties"]["font_size_pt"]["value"] == pytest.approx(18.0)
    assert run["properties"]["font_size_pt"]["source"] == "direct_formatting"

    assert run["properties"]["bold"]["value"] is True
    assert run["properties"]["bold"]["source"] == "direct_formatting"


def test_formatting_evidence_resolves_based_on_style():
    document = Document()

    base_style = document.styles.add_style(
        "ResearchBase",
        1,  # WD_STYLE_TYPE.PARAGRAPH
    )
    base_style.font.name = "Cambria"
    base_style.font.size = Pt(11)

    child_style = document.styles.add_style(
        "ResearchBody",
        1,
    )
    child_style.base_style = base_style

    paragraph = document.add_paragraph("Inherited formatting.")
    paragraph.style = child_style

    stream = BytesIO()
    document.save(stream)

    profile = analyse_template_intelligence(stream.getvalue())

    evidence = profile["formatting_evidence"]
    item = next(
        p for p in evidence["paragraphs"]
        if "Inherited formatting." in p["text"]
    )

    run = item["runs"][0]

    assert run["properties"]["font_name"]["value"] == "Cambria"
    assert run["properties"]["font_name"]["source"] == "based_on_style"

    assert run["properties"]["font_size_pt"]["value"] == pytest.approx(11.0)
    assert run["properties"]["font_size_pt"]["source"] == "based_on_style"


def test_formatting_evidence_does_not_invent_missing_values():
    document = Document()
    paragraph = document.add_paragraph("Unknown formatting.")

    stream = BytesIO()
    document.save(stream)

    profile = analyse_template_intelligence(stream.getvalue())

    evidence = profile["formatting_evidence"]
    item = next(
        p for p in evidence["paragraphs"]
        if "Unknown formatting." in p["text"]
    )

    run = item["runs"][0]

    font_name = run["properties"]["font_name"]

    assert font_name["value"] is None
    assert font_name["status"] == "unknown"
    assert font_name["source"] is None



def test_formatting_evidence_resolves_character_style():
    document = Document()

    character_style = document.styles.add_style(
        "ResearchEmphasis",
        2,  # WD_STYLE_TYPE.CHARACTER
    )
    character_style.font.name = "Georgia"
    character_style.font.size = Pt(12)

    paragraph = document.add_paragraph()
    run = paragraph.add_run("Styled text.")
    run.style = character_style

    stream = BytesIO()
    document.save(stream)

    profile = analyse_template_intelligence(stream.getvalue())

    evidence = profile["formatting_evidence"]
    item = next(
        p for p in evidence["paragraphs"]
        if "Styled text." in p["text"]
    )
    result = item["runs"][0]["properties"]

    assert result["font_name"]["value"] == "Georgia"
    assert result["font_name"]["source"] == "character_style"


def test_direct_false_overrides_inherited_bold():
    document = Document()

    style = document.styles.add_style("BoldBase", 1)
    style.font.bold = True

    paragraph = document.add_paragraph()
    paragraph.style = style

    run = paragraph.add_run("Not bold.")
    run.bold = False

    stream = BytesIO()
    document.save(stream)

    profile = analyse_template_intelligence(stream.getvalue())

    evidence = profile["formatting_evidence"]
    item = next(
        p for p in evidence["paragraphs"]
        if "Not bold." in p["text"]
    )
    bold = item["runs"][0]["properties"]["bold"]

    assert bold["value"] is False
    assert bold["source"] == "direct_formatting"



def test_formatting_evidence_resolves_document_defaults():
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    document = Document()
    styles_root = document.styles.element

    doc_defaults = styles_root.find(qn("w:docDefaults"))

    if doc_defaults is None:
        doc_defaults = OxmlElement("w:docDefaults")
        styles_root.insert(0, doc_defaults)

    rpr_default = doc_defaults.find(qn("w:rPrDefault"))

    if rpr_default is None:
        rpr_default = OxmlElement("w:rPrDefault")
        doc_defaults.append(rpr_default)

    rpr = rpr_default.find(qn("w:rPr"))

    if rpr is None:
        rpr = OxmlElement("w:rPr")
        rpr_default.append(rpr)

    # Replace existing font and size declarations.
    for tag in ("w:rFonts", "w:sz"):
        existing = rpr.find(qn(tag))
        if existing is not None:
            rpr.remove(existing)

    fonts = OxmlElement("w:rFonts")
    fonts.set(qn("w:ascii"), "Garamond")
    fonts.set(qn("w:hAnsi"), "Garamond")

    size = OxmlElement("w:sz")
    size.set(qn("w:val"), "22")

    rpr.append(fonts)
    rpr.append(size)

    document.add_paragraph("Default formatted text.")

    stream = BytesIO()
    document.save(stream)

    profile = analyse_template_intelligence(stream.getvalue())

    evidence = profile["formatting_evidence"]
    item = next(
        p for p in evidence["paragraphs"]
        if "Default formatted text." in p["text"]
    )

    result = item["runs"][0]["properties"]

    assert result["font_name"]["value"] == "Garamond"
    assert result["font_name"]["source"] == "document_default"

    assert result["font_size_pt"]["value"] == pytest.approx(11.0)
    assert result["font_size_pt"]["source"] == "document_default"


def test_formatting_evidence_reports_direct_paragraph_properties():
    document = Document()

    paragraph = document.add_paragraph("Direct paragraph formatting.")
    paragraph.alignment = 1  # CENTER
    paragraph.paragraph_format.space_before = Pt(6)
    paragraph.paragraph_format.space_after = Pt(12)
    paragraph.paragraph_format.left_indent = Inches(0.5)

    stream = BytesIO()
    document.save(stream)

    profile = analyse_template_intelligence(stream.getvalue())

    evidence = profile["formatting_evidence"]
    item = next(
        p for p in evidence["paragraphs"]
        if "Direct paragraph formatting." in p["text"]
    )

    properties = item["properties"]

    assert properties["alignment"]["value"] == "center"
    assert properties["alignment"]["source"] == "direct_formatting"

    assert properties["space_before_pt"]["value"] == pytest.approx(6.0)
    assert properties["space_before_pt"]["source"] == "direct_formatting"

    assert properties["space_after_pt"]["value"] == pytest.approx(12.0)
    assert properties["space_after_pt"]["source"] == "direct_formatting"

    assert properties["left_indent_pt"]["value"] == pytest.approx(36.0)
    assert properties["left_indent_pt"]["source"] == "direct_formatting"


def test_formatting_evidence_does_not_invent_paragraph_properties():
    document = Document()
    document.add_paragraph("Unknown paragraph properties.")

    stream = BytesIO()
    document.save(stream)

    profile = analyse_template_intelligence(stream.getvalue())

    evidence = profile["formatting_evidence"]
    item = next(
        p for p in evidence["paragraphs"]
        if "Unknown paragraph properties." in p["text"]
    )

    alignment = item["properties"]["alignment"]

    assert alignment["value"] is None
    assert alignment["status"] == "unknown"
    assert alignment["source"] is None
