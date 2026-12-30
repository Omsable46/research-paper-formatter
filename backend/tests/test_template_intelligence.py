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


def test_paragraph_formatting_resolves_based_on_style():
    document = Document()

    base_style = document.styles.add_style(
        "ResearchParagraphBase",
        1,  # WD_STYLE_TYPE.PARAGRAPH
    )
    base_style.paragraph_format.alignment = 1  # CENTER
    base_style.paragraph_format.space_after = Pt(8)

    child_style = document.styles.add_style(
        "ResearchParagraphBody",
        1,
    )
    child_style.base_style = base_style

    paragraph = document.add_paragraph(
        "Inherited paragraph formatting."
    )
    paragraph.style = child_style

    stream = BytesIO()
    document.save(stream)

    profile = analyse_template_intelligence(stream.getvalue())

    item = next(
        p for p in profile["formatting_evidence"]["paragraphs"]
        if "Inherited paragraph formatting." in p["text"]
    )

    properties = item["properties"]

    assert properties["alignment"]["value"] == "center"
    assert properties["alignment"]["source"] == "based_on_style"

    assert properties["space_after_pt"]["value"] == pytest.approx(8.0)
    assert properties["space_after_pt"]["source"] == "based_on_style"

def test_direct_paragraph_formatting_overrides_inherited_style():
    document = Document()

    base_style = document.styles.add_style(
        "ParagraphAlignmentBase",
        1,
    )
    base_style.paragraph_format.alignment = 1  # CENTER
    base_style.paragraph_format.space_after = Pt(8)

    child_style = document.styles.add_style(
        "ParagraphAlignmentChild",
        1,
    )
    child_style.base_style = base_style

    paragraph = document.add_paragraph(
        "Direct formatting override."
    )
    paragraph.style = child_style
    paragraph.alignment = 2  # RIGHT

    stream = BytesIO()
    document.save(stream)

    profile = analyse_template_intelligence(stream.getvalue())

    item = next(
        p for p in profile["formatting_evidence"]["paragraphs"]
        if "Direct formatting override." in p["text"]
    )

    properties = item["properties"]

    assert properties["alignment"]["value"] == "right"
    assert properties["alignment"]["source"] == "direct_formatting"

    assert properties["space_after_pt"]["value"] == pytest.approx(8.0)
    assert properties["space_after_pt"]["source"] == "based_on_style"


def test_explicit_false_in_child_style_overrides_inherited_bold():
    document = Document()

    base_style = document.styles.add_style(
        "BoldParagraphBase",
        1,
    )
    base_style.font.bold = True

    child_style = document.styles.add_style(
        "BoldParagraphChild",
        1,
    )
    child_style.base_style = base_style
    child_style.font.bold = False

    paragraph = document.add_paragraph("Explicitly not bold.")
    paragraph.style = child_style

    stream = BytesIO()
    document.save(stream)

    profile = analyse_template_intelligence(stream.getvalue())

    item = next(
        p for p in profile["formatting_evidence"]["paragraphs"]
        if "Explicitly not bold." in p["text"]
    )

    bold = item["runs"][0]["properties"]["bold"]

    assert bold["value"] is False
    assert bold["source"] == "paragraph_style"


def test_formatting_evidence_includes_table_cell_paragraphs():
    document = Document()

    table = document.add_table(rows=1, cols=2)

    first_cell = table.cell(0, 0)
    paragraph = first_cell.paragraphs[0]
    paragraph.add_run("Table heading").bold = True

    second_cell = table.cell(0, 1)
    second_cell.text = "Table content"

    stream = BytesIO()
    document.save(stream)

    profile = analyse_template_intelligence(stream.getvalue())

    evidence = profile["formatting_evidence"]["paragraphs"]

    heading = next(
        item for item in evidence
        if item["text"] == "Table heading"
    )

    content = next(
        item for item in evidence
        if item["text"] == "Table content"
    )

    assert heading["location"]["container"] == "table"
    assert heading["location"]["table"] == 0
    assert heading["location"]["row"] == 0
    assert heading["location"]["column"] == 0

    assert heading["runs"][0]["properties"]["bold"]["value"] is True
    assert heading["runs"][0]["properties"]["bold"]["source"] == "direct_formatting"

    assert content["location"]["column"] == 1

def test_formatting_evidence_includes_nested_table_paragraphs():
    document = Document()

    outer_table = document.add_table(rows=1, cols=1)
    outer_cell = outer_table.cell(0, 0)

    outer_cell.paragraphs[0].add_run("Outer table content")

    nested_table = outer_cell.add_table(rows=1, cols=1)
    nested_cell = nested_table.cell(0, 0)

    nested_paragraph = nested_cell.paragraphs[0]
    nested_run = nested_paragraph.add_run("Nested table content")
    nested_run.italic = True

    stream = BytesIO()
    document.save(stream)

    profile = analyse_template_intelligence(stream.getvalue())

    evidence = profile["formatting_evidence"]["paragraphs"]

    nested = next(
        item for item in evidence
        if item["text"] == "Nested table content"
    )

    assert nested["location"]["container"] == "table"
    assert nested["location"]["table"] == 0
    assert nested["location"]["nested_table"] == 0

    assert nested["runs"][0]["properties"]["italic"]["value"] is True
    assert nested["runs"][0]["properties"]["italic"]["source"] == "direct_formatting"


def test_formatting_evidence_does_not_duplicate_merged_cells():
    document = Document()

    table = document.add_table(rows=2, cols=2)

    merged_cell = table.cell(0, 0).merge(table.cell(0, 1))
    merged_cell.text = "Merged heading"

    table.cell(1, 0).text = "First column"
    table.cell(1, 1).text = "Second column"

    stream = BytesIO()
    document.save(stream)

    profile = analyse_template_intelligence(stream.getvalue())

    evidence = profile["formatting_evidence"]["paragraphs"]

    merged_entries = [
        item for item in evidence
        if item["text"] == "Merged heading"
    ]

    assert len(merged_entries) == 1
    assert merged_entries[0]["location"]["container"] == "table"

def test_single_column_geometry():
    from app.services.template_analyser_v2 import get_column_geometry

    document = Document()
    result = get_column_geometry(document.sections[0])

    assert result["columns"] == 1
    assert result["column_spacing_inches"] is None
    assert result["column_widths_inches"] is None
    assert result["column_geometry_source"] == "default_single_column"


def test_two_column_geometry_with_explicit_spacing():
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from app.services.template_analyser_v2 import get_column_geometry

    document = Document()
    section = document.sections[0]

    cols = section._sectPr.xpath("./w:cols")[0]
    cols.set(qn("w:num"), "2")
    cols.set(qn("w:space"), "720")

    result = get_column_geometry(section)

    assert result["columns"] == 2
    assert result["column_spacing_inches"] == pytest.approx(0.5)
    assert result["column_widths_inches"] is None
    assert result["column_geometry_source"] == "explicit_ooxml"


def test_two_column_geometry_with_unequal_widths():
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from app.services.template_analyser_v2 import get_column_geometry

    document = Document()
    section = document.sections[0]

    cols = section._sectPr.xpath("./w:cols")[0]
    cols.set(qn("w:num"), "2")
    cols.set(qn("w:space"), "360")

    first_column = OxmlElement("w:col")
    first_column.set(qn("w:w"), "3600")
    first_column.set(qn("w:space"), "360")

    second_column = OxmlElement("w:col")
    second_column.set(qn("w:w"), "7200")

    cols.append(first_column)
    cols.append(second_column)
    section._sectPr.append(cols)

    result = get_column_geometry(section)

    assert result["columns"] == 2
    assert result["column_spacing_inches"] == pytest.approx(0.25)
    assert result["column_widths_inches"] == [
        pytest.approx(2.5),
        pytest.approx(5.0),
    ]
    assert result["column_geometry_source"] == "explicit_ooxml"


def test_unequal_column_geometry_uses_narrowest_column():
    from app.services.layout_geometry import resolve_layout_geometry

    geometry = resolve_layout_geometry(
        section=None,
        target_geometry={
            "width_inches": 8.5,
            "height_inches": 11.0,
            "margins_inches": {
                "left": 0.5,
                "right": 0.5,
                "top": 0.5,
                "bottom": 0.5,
            },
            "columns": 2,
            "column_spacing_inches": 0.2,
            "column_widths_inches": [2.5, 4.8],
        },
    )

    assert geometry["column_widths"] == [2.5, 4.8]
    assert geometry["single_column_width"] == 2.5
    assert geometry["columns"] == 2