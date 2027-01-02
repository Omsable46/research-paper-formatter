from io import BytesIO

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.shared import Inches, Pt

from app.services.content_integrity_validator import validate_content_integrity
from app.services.document_preservation_validator import compare_document_objects
from app.services.formatting_compliance_validator import validate_formatting_compliance
from app.services.formatting_engine_v2 import format_manuscript_v2, _apply_table_template
from app.services.manuscript_analyser import analyse_manuscript
from app.services.reference_template_analyser import analyse_reference_template
from app.services.template_intelligence import analyse_journal_template_complete
from app.services.template_manuscript_mapper import build_template_manuscript_mapping
from app.services.validation_report_builder import build_validation_report


def make_paper(title, body, reference_text):
    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.header.paragraphs[0].text = "Publisher Header" if title == "Publisher Sample Title" else "Manuscript Header"
    section.header.paragraphs[0].alignment = 1
    if title == "Publisher Sample Title":
        page_field = OxmlElement("w:fldSimple")
        page_field.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}instr", "PAGE")
        page_run = OxmlElement("w:r")
        page_text = OxmlElement("w:t")
        page_text.text = "1"
        page_run.append(page_text)
        page_field.append(page_run)
        section.footer.paragraphs[0]._p.append(page_field)

    title_paragraph = document.add_paragraph()
    title_paragraph.alignment = 1
    title_run = title_paragraph.add_run(title)
    title_run.bold = True
    title_run.font.name = "Arial"
    title_run.font.size = Pt(18)

    document.add_paragraph("Abstract")
    document.add_paragraph("Research abstract text is unchanged.")
    document.add_paragraph("Keywords: local, formatting")
    heading = document.add_paragraph("1. Introduction")
    if title == "Publisher Sample Title":
        publisher_heading = document.styles.add_style(
            "Publisher Section Label",
            WD_STYLE_TYPE.PARAGRAPH,
        )
        heading.style = publisher_heading
    else:
        heading.style = "Heading 1"
    document.add_paragraph(body)

    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Measure"
    table.cell(0, 1).text = "Value"
    table.cell(1, 0).text = "Accuracy"
    table.cell(1, 1).text = "95%"
    if title == "Publisher Sample Title":
        shading = OxmlElement("w:shd")
        shading.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fill", "DDEEFF")
        table.cell(0, 0)._tc.get_or_add_tcPr().append(shading)
        table.cell(0, 0).paragraphs[0].runs[0].font.name = "Arial"
        borders = OxmlElement("w:tblBorders")
        for edge in ("top", "bottom", "left", "right", "insideH", "insideV"):
            border = OxmlElement(f"w:{edge}")
            border.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val", "single")
            border.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}sz", "8")
            border.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}color", "112233")
            borders.append(border)
        table._tbl.tblPr.append(borders)
        table_width = table._tbl.tblPr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tblW")
        table_width.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}w", "8640")
        table_width.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}type", "dxa")
        table_layout = OxmlElement("w:tblLayout")
        table_layout.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}type", "fixed")
        table._tbl.tblPr.append(table_layout)
        margins = OxmlElement("w:tcMar")
        for edge in ("top", "start", "bottom", "end"):
            margin = OxmlElement(f"w:{edge}")
            margin.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}w", "90")
            margin.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}type", "dxa")
            margins.append(margin)
        table.cell(0, 0)._tc.get_or_add_tcPr().append(margins)
        template_widths = (1800, 6840)
        for grid_column, cell_width, width in zip(
            table._tbl.tblGrid.findall("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}gridCol"),
            table.rows[0].cells,
            template_widths,
        ):
            grid_column.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}w", str(width))
            cell_width._tc.get_or_add_tcPr().find(
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tcW"
            ).set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}w", str(width))

    equation_paragraph = document.add_paragraph()
    equation_paragraph.alignment = 1
    equation = OxmlElement("m:oMath")
    equation_run = OxmlElement("m:r")
    equation_text = OxmlElement("m:t")
    equation_text.text = "x+y=z"
    equation_run.append(equation_text)
    equation.append(equation_run)
    math_paragraph = OxmlElement("m:oMathPara")
    math_paragraph_properties = OxmlElement("m:oMathParaPr")
    math_alignment = OxmlElement("m:jc")
    math_alignment.set("{http://schemas.openxmlformats.org/officeDocument/2006/math}val", "left")
    math_paragraph_properties.append(math_alignment)
    math_paragraph.append(math_paragraph_properties)
    math_paragraph.append(equation)
    equation_paragraph._p.append(math_paragraph)

    document.add_paragraph("References")
    reference = document.add_paragraph(reference_text)
    for run in reference.runs:
        run.font.name = "Arial"
        run.font.size = Pt(10)

    stream = BytesIO()
    document.save(stream)
    return stream.getvalue()


def test_template_to_formatted_docx_validation_pipeline(tmp_path):
    template_bytes = make_paper(
        "Publisher Sample Title",
        "Publisher sample body paragraph.",
        "Sample Author (2025). Sample reference. Journal.",
    )
    manuscript_bytes = make_paper(
        "Original Research Title",
        "Original results are 95 percent accurate.",
        "Author (2025). Original reference details. Journal.",
    )
    original_path = tmp_path / "manuscript.docx"
    output_path = tmp_path / "formatted.docx"
    original_path.write_bytes(manuscript_bytes)

    template_profile = analyse_journal_template_complete(template_bytes)
    manuscript_analysis = analyse_manuscript(manuscript_bytes)
    mapping = build_template_manuscript_mapping(
        template_bytes,
        manuscript_bytes,
        include_layout=True,
    )
    reference_analysis = analyse_reference_template(template_bytes)

    formatted = format_manuscript_v2(
        manuscript_bytes=manuscript_bytes,
        formatting_profile=template_profile,
        output_path=str(output_path),
        reference_rules=reference_analysis.get("formatting_rules"),
        mapping_result=mapping,
        template_bytes=template_bytes,
    )

    assert output_path.is_file()
    assert Document(output_path).paragraphs[0].text == "Original Research Title"
    assert manuscript_analysis["statistics"]["table_count"] == 1
    assert manuscript_analysis["statistics"]["equation_count"] == 1
    formatted_document = Document(output_path)
    assert formatted_document.tables[0].cell(0, 0).text == "Measure"
    assert formatted_document.tables[0].cell(0, 0)._tc.tcPr.find(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}shd"
    ).get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fill") == "DDEEFF"
    table_xml = formatted_document.tables[0]._tbl
    table_borders = table_xml.tblPr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tblBorders")
    assert table_borders.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}top").get(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}color"
    ) == "112233"
    table_children = [child.tag.rsplit("}", 1)[-1] for child in table_xml.tblPr]
    assert table_children.index("tblBorders") < table_children.index("tblLayout")
    assert table_xml.tblPr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tblW").get(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}w"
    ) != "8640"
    template_like_margin = formatted_document.tables[0].cell(0, 0)._tc.tcPr.find(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tcMar"
    )
    assert template_like_margin is not None
    grid_widths = [int(item.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}w")) for item in table_xml.tblGrid]
    cell_widths = [int(cell._tc.tcPr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tcW").get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}w")) for cell in formatted_document.tables[0].rows[0].cells]
    assert grid_widths == cell_widths
    assert formatted_document.sections[0].page_width.inches == template_profile["page"]["sections"][0]["width_inches"]
    assert formatted_document.sections[0].header.paragraphs[0].text == "Manuscript Header"
    assert formatted["equation_formatting"]["formatted_paragraphs"] == 1
    math_para = formatted_document.paragraphs[6]._p.xpath(".//m:oMathPara")[0]
    math_alignment = math_para.find("{http://schemas.openxmlformats.org/officeDocument/2006/math}oMathParaPr").find(
        "{http://schemas.openxmlformats.org/officeDocument/2006/math}jc"
    )
    assert math_alignment.get("{http://schemas.openxmlformats.org/officeDocument/2006/math}val") == "center"
    paragraph_alignment = formatted_document.paragraphs[6]._p.pPr.find(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}jc"
    )
    assert paragraph_alignment.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val") == "center"
    assert formatted["equation_formatting"]["equation_content_xml_modified"] is False
    assert formatted["header_footer_formatting"]["page_number_fields_added"] == 1

    integrity = validate_content_integrity(str(original_path), str(output_path))
    preservation = compare_document_objects(str(original_path), str(output_path))
    compliance = validate_formatting_compliance(
        str(output_path),
        template_profile,
        mapping,
        formatted.get("aggregated_formatting_evidence"),
    )
    report = build_validation_report(
        integrity,
        preservation,
        formatted,
        template_profile,
        reference_result=reference_analysis,
        compliance_report=compliance,
        mapping_result=mapping,
    )

    assert integrity["all_content_preserved"] is True
    assert preservation["all_content_objects_preserved"] is True
    assert report["overall_status"] == "WARNING"
    assert any("equation formatting" in warning for warning in report["warnings"])
    assert any("Table content" in warning for warning in report["warnings"])


def test_table_matching_uses_structure_and_caption_when_order_differs():
    def build_document(order, colors):
        document = Document()
        definitions = {
            "A": (2, ["Cohort", "Count"]),
            "B": (3, ["Model", "Score", "Error"]),
        }
        for name in order:
            columns, headers = definitions[name]
            document.add_paragraph(f"Table {1 if name == 'A' else 2}: {name} results")
            table = document.add_table(rows=1, cols=columns)
            for column, header in enumerate(headers):
                table.cell(0, column).text = header
                shading = OxmlElement("w:shd")
                shading.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fill", colors[name])
                table.cell(0, column)._tc.get_or_add_tcPr().append(shading)
        return document

    template = build_document(["A", "B"], {"A": "FF0000", "B": "0000FF"})
    manuscript = build_document(["B", "A"], {"A": "FFFFFF", "B": "FFFFFF"})
    report = _apply_table_template(manuscript, template)

    assert [(item["manuscript_table"], item["template_table"]) for item in report["matches"]] == [(1, 2), (2, 1)]
    assert report["ambiguous_tables"] == []
    assert manuscript.tables[0].cell(0, 0)._tc.tcPr.find(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}shd"
    ).get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fill") == "0000FF"
    assert manuscript.tables[1].cell(0, 0)._tc.tcPr.find(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}shd"
    ).get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fill") == "FF0000"
    assert manuscript.tables[0].cell(0, 0).text == "Model"
    assert manuscript.tables[1].cell(0, 0).text == "Cohort"
