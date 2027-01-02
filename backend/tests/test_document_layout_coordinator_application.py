
from docx import Document

from app.services.document_layout_coordinator import (
    coordinate_document_layout,
)


def make_table_document():
    document = Document()

    document.add_paragraph("Introduction text")
    caption = document.add_paragraph("Table 1. Experimental results")

    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Parameter"
    table.cell(0, 1).text = "Value"
    table.cell(1, 0).text = "Accuracy"
    table.cell(1, 1).text = "95%"

    document.add_paragraph("Following discussion")

    return document, caption, table


def test_coordinator_applies_full_width_table_region():
    document, caption, table = make_table_document()

    table_reports = [{
        "action": "full_width",
        "caption": "Table 1. Experimental results",
        "element": table._tbl,
        "caption_element": caption._p,
    }]

    result = coordinate_document_layout(
        document=document,
        table_reports=table_reports,
        figure_mappings=[],
        image_reports=[],
        normal_columns=2,
    )

    assert result["regions_detected"] == 1
    assert result["regions_applied"] == 1
    assert result["regions_skipped"] == 0
    assert result["applied"][0]["spacer_inserted"] is True

    # Confirm that the original table content remains intact.
    assert table.cell(0, 0).text == "Parameter"
    assert table.cell(1, 1).text == "95%"


def test_coordinator_applies_full_width_figure_region():
    document = Document()

    document.add_paragraph("Introduction")
    figure = document.add_paragraph("Figure content placeholder")
    caption = document.add_paragraph("Figure 1. System architecture")
    document.add_paragraph("Following discussion")

    elements = list(document._element.body.iterchildren())

    figure_position = elements.index(figure._p)
    caption_position = elements.index(caption._p)

    figure_mappings = [{
        "object_position": figure_position,
        "caption_position": caption_position,
        "object_count": 1,
        "caption": "Figure 1. System architecture",
    }]

    image_reports = [{
        "image_number": 1,
        "layout_recommendation": "FULL_WIDTH",
        "needs_resize": False,
    }]

    result = coordinate_document_layout(
        document=document,
        table_reports=[],
        figure_mappings=figure_mappings,
        image_reports=image_reports,
        normal_columns=2,
    )

    assert result["regions_detected"] == 1
    assert result["regions_applied"] == 1
    assert result["regions_skipped"] == 0
    assert result["applied"][0]["spacer_inserted"] is False


def test_coordinator_handles_document_without_wide_objects():
    document = Document()
    document.add_paragraph("Normal document content")

    result = coordinate_document_layout(
        document=document,
        table_reports=[],
        figure_mappings=[],
        image_reports=[],
        normal_columns=2,
    )

    assert result["regions_detected"] == 0
    assert result["regions_applied"] == 0
    assert result["regions_skipped"] == 0



import pytest
from docx.oxml.ns import qn


@pytest.mark.parametrize("normal_columns", [1, 3])
def test_coordinator_preserves_target_column_count_after_save(
    tmp_path,
    normal_columns,
):
    document, caption, table = make_table_document()

    reports = [{
        "action": "full_width",
        "caption": "Table 1. Experimental results",
        "element": table._tbl,
        "caption_element": caption._p,
    }]

    result = coordinate_document_layout(
        document=document,
        table_reports=reports,
        figure_mappings=[],
        image_reports=[],
        normal_columns=normal_columns,
    )

    assert result["regions_detected"] == 1
    assert result["regions_applied"] == 1
    assert result["regions_skipped"] == 0

    output_path = tmp_path / f"columns_{normal_columns}.docx"
    document.save(output_path)

    reopened = Document(output_path)

    section_columns = []

    for section in reopened.sections:
        cols = section._sectPr.find(qn("w:cols"))

        assert cols is not None

        section_columns.append(
            int(cols.get(qn("w:num"), "1"))
        )

    # The document must finish with its requested normal column count.
    assert section_columns[-1] == normal_columns

    # The full-width table region must use one column.
    assert 1 in section_columns

    # Preserve table content after saving and reopening.
    assert reopened.tables[0].cell(0, 0).text == "Parameter"
    assert reopened.tables[0].cell(1, 1).text == "95%"


def test_coordinator_preserves_one_column_front_matter_before_author_table():
    from docx.oxml.ns import qn

    from app.services.section_manager import set_column_count

    document = Document()

    title = document.add_paragraph("Research Paper Title")
    author_boundary = document.add_paragraph("")
    author_table = document.add_table(rows=1, cols=2)

    author_table.cell(0, 0).text = "Author One"
    author_table.cell(0, 1).text = "Author Two"

    abstract = document.add_paragraph("Abstract")
    document.add_paragraph("Abstract content")
    keywords = document.add_paragraph("Keywords")
    introduction = document.add_paragraph("Introduction")
    document.add_paragraph("Main content")

    # Create the original front-matter/main-content split.
    set_column_count(document._element.body.sectPr, 2)

    section_break = document._element.body.sectPr
    from copy import deepcopy

    front_section = deepcopy(section_break)
    set_column_count(front_section, 1)
    author_boundary._p.get_or_add_pPr().append(front_section)

    elements = list(document._element.body.iterchildren())
    table_position = elements.index(author_table._tbl)

    table_reports = [{
        "action": "full_width",
        "caption": "Author information",
        "element": author_table._tbl,
        "caption_element": author_boundary._p,
    }]

    result = coordinate_document_layout(
        document=document,
        table_reports=table_reports,
        figure_mappings=[],
        image_reports=[],
        normal_columns=2,
    )

    assert result["regions_applied"] == 1

    # The section before the author table must remain one column.
    title_section = title._p.pPr.find(qn("w:sectPr"))

    assert title_section is not None
    assert int(title_section.find(qn("w:cols")).get(qn("w:num"))) == 1

    # The author table itself must remain intact.
    assert author_table.cell(0, 0).text == "Author One"
    assert author_table.cell(0, 1).text == "Author Two"



def test_coordinator_preserves_different_column_counts_around_regions():
    from copy import deepcopy
    from docx.oxml.ns import qn

    from app.services.section_manager import set_column_count

    document = Document()

    title = document.add_paragraph("Research Paper Title")
    front_boundary = document.add_paragraph("Author information")

    table_caption = document.add_paragraph("Table 1. Results")
    table = document.add_table(rows=1, cols=2)
    table.cell(0, 0).text = "Parameter"
    table.cell(0, 1).text = "Value"

    following = document.add_paragraph("Main content")

    # Final section: two columns.
    final_section = document._element.body.sectPr
    set_column_count(final_section, 2)

    # Front-matter section: one column.
    front_section = deepcopy(final_section)
    set_column_count(front_section, 1)
    front_boundary._p.get_or_add_pPr().append(front_section)

    reports = [{
        "action": "full_width",
        "caption": "Table 1. Results",
        "element": table._tbl,
        "caption_element": table_caption._p,
    }]

    result = coordinate_document_layout(
        document=document,
        table_reports=reports,
        figure_mappings=[],
        image_reports=[],
        normal_columns=2,
    )

    assert result["regions_applied"] == 1

    # Front matter must remain one column.
    front_sect = front_boundary._p.pPr.find(qn("w:sectPr"))
    assert int(front_sect.find(qn("w:cols")).get(qn("w:num"))) == 1

    # The section after the full-width table must return to two columns.
    body_section = document._element.body.sectPr
    assert int(body_section.find(qn("w:cols")).get(qn("w:num"))) == 2

    # Content must remain intact.
    assert table.cell(0, 0).text == "Parameter"
    assert table.cell(0, 1).text == "Value"
    assert following.text == "Main content"
