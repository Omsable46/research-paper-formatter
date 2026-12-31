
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
