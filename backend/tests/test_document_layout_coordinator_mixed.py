
from docx import Document

from app.services.document_layout_coordinator import (
    coordinate_document_layout,
)


def test_multiple_table_regions_are_applied_in_reverse_order():
    document = Document()

    document.add_paragraph("Introduction")

    caption1 = document.add_paragraph("Table 1. First results")
    table1 = document.add_table(rows=1, cols=2)
    table1.cell(0, 0).text = "A"
    table1.cell(0, 1).text = "B"

    document.add_paragraph("Discussion between tables")

    caption2 = document.add_paragraph("Table 2. Second results")
    table2 = document.add_table(rows=1, cols=2)
    table2.cell(0, 0).text = "C"
    table2.cell(0, 1).text = "D"

    document.add_paragraph("Conclusion")

    reports = [
        {
            "action": "full_width",
            "caption": "Table 1. First results",
            "element": table1._tbl,
            "caption_element": caption1._p,
        },
        {
            "action": "full_width",
            "caption": "Table 2. Second results",
            "element": table2._tbl,
            "caption_element": caption2._p,
        },
    ]

    result = coordinate_document_layout(
        document,
        reports,
        [],
        [],
        normal_columns=2,
    )

    assert result["regions_detected"] == 2
    assert result["regions_applied"] == 2
    assert result["regions_skipped"] == 0

    assert table1.cell(0, 0).text == "A"
    assert table2.cell(0, 1).text == "D"


def test_mixed_table_and_figure_regions_are_merged():
    document = Document()

    document.add_paragraph("Introduction")

    table_caption = document.add_paragraph("Table 1. Results")
    table = document.add_table(rows=1, cols=2)
    table.cell(0, 0).text = "Accuracy"
    table.cell(0, 1).text = "95%"

    figure = document.add_paragraph("Figure content placeholder")
    figure_caption = document.add_paragraph("Figure 1. Architecture")

    document.add_paragraph("Conclusion")

    elements = list(document._element.body.iterchildren())

    figure_position = elements.index(figure._p)
    caption_position = elements.index(figure_caption._p)

    table_reports = [{
        "action": "full_width",
        "caption": "Table 1. Results",
        "element": table._tbl,
        "caption_element": table_caption._p,
    }]

    figure_mappings = [{
        "object_position": figure_position,
        "caption_position": caption_position,
        "object_count": 1,
        "caption": "Figure 1. Architecture",
    }]

    image_reports = [{
        "image_number": 1,
        "layout_recommendation": "FULL_WIDTH",
        "needs_resize": False,
    }]

    result = coordinate_document_layout(
        document,
        table_reports,
        figure_mappings,
        image_reports,
        normal_columns=2,
    )

    # Adjacent table and figure should become one continuous region.
    assert result["regions_detected"] == 1
    assert result["regions_applied"] == 1
    assert result["regions_skipped"] == 0

    # The figure is the final object, so no table spacer is required.
    assert result["applied"][0]["spacer_inserted"] is False


def test_coordinator_document_survives_save_and_reopen(tmp_path):
    document = Document()

    document.add_paragraph("Research introduction")

    caption = document.add_paragraph("Table 1. Results")
    table = document.add_table(rows=2, cols=2)

    table.cell(0, 0).text = "Metric"
    table.cell(0, 1).text = "Value"
    table.cell(1, 0).text = "Accuracy"
    table.cell(1, 1).text = "98%"

    document.add_paragraph("Research conclusion")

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

    output_path = tmp_path / "coordinator_test.docx"
    document.save(output_path)

    reopened = Document(output_path)

    assert len(reopened.tables) == 1
    assert reopened.tables[0].cell(0, 0).text == "Metric"
    assert reopened.tables[0].cell(1, 1).text == "98%"

    all_text = "\n".join(p.text for p in reopened.paragraphs)

    assert "Research introduction" in all_text
    assert "Table 1. Results" in all_text
    assert "Research conclusion" in all_text

    assert len(reopened.sections) >= 1
