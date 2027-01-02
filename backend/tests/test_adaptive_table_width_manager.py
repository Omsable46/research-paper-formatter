
from io import BytesIO

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from app.services.adaptive_table_layout_manager import (
    adjust_table_column_widths,
    TWIPS_PER_INCH,
)


def make_table(headers, rows, width_inches=6.633):
    document = Document()
    table = document.add_table(
        rows=1 + len(rows),
        cols=len(headers),
    )

    widths = [
        round(width_inches * TWIPS_PER_INCH / len(headers))
        for _ in headers
    ]

    for column, width in zip(
        table._tbl.tblGrid.findall(qn("w:gridCol")),
        widths,
    ):
        column.set(qn("w:w"), str(width))

    for row_index, values in enumerate([headers] + rows):
        for column_index, value in enumerate(values):
            table.cell(row_index, column_index).text = value

    stream = BytesIO()
    document.save(stream)
    stream.seek(0)

    return Document(stream)


def get_widths(document):
    table = document.tables[0]

    return [
        int(column.get(qn("w:w")))
        for column in table._tbl.tblGrid.findall(qn("w:gridCol"))
    ]


def test_special_configuration_table_preserves_total_width():
    headers = [
        "Configuration",
        "Metric 1",
        "Metric 2",
        "Metric 3",
        "Metric 4",
        "Metric 5",
        "Metric 6",
    ]

    document = make_table(
        headers,
        [["Model", "1", "2", "3", "4", "5", "6"]],
    )

    before = sum(get_widths(document))

    adjust_table_column_widths(document)

    after = sum(get_widths(document))

    assert after == before
    assert all(width > 0 for width in get_widths(document))


def test_special_table_scales_to_narrower_width():
    headers = [
        "Configuration",
        "Metric 1",
        "Metric 2",
        "Metric 3",
        "Metric 4",
        "Metric 5",
        "Metric 6",
    ]

    document = make_table(
        headers,
        [["Model", "1", "2", "3", "4", "5", "6"]],
        width_inches=5.5,
    )

    before = sum(get_widths(document))

    adjust_table_column_widths(document)

    after = sum(get_widths(document))

    assert after == before
    assert all(width > 0 for width in get_widths(document))


def test_table_width_adjustment_is_stable():
    headers = [
        "Configuration",
        "Metric 1",
        "Metric 2",
        "Metric 3",
        "Metric 4",
        "Metric 5",
        "Metric 6",
    ]

    document = make_table(
        headers,
        [["Model", "1", "2", "3", "4", "5", "6"]],
    )

    adjust_table_column_widths(document)
    first_widths = get_widths(document)

    adjust_table_column_widths(document)
    second_widths = get_widths(document)

    assert first_widths == second_widths


def test_irregular_table_is_skipped():
    document = Document()
    table = document.add_table(rows=2, cols=3)

    table.cell(0, 0).text = "A"
    table.cell(0, 1).text = "B"
    table.cell(0, 2).text = "C"

    table.cell(1, 0).text = "Only one cell"

    row = table.rows[1]._tr
    cells = row.findall(qn("w:tc"))

    for cell in cells[1:]:
        row.remove(cell)

    report = adjust_table_column_widths(document)

    assert report[0]["status"] == "skipped_irregular_structure"


def test_cell_width_is_inserted_in_schema_order_with_existing_shading():
    document = Document()
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Descriptor"
    table.cell(0, 1).text = "Value"
    table.cell(1, 0).text = "A long descriptive result"
    table.cell(1, 1).text = "42"
    tc_pr = table.cell(0, 0)._tc.get_or_add_tcPr()
    tc_width = tc_pr.find(qn("w:tcW"))
    if tc_width is not None:
        tc_pr.remove(tc_width)
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), "DDEEFF")
    tc_pr.append(shading)

    adjust_table_column_widths(document)

    names = [child.tag.rsplit("}", 1)[-1] for child in tc_pr]
    assert names.index("tcW") < names.index("shd")

