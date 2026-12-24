
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

EMU_PER_INCH = 914400


def emu_to_inches(value):
    """Convert EMU to inches."""
    if value is None:
        return None

    return round(int(value) / EMU_PER_INCH, 3)


def get_cell_text(cell):
    """Extract clean text from a table cell."""
    return " ".join(
        paragraph.text.strip()
        for paragraph in cell.paragraphs
        if paragraph.text.strip()
    )


def get_cell_alignment(cell):
    """Inspect paragraph alignment inside a cell."""
    alignments = []

    for paragraph in cell.paragraphs:
        if paragraph.text.strip():
            alignments.append(
                str(paragraph.alignment)
                if paragraph.alignment is not None
                else "DEFAULT"
            )

    return list(set(alignments))


def get_cell_font_info(cell):
    """Inspect font information inside a cell."""
    fonts = []

    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            if run.text.strip():
                fonts.append({
                    "font_name": run.font.name,
                    "font_size_pt": (
                        run.font.size.pt
                        if run.font.size else None
                    ),
                    "bold": run.bold,
                    "italic": run.italic
                })

    return fonts


def inspect_merged_cells(row):
    """Detect horizontal and vertical merged cells."""
    merged_cells = []

    for cell in row.cells:
        tc_pr = cell._tc.tcPr

        grid_span = tc_pr.find(qn("w:gridSpan"))
        vertical_merge = tc_pr.find(qn("w:vMerge"))

        if grid_span is not None:
            merged_cells.append({
                "type": "horizontal",
                "span": grid_span.get(qn("w:val"))
            })

        if vertical_merge is not None:
            merged_cells.append({
                "type": "vertical",
                "value": vertical_merge.get(qn("w:val"))
            })

    return merged_cells


def has_repeat_header(row):
    """Check whether a row repeats as a header on new pages."""
    tr_pr = row._tr.trPr

    if tr_pr is None:
        return False

    return tr_pr.find(qn("w:tblHeader")) is not None


def allows_row_split(row):
    """Check whether a row has the cantSplit setting."""
    tr_pr = row._tr.trPr

    if tr_pr is None:
        return True

    return tr_pr.find(qn("w:cantSplit")) is None


def inspect_table_borders(table):
    """Inspect whether table borders are explicitly defined."""
    tbl_pr = table._tbl.tblPr

    borders = tbl_pr.find(qn("w:tblBorders"))

    if borders is None:
        return {
            "defined": False,
            "details": []
        }

    details = []

    for border_name in [
        "top", "bottom", "left",
        "right", "insideH", "insideV"
    ]:
        border = borders.find(qn(f"w:{border_name}"))

        if border is not None:
            details.append({
                "side": border_name,
                "style": border.get(qn("w:val")),
                "size": border.get(qn("w:sz")),
                "color": border.get(qn("w:color"))
            })

    return {
        "defined": True,
        "details": details
    }


def inspect_single_table(table, table_number):
    """Inspect one Word table."""

    rows = len(table.rows)
    columns = len(table.columns)

    column_widths = []

    for column in table.columns:
        width = column.width

        column_widths.append(
            emu_to_inches(width)
            if width else None
        )

    row_details = []

    for row_index, row in enumerate(table.rows):

        cells = []

        for cell_index, cell in enumerate(row.cells):
            cells.append({
                "column": cell_index + 1,
                "text": get_cell_text(cell),
                "alignment": get_cell_alignment(cell),
                "fonts": get_cell_font_info(cell)
            })

        row_details.append({
            "row_number": row_index + 1,
            "is_first_row": row_index == 0,
            "repeats_on_new_page": has_repeat_header(row),
            "allows_page_split": allows_row_split(row),
            "merged_cells": inspect_merged_cells(row),
            "cells": cells
        })

    return {
        "table_number": table_number,
        "rows": rows,
        "columns": columns,
        "style": (
            table.style.name
            if table.style else None
        ),
        "column_widths_inches": column_widths,
        "borders": inspect_table_borders(table),
        "row_details": row_details,
        "width_analysis": classify_table_width(table),
    }


def analyse_tables(document):
    """Analyse all tables in a Word document."""

    results = []

    for index, table in enumerate(document.tables, start=1):
        results.append(
            inspect_single_table(table, index)
        )

    return results


def analyse_tables_from_file(file_path):
    """Load a DOCX file and analyse its tables."""

    document = Document(file_path)

    tables = analyse_tables(document)

    return {
        "total_tables": len(tables),
        "tables": tables
    }


def get_table_total_width(table):
    """Calculate total table width in inches."""

    total_width = 0

    for column in table.columns:
        if column.width:
            total_width += int(column.width)

    return round(total_width / EMU_PER_INCH, 3)


def classify_table_width(
    table,
    single_column_width=3.03,
    full_page_width=6.27
):
    """Classify table width against estimated page layout."""

    width = get_table_total_width(table)

    if width <= single_column_width:
        classification = "SINGLE_COLUMN"

    elif width <= full_page_width:
        classification = "FULL_WIDTH"

    else:
        classification = "RESIZE_REQUIRED"

    return {
        "table_width_inches": width,
        "single_column_limit": single_column_width,
        "full_page_limit": full_page_width,
        "classification": classification
    }


from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt



def set_repeat_header(row):
    """Repeat a table header row across pages."""

    tr_pr = row._tr.get_or_add_trPr()

    header = tr_pr.find(qn("w:tblHeader"))

    if header is None:
        header = OxmlElement("w:tblHeader")
        tr_pr.append(header)

    header.set(qn("w:val"), "true")


def prevent_row_split(row):
    """Prevent a table row from splitting across pages."""

    tr_pr = row._tr.get_or_add_trPr()

    cant_split = tr_pr.find(qn("w:cantSplit"))

    if cant_split is None:
        cant_split = OxmlElement("w:cantSplit")
        tr_pr.append(cant_split)



def set_table_alignment(table):
    """Center a table on the page."""

    table.alignment = WD_TABLE_ALIGNMENT.CENTER


def format_table_fonts(table, font_name="Times New Roman", font_size=9):
    """Apply consistent font formatting to table text."""

    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.name = font_name
                    run.font.size = Pt(font_size)


def format_table_structure(document, repeat_headers=True, no_row_split=True):
    """Apply basic structural formatting to all tables."""

    formatted_tables = []

    for index, table in enumerate(document.tables, start=1):

        set_table_alignment(table)

        if repeat_headers and table.rows:
            set_repeat_header(table.rows[0])

        if no_row_split:
            for row in table.rows:
                prevent_row_split(row)

        format_table_fonts(table)

        formatted_tables.append({
            "table_number": index,
            "header_repeated": repeat_headers,
            "row_splitting_disabled": no_row_split,
            "alignment": "CENTER",
            "font": "Times New Roman",
            "font_size": 9
        })

    return formatted_tables

