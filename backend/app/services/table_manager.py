from app.services.layout_geometry import resolve_layout_geometry
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.shared import Pt

EMU_PER_INCH = 914400


def emu_to_inches(value):
    if value is None:
        return None
    return round(int(value) / EMU_PER_INCH, 3)


def get_cell_text(cell):
    return " ".join(
        paragraph.text.strip()
        for paragraph in cell.paragraphs
        if paragraph.text.strip()
    )


def get_cell_alignment(cell):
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
    fonts = []

    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            if run.text.strip():
                fonts.append({
                    "font_name": run.font.name,
                    "font_size_pt": (
                        run.font.size.pt if run.font.size else None
                    ),
                    "bold": run.bold,
                    "italic": run.italic
                })

    return fonts


def inspect_merged_cells(row):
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
    tr_pr = row._tr.trPr

    if tr_pr is None:
        return False

    return tr_pr.find(qn("w:tblHeader")) is not None


def allows_row_split(row):
    tr_pr = row._tr.trPr

    if tr_pr is None:
        return True

    return tr_pr.find(qn("w:cantSplit")) is None


def inspect_table_borders(table):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))

    if borders is None:
        return {"defined": False, "details": []}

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

    return {"defined": True, "details": details}


def get_table_total_width(table):
    """Calculate table width using grid column widths."""

    total_width = sum(
        int(column.width)
        for column in table.columns
        if column.width
    )

    return round(total_width / EMU_PER_INCH, 3)


def get_section_widths(
    section,
    columns=2,
    spacing_inches=0.2,
    target_geometry=None
):
    """Calculate available column and page widths."""

    geometry = resolve_layout_geometry(
        section,
        target_geometry=target_geometry,
        default_columns=columns,
        default_spacing=spacing_inches,
    )

    return {
        "single_column_width": geometry["single_column_width"],
        "full_page_width": geometry["full_width"],
        "columns": geometry["columns"],
        "column_widths": geometry["column_widths"],
        "geometry_source": geometry["geometry_source"],
    }


def classify_table_width(
    table,
    section,
    columns=2,
    spacing_inches=0.2,
    target_geometry=None
):
    """Recommend table placement using actual section dimensions."""

    widths = get_section_widths(
        section,
        columns=columns,
        spacing_inches=spacing_inches,
        target_geometry=target_geometry
    )

    table_width = get_table_total_width(table)

    single_limit = widths["single_column_width"]
    full_limit = widths["full_page_width"]

    if table_width <= single_limit:
        classification = "SINGLE_COLUMN"
        needs_resize = False

    elif table_width <= full_limit:
        classification = "FULL_WIDTH"
        needs_resize = False

    else:
        classification = "DEDICATED_PAGE"
        needs_resize = True

    return {
        "table_width_inches": table_width,
        "single_column_limit": single_limit,
        "full_page_limit": full_limit,
        "classification": classification,
        "needs_resize": needs_resize,
        "requires_section_change": classification != "SINGLE_COLUMN",
        "geometry_source": widths["geometry_source"],
        "target_columns": widths["columns"],
    }


def inspect_single_table(
    table,
    table_number,
    section,
    columns=2,
    target_geometry=None
):
    rows = len(table.rows)
    column_count = len(table.columns)

    column_widths = [
        emu_to_inches(column.width)
        if column.width else None
        for column in table.columns
    ]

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
        "columns": column_count,
        "style": table.style.name if table.style else None,
        "column_widths_inches": column_widths,
        "borders": inspect_table_borders(table),
        "row_details": row_details,
        "width_analysis": classify_table_width(
            table,
            section,
            columns=columns,
            target_geometry=target_geometry
        )
    }



def analyse_tables(
    document,
    columns=2,
    target_geometry=None,
    geometry_resolver=None,
):
    """
    Analyse all top-level document tables.

    geometry_resolver optionally receives each table's location
    and returns its publisher target geometry.

    Existing callers remain compatible.
    """

    results = []

    if not document.sections:
        return results

    # Match python-docx top-level table order to body positions.
    table_locations = []
    table_index = 0

    for body_position, child in enumerate(
        document._element.body.iterchildren()
    ):
        if child.tag.endswith("}tbl"):
            table_locations.append({
                "table_index": table_index,
                "body_position": body_position,
                "container": "body",
            })
            table_index += 1

    for index, table in enumerate(document.tables):
        location = (
            table_locations[index]
            if index < len(table_locations)
            else {
                "table_index": index,
                "body_position": None,
                "container": "unknown",
            }
        )

        table_geometry = target_geometry

        if geometry_resolver is not None:
            resolved_geometry = geometry_resolver(location)

            if resolved_geometry is not None:
                table_geometry = resolved_geometry

        result = inspect_single_table(
            table,
            index + 1,
            document.sections[0],
            columns=columns,
            target_geometry=table_geometry,
        )

        result["body_position"] = location["body_position"]
        result["container"] = location["container"]
        result["table_index"] = index

        results.append(result)

    return results



def analyse_tables_from_file(file_path):
    document = Document(file_path)
    tables = analyse_tables(document)

    return {
        "total_tables": len(tables),
        "tables": tables
    }


def set_repeat_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    header = tr_pr.find(qn("w:tblHeader"))

    if header is None:
        header = OxmlElement("w:tblHeader")
        tr_pr.append(header)

    header.set(qn("w:val"), "true")


def prevent_row_split(row):
    tr_pr = row._tr.get_or_add_trPr()
    cant_split = tr_pr.find(qn("w:cantSplit"))

    if cant_split is None:
        cant_split = OxmlElement("w:cantSplit")
        tr_pr.append(cant_split)


def set_table_alignment(table):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER


def format_table_fonts(table, font_name="Times New Roman", font_size=9):
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.name = font_name
                    run.font.size = Pt(font_size)


def format_table_structure(
    document,
    repeat_headers=True,
    no_row_split=True,
    font_name="Times New Roman",
    font_size=9
):
    """Apply basic table formatting without changing cell content."""

    formatted_tables = []

    for index, table in enumerate(document.tables, start=1):

        set_table_alignment(table)

        if repeat_headers and table.rows:
            set_repeat_header(table.rows[0])

        if no_row_split:
            for row in table.rows:
                prevent_row_split(row)

        format_table_fonts(
            table,
            font_name=font_name,
            font_size=font_size
        )

        formatted_tables.append({
            "table_number": index,
            "header_repeated": repeat_headers,
            "row_splitting_disabled": no_row_split,
            "alignment": "CENTER",
            "font": font_name,
            "font_size": font_size
        })

    return formatted_tables
