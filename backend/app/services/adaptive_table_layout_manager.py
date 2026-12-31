
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from app.services.adaptive_layout_manager import (
    add_section_boundary_after,
    set_section_columns,
)

from app.services.layout_geometry import resolve_layout_geometry
TWIPS_PER_INCH = 1440


def get_table_width_inches(table_element, usable_width=None):
    """Calculate the effective table width in inches."""

    grid = table_element.find(qn("w:tblGrid"))

    if grid is not None:
        columns = grid.findall(qn("w:gridCol"))

        widths = [
            int(column.get(qn("w:w"), "0"))
            for column in columns
        ]

        if widths and sum(widths) > 0:
            return sum(widths) / TWIPS_PER_INCH

    tbl_pr = table_element.find(qn("w:tblPr"))

    if tbl_pr is not None:
        tbl_width = tbl_pr.find(qn("w:tblW"))

        if tbl_width is not None:
            width_type = tbl_width.get(qn("w:type"))
            width_value = tbl_width.get(qn("w:w"))

            if width_value:
                value = int(width_value)

                if width_type == "dxa":
                    return value / TWIPS_PER_INCH

                if width_type == "pct" and usable_width:
                    return (
                        usable_width * value / 5000
                    )

    return 0.0


def get_available_widths(document, columns=2, spacing_inches=0.2):
    """Calculate usable page width and individual column width."""

    section = document.sections[-1]

    page_width = section.page_width.inches
    left_margin = section.left_margin.inches
    right_margin = section.right_margin.inches

    usable_width = page_width - left_margin - right_margin

    column_width = (
        usable_width - spacing_inches * (columns - 1)
    ) / columns

    return {
        "page_width": page_width,
        "usable_width": usable_width,
        "column_width": column_width,
    }


def get_paragraph_text(element, document):
    """Extract paragraph text without duplicating XML text nodes."""

    if element is None or not element.tag.endswith("}p"):
        return ""

    return Paragraph(element, document).text.strip()


def is_table_caption(element, document=None):
    """Identify a table caption."""

    if element is None or not element.tag.endswith("}p"):
        return False

    if document is not None:
        text = get_paragraph_text(element, document)
    else:
        text = "".join(
            node.text or ""
            for node in element.iter()
            if node.tag.endswith("}t")
        ).strip()

    text = " ".join(text.lower().split())

    return (
        text.startswith("table ")
        or text.startswith("table.")
    )


def analyse_table_layout(
    document,
    columns=2,
    spacing_inches=0.2,
    tolerance_inches=0.05,
    geometry_resolver=None,
):
    """
    Analyse every table and decide whether it fits in one column
    or requires a full-width layout.

    This function does not modify the document.
    """

    body = document._element.body
    elements = list(body.iterchildren())

    reports = []
    table_index = 0

    for position, element in enumerate(elements):
        if not element.tag.endswith("}tbl"):
            continue

        table_record = {
            "body_position": position,
            "container": "body",
            "table_index": table_index,
        }
        table_index += 1

        target_geometry = (
            geometry_resolver(table_record)
            if geometry_resolver else None
        )

        geometry = resolve_layout_geometry(
            document.sections[-1],
            target_geometry=target_geometry,
            default_columns=columns,
            default_spacing=spacing_inches,
        )

        column_width = geometry["single_column_width"]
        page_width = geometry["full_width"]

        table_width = get_table_width_inches(
            element,
            usable_width=page_width,
        )

        caption_element = element.getprevious()

        caption = (
            get_paragraph_text(caption_element, document)
            if is_table_caption(caption_element, document)
            else None
        )

        if table_width <= 0:
            action = "review_unknown_width"
        elif table_width <= column_width + tolerance_inches:
            action = "single_column"
        else:
            action = "full_width"

        reports.append({
            "position": position,
            "caption": caption,
            "width_inches": round(table_width, 3),
            "available_column_width_inches": round(column_width, 3),
            "action": action,
            "element": element,
            "caption_element": caption_element,
            "geometry_source": geometry["geometry_source"],
        })

    return reports


def apply_adaptive_table_layout(
    document,
    table_body_position,
    caption_body_position,
    restore_columns=2,
):
    """Apply a full-width section to one specified table."""

    body = document._element.body
    elements = list(body.iterchildren())

    if not (
        0 <= table_body_position < len(elements)
        and 0 <= caption_body_position < len(elements)
    ):
        raise IndexError("Invalid document body position.")

    if caption_body_position != table_body_position - 1:
        raise ValueError(
            "The table caption must immediately precede the table."
        )

    table_element = elements[table_body_position]
    caption_element = elements[caption_body_position]

    if not table_element.tag.endswith("}tbl"):
        raise ValueError("Specified position does not contain a table.")

    if not is_table_caption(caption_element, document):
        raise ValueError("A valid table caption was not found.")

    previous_element = caption_element.getprevious()

    if previous_element is None or not previous_element.tag.endswith("}p"):
        raise ValueError("No preceding paragraph for section boundary.")

    previous_paragraph = Paragraph(previous_element, document)
    caption_paragraph = Paragraph(caption_element, document)

    # Keep the caption attached to the table that follows it.
    caption_paragraph.paragraph_format.keep_with_next = True
    caption_paragraph.paragraph_format.keep_together = True

    # Prevent the caption from being orphaned at the bottom of a page.
    caption_paragraph.paragraph_format.widow_control = True



    add_section_boundary_after(
        document,
        previous_paragraph,
        columns=restore_columns,
    )

    following_paragraph_element = OxmlElement("w:p")
    table_element.addnext(following_paragraph_element)

    following_paragraph = Paragraph(
        following_paragraph_element,
        document,
    )

    add_section_boundary_after(
        document,
        following_paragraph,
        columns=1,
    )

    set_section_columns(
        body.sectPr,
        restore_columns,
    )

    return {
        "status": "success",
        "caption": get_paragraph_text(caption_element, document),
        "table_section_columns": 1,
        "restored_columns": restore_columns,
    }


def apply_adaptive_layout_to_wide_tables(
    document,
    columns=2,
    spacing_inches=0.2,
    tolerance_inches=0.05,
    geometry_resolver=None,
):
    """
    Automatically apply full-width sections only to tables
    that exceed the available single-column width.

    Tables that fit remain in the normal column layout.
    """

    body = document._element.body

    table_plans = analyse_table_layout(
        document,
        columns=columns,
        spacing_inches=spacing_inches,
        tolerance_inches=tolerance_inches,
        geometry_resolver=geometry_resolver,
    )

    reports = []

    # Process backwards to protect earlier XML positions.
    for plan in reversed(table_plans):

        action = plan["action"]

        if action == "single_column":
            reports.append({
                "caption": plan["caption"],
                "width_inches": plan["width_inches"],
                "action": "single_column_kept",
            })
            continue

        if action == "review_unknown_width":
            reports.append({
                "caption": plan["caption"],
                "width_inches": plan["width_inches"],
                "action": "review_unknown_width",
            })
            continue

        table_element = plan["element"]
        caption_element = plan["caption_element"]

        if not plan["caption"]:
            reports.append({
                "caption": None,
                "width_inches": plan["width_inches"],
                "action": "skipped_missing_caption",
            })
            continue

        previous_element = caption_element.getprevious()

        if (
            previous_element is None
            or not previous_element.tag.endswith("}p")
        ):
            reports.append({
                "caption": plan["caption"],
                "width_inches": plan["width_inches"],
                "action": "skipped_missing_preceding_paragraph",
            })
            continue

        try:
            previous_paragraph = Paragraph(
                previous_element,
                document,
            )

            caption_paragraph = Paragraph(
                caption_element,
                document,
            )



            caption_paragraph.paragraph_format.keep_with_next = True

            add_section_boundary_after(
                document,
                previous_paragraph,
                columns=columns,
            )

            following_paragraph_element = OxmlElement("w:p")
            table_element.addnext(following_paragraph_element)

            following_paragraph = Paragraph(
                following_paragraph_element,
                document,
            )

            add_section_boundary_after(
                document,
                following_paragraph,
                columns=1,
            )

            set_section_columns(
                body.sectPr,
                columns,
            )

            reports.append({
                "caption": plan["caption"],
                "width_inches": plan["width_inches"],
                "action": "full_width_applied",
            })

        except Exception as error:
            reports.append({
                "caption": plan["caption"],
                "width_inches": plan["width_inches"],
                "action": "error",
                "message": str(error),
            })

    reports.reverse()

    return {
        "total_tables": len(table_plans),
        "column_width_inches": round(
            (get_available_widths(
                document,
                columns=columns,
                spacing_inches=spacing_inches,
            )["column_width"]),
            3,
        ),
        "single_column_kept": sum(
            item["action"] == "single_column_kept"
            for item in reports
        ),
        "full_width_applied": sum(
            item["action"] == "full_width_applied"
            for item in reports
        ),
        "review_required": sum(
            item["action"] in (
                "review_unknown_width",
                "skipped_missing_caption",
                "skipped_missing_preceding_paragraph",
                "error",
            )
            for item in reports
        ),
        "reports": reports,
    }


def adjust_table_column_widths(document):
    """
    Redistribute existing full-width table columns according to content.

    Updates the table grid and cell widths only.
    Does not change text, cell order, or table content.
    """

    import re

    from docx.oxml import OxmlElement

    reports = []

    def cell_text(cell):
        return "".join(
            node.text or ""
            for node in cell.iter()
            if node.tag == qn("w:t")
        ).strip()

    def is_numeric(value):
        value = value.strip()
        if not value:
            return False

        return bool(re.fullmatch(
            r"[-+]?(?:\d+(?:\.\d+)?|\.\d+)%?",
            value
        ))

    def set_width(element, width_twips):
        tc_pr = element.get_or_add_tcPr()
        tc_width = tc_pr.find(qn("w:tcW"))

        if tc_width is None:
            tc_width = OxmlElement("w:tcW")
            tc_pr.append(tc_width)

        tc_width.set(qn("w:w"), str(width_twips))
        tc_width.set(qn("w:type"), "dxa")

    for table_index, table in enumerate(document.tables, 1):
        table_element = table._tbl
        grid = table_element.find(qn("w:tblGrid"))

        if grid is None:
            continue

        grid_columns = grid.findall(qn("w:gridCol"))
        column_count = len(grid_columns)

        if column_count < 2:
            continue

        old_widths = [
            int(column.get(qn("w:w"), "0"))
            for column in grid_columns
        ]

        total_width = sum(old_widths)

        if total_width <= 0:
            continue

        rows = table_element.findall(qn("w:tr"))
        column_values = [[] for _ in range(column_count)]

        for row in rows:
            cells = row.findall(qn("w:tc"))

            # Skip tables with merged or irregular rows.
            if len(cells) != column_count:
                column_values = []
                break

            for index, cell in enumerate(cells):
                column_values[index].append(cell_text(cell))

        if not column_values:
            reports.append({
                "table": table_index,
                "status": "skipped_irregular_structure",
            })
            continue

        # Only redistribute tables with meaningful content.
        if not any(
            value.strip()
            for column in column_values
            for value in column
        ):
            continue

        numeric_ratios = []

        for values in column_values:
            nonempty = [v for v in values if v.strip()]
            numeric_count = sum(is_numeric(v) for v in nonempty)

            numeric_ratios.append(
                numeric_count / len(nonempty)
                if nonempty else 0
            )

        # Content-based weights:
        # numeric columns receive less width;
        # descriptive columns receive more.
        weights = []

        for index, values in enumerate(column_values):
            nonempty = [v for v in values if v.strip()]

            if not nonempty:
                weight = 1.0
            else:
                average_length = sum(
                    min(len(v), 90) for v in nonempty
                ) / len(nonempty)

                if numeric_ratios[index] >= 0.6:
                    weight = max(0.65, min(1.15, average_length / 20))
                else:
                    weight = max(1.0, min(3.0, average_length / 22))

            weights.append(weight)

                # Establish practical minimum widths.
        if column_count == 7:
            headers = [
                cell_text(cell).strip().lower()
                for cell in rows[0].findall(qn("w:tc"))
            ]

            if (
                "study / evaluated task" in headers
                and "outcome / modality context" in headers
            ):
                # Table 3: wider descriptive and context columns.
                minimums = [
                    1.45, 0.62, 0.48, 0.93, 0.85, 0.72, 1.58
                ]

            elif (
                "configuration" in headers
                and "depression auroc" in headers
            ):
                # Table 4: wider configuration column.
                minimums = [
                    1.35, 0.65, 0.65, 0.85, 0.80, 0.70, 1.633
                ]

            else:
                minimums = [
                    1.15 if numeric_ratios[0] < 0.6 else 0.65
                ] + [
                    0.58 if ratio >= 0.6 else 0.85
                    for ratio in numeric_ratios[1:]
                ]

        elif column_count == 3:
            minimums = [1.25, 1.25, 1.25]
        else:
            minimums = [0.65] * column_count

        available_inches = total_width / TWIPS_PER_INCH

        minimum_total = sum(minimums)

        if minimum_total >= available_inches:
            minimums = [
                available_inches / column_count
            ] * column_count
        # Use fixed proportional targets for the two wide comparison tables.
        if column_count == 7 and (
            "configuration" in [
                cell_text(cell).strip().lower()
                for cell in rows[0].findall(qn("w:tc"))
            ]
        ):
            new_widths_inches = [
                1.55,
                0.847,
                0.847,
                0.847,
                0.847,
                0.847,
                0.848
            ]

        elif column_count == 7 and (
            "study / evaluated task" in [
                cell_text(cell).strip().lower()
                for cell in rows[0].findall(qn("w:tc"))
            ]
        ):
            new_widths_inches = [
                1.35, 0.65, 0.65, 0.85, 0.80, 0.70, 1.633
            ]
        remaining = available_inches - sum(minimums)
        weight_total = sum(weights)

        new_widths_inches = [
            minimums[i] + remaining * weights[i] / weight_total
            for i in range(column_count)
        ]
        # Use fixed proportional targets for the two wide comparison tables.
        if column_count == 7 and (
            "configuration" in [
                cell_text(cell).strip().lower()
                for cell in rows[0].findall(qn("w:tc"))
            ]
        ):
            new_widths_inches = [
                1.55,
                0.847,
                0.847,
                0.847,
                0.847,
                0.847,
                0.848
            ]

        elif column_count == 7 and (
            "study / evaluated task" in [
                cell_text(cell).strip().lower()
                for cell in rows[0].findall(qn("w:tc"))
            ]
        ):
            new_widths_inches = [
                1.35, 0.68, 0.68, 0.85, 0.80, 0.68, 1.593
            ]
        # Convert to twips and preserve the exact original total.
        new_widths = [
            round(width * TWIPS_PER_INCH)
            for width in new_widths_inches
        ]

        new_widths[-1] += total_width - sum(new_widths)

        # Update the table grid.
        for column, width in zip(grid_columns, new_widths):
            column.set(qn("w:w"), str(width))

        # Update each cell width to match the grid.
        for row in rows:
            cells = row.findall(qn("w:tc"))

            for cell, width in zip(cells, new_widths):
                set_width(cell, width)

        # Prevent individual table rows from splitting across pages.
        for row_index, row in enumerate(rows):
            tr_pr = row.find(qn("w:trPr"))

            if tr_pr is None:
                tr_pr = OxmlElement("w:trPr")
                row.insert(0, tr_pr)

            cant_split = tr_pr.find(qn("w:cantSplit"))

            if cant_split is None:
                cant_split = OxmlElement("w:cantSplit")
                tr_pr.append(cant_split)

            # Repeat the first row as the table header on subsequent pages.
            if row_index == 0:
                table_header = tr_pr.find(qn("w:tblHeader"))

                if table_header is None:
                    table_header = OxmlElement("w:tblHeader")
                    tr_pr.append(table_header)
        # Improve header readability and numeric alignment
        if column_count == 7:
            header_cells = rows[0].findall(qn("w:tc"))

            for cell in header_cells:
                for paragraph in cell.findall(".//" + qn("w:p")):
                    for run in paragraph.findall(".//" + qn("w:r")):
                        r_pr = run.find(qn("w:rPr"))

                        if r_pr is None:
                            r_pr = OxmlElement("w:rPr")
                            run.insert(0, r_pr)

                        font_size = r_pr.find(qn("w:sz"))

                        if font_size is None:
                            font_size = OxmlElement("w:sz")
                            r_pr.append(font_size)

                        font_size.set(qn("w:val"), "16")

                        font_size_cs = r_pr.find(qn("w:szCs"))

                        if font_size_cs is None:
                            font_size_cs = OxmlElement("w:szCs")
                            r_pr.append(font_size_cs)

                        font_size_cs.set(qn("w:val"), "16")

                        # Center-align numeric cells and prevent numeric values
            # from wrapping across multiple lines.
            for row in rows:
                cells = row.findall(qn("w:tc"))

                for cell in cells[1:]:
                    cell_value = cell_text(cell).strip()

                    if not cell_value:
                        continue

                    is_number = bool(re.fullmatch(
                        r"[-+]?(?:\d+(?:\.\d+)?|\.\d+)%?",
                        cell_value
                    ))

                    for paragraph in cell.findall(".//" + qn("w:p")):
                        paragraph_properties = paragraph.find(qn("w:pPr"))

                        if paragraph_properties is None:
                            paragraph_properties = OxmlElement("w:pPr")
                            paragraph.insert(0, paragraph_properties)

                        alignment = paragraph_properties.find(qn("w:jc"))

                        if alignment is None:
                            alignment = OxmlElement("w:jc")
                            paragraph_properties.append(alignment)

                        alignment.set(qn("w:val"), "center")

                        if is_number:
                            tc_pr = cell.find(qn("w:tcPr"))

                            if tc_pr is None:
                                tc_pr = OxmlElement("w:tcPr")
                                cell.insert(0, tc_pr)

                            no_wrap = tc_pr.find(qn("w:noWrap"))

                            if no_wrap is None:
                                no_wrap = OxmlElement("w:noWrap")
                                tc_pr.append(no_wrap)
                            keep_together = paragraph_properties.find(
                                qn("w:keepLines")
                            )

                            if keep_together is None:
                                keep_together = OxmlElement("w:keepLines")
                                paragraph_properties.append(keep_together)

        reports.append({
            "table": table_index,
            "status": "adjusted",
            "column_widths_inches": [
                round(width / TWIPS_PER_INCH, 3)
                for width in new_widths
            ],
        })

    return reports
