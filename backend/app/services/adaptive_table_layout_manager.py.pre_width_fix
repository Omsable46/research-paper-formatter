
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from app.services.adaptive_layout_manager import (
    add_section_boundary_after,
    set_section_columns,
)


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
):
    """
    Analyse every table and decide whether it fits in one column
    or requires a full-width layout.

    This function does not modify the document.
    """

    body = document._element.body
    elements = list(body.iterchildren())

    widths = get_available_widths(
        document,
        columns=columns,
        spacing_inches=spacing_inches,
    )

    column_width = widths["column_width"]
    page_width = widths["usable_width"]

    reports = []

    for position, element in enumerate(elements):

        if not element.tag.endswith("}tbl"):
            continue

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
            "available_column_width_inches": round(
                column_width, 3
            ),
            "action": action,
            "element": element,
            "caption_element": caption_element,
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

    caption_paragraph.paragraph_format.keep_with_next = True

    if (
        previous_paragraph._p.get_or_add_pPr().find(
            qn("w:sectPr")
        ) is not None
        or caption_paragraph._p.get_or_add_pPr().find(
            qn("w:sectPr")
        ) is not None
    ):
        raise ValueError("Existing section boundary found.")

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

            if (
                previous_paragraph._p.get_or_add_pPr().find(
                    qn("w:sectPr")
                ) is not None
                or caption_paragraph._p.get_or_add_pPr().find(
                    qn("w:sectPr")
                ) is not None
            ):
                raise ValueError("Existing section boundary found.")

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
