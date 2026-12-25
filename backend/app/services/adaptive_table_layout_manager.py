
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from app.services.adaptive_layout_manager import (
    add_section_boundary_after,
    set_section_columns,
)


def get_table_width_inches(table_element):
    """Calculate table width from its Word table grid."""

    grid = table_element.find(qn("w:tblGrid"))

    if grid is not None:
        columns = grid.findall(qn("w:gridCol"))

        widths = [
            int(column.get(qn("w:w"), "0"))
            for column in columns
        ]

        if widths and sum(widths) > 0:
            return sum(widths) / 1440

    # Fallback: use the declared table width.
    tbl_pr = table_element.find(qn("w:tblPr"))

    if tbl_pr is not None:
        tbl_width = tbl_pr.find(qn("w:tblW"))

        if tbl_width is not None:
            width_type = tbl_width.get(qn("w:type"))
            width_value = tbl_width.get(qn("w:w"))

            if width_type == "dxa" and width_value:
                return int(width_value) / 1440

    return 0.0


def get_available_widths(document, columns=2, spacing_inches=0.2):
    """Calculate usable page and column widths."""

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


def is_table_caption(element):
    """Identify a paragraph that appears to be a table caption."""

    if element is None or not element.tag.endswith("}p"):
        return False

    text = "".join(element.itertext()).strip().lower()

    return (
        text.startswith("table ")
        or text.startswith("table.")
    )


def apply_adaptive_table_layout(
    document,
    table_body_position,
    caption_body_position,
    restore_columns=2,
):
    """Place one table and its caption in a full-width section."""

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

    if not is_table_caption(caption_element):
        raise ValueError("A valid table caption was not found.")

    previous_element = caption_element.getprevious()

    if previous_element is None or not previous_element.tag.endswith("}p"):
        raise ValueError("No preceding paragraph for section boundary.")

    previous_paragraph = Paragraph(previous_element, document)
    caption_paragraph = Paragraph(caption_element, document)

    caption_paragraph.paragraph_format.keep_with_next = True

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
        "caption": "".join(caption_element.itertext()).strip(),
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
    Automatically move oversized tables into full-width sections.

    Tables are processed from the end of the document backwards,
    so inserted paragraphs do not invalidate earlier XML references.
    """

    body = document._element.body
    elements = list(body.iterchildren())

    widths = get_available_widths(
        document,
        columns=columns,
        spacing_inches=spacing_inches,
    )

    column_width = widths["column_width"]

    table_plans = []

    for position, element in enumerate(elements):

        if not element.tag.endswith("}tbl"):
            continue

        table_width = get_table_width_inches(element)

        caption_element = element.getprevious()

        caption = (
            "".join(caption_element.itertext()).strip()
            if is_table_caption(caption_element)
            else None
        )

        if table_width <= 0:
            table_plans.append({
                "position": position,
                "caption": caption,
                "width": table_width,
                "action": "skipped_unknown_width",
            })
            continue

        if table_width > column_width + tolerance_inches:

            if not caption:
                table_plans.append({
                    "position": position,
                    "caption": None,
                    "width": round(table_width, 3),
                    "action": "skipped_missing_caption",
                })
                continue

            table_plans.append({
                "position": position,
                "caption": caption,
                "width": round(table_width, 3),
                "action": "full_width",
                "element": element,
                "caption_element": caption_element,
            })

        else:
            table_plans.append({
                "position": position,
                "caption": caption,
                "width": round(table_width, 3),
                "action": "single_column",
            })

    reports = []

    # Work backwards so XML insertions do not disturb
    # the locations of tables that are still to be processed.
    for plan in reversed(table_plans):

        if plan["action"] != "full_width":
            reports.append({
                "caption": plan["caption"],
                "width_inches": plan["width"],
                "action": plan["action"],
            })
            continue

        table_element = plan["element"]
        caption_element = plan["caption_element"]

        previous_element = caption_element.getprevious()

        if (
            previous_element is None
            or not previous_element.tag.endswith("}p")
        ):
            reports.append({
                "caption": plan["caption"],
                "width_inches": plan["width"],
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
                "width_inches": plan["width"],
                "action": "full_width_applied",
            })

        except Exception as error:
            reports.append({
                "caption": plan["caption"],
                "width_inches": plan["width"],
                "action": "error",
                "message": str(error),
            })

    reports.reverse()

    return {
        "total_tables": len(table_plans),
        "column_width_inches": round(column_width, 3),
        "full_width_applied": sum(
            1 for item in reports
            if item["action"] == "full_width_applied"
        ),
        "reports": reports,
    }
