
from copy import deepcopy

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph


def set_section_columns(section_properties, columns):
    if columns < 1:
        raise ValueError("Columns must be at least 1.")

    cols = section_properties.find(qn("w:cols"))

    if cols is None:
        cols = OxmlElement("w:cols")
        section_properties.append(cols)

    cols.set(qn("w:num"), str(columns))


def set_continuous_section(section_properties):
    section_type = section_properties.find(qn("w:type"))

    if section_type is None:
        section_type = OxmlElement("w:type")
        section_properties.insert(0, section_type)

    section_type.set(qn("w:val"), "continuous")


def _get_paragraph_section_properties(paragraph):
    paragraph_properties = paragraph._p.pPr

    if paragraph_properties is None:
        return None

    return paragraph_properties.find(qn("w:sectPr"))


def add_section_boundary_after(document, paragraph, columns):
    """
    Add a section boundary after a paragraph.
    Reuse an existing boundary instead of creating duplicates.
    """

    paragraph_properties = paragraph._p.get_or_add_pPr()

    existing = paragraph_properties.find(qn("w:sectPr"))

    if existing is not None:
        # Preserve the publisher's original section-break type.
        # Only update the column count.
        set_section_columns(existing, columns)
        return existing

    body = document._element.body
    elements = list(body.iterchildren())
    position = elements.index(paragraph._p)

    inherited = None

    for element in reversed(elements[:position + 1]):
        if element.tag.endswith("}p"):
            current = _get_paragraph_section_properties(
                Paragraph(element, document)
            )

            if current is not None:
                inherited = current
                break

    if inherited is None:
        inherited = body.sectPr

    new_properties = deepcopy(inherited)

    set_section_columns(new_properties, columns)
    set_continuous_section(new_properties)

    paragraph_properties.append(new_properties)

    return new_properties


def _get_body_paragraph(document, position):
    elements = list(document._element.body.iterchildren())

    if not 0 <= position < len(elements):
        raise IndexError("Invalid document body position.")

    element = elements[position]

    if not element.tag.endswith("}p"):
        raise ValueError("Expected a paragraph at this position.")

    return Paragraph(element, document)


def apply_adaptive_figure_layout(
    document,
    figure_body_position,
    caption_body_position,
    restore_columns=2,
):
    """
    Place a full-width figure between normal multi-column sections.

    The boundary before the figure preserves the normal column layout.
    The boundary after its caption ends the single-column figure section.
    """

    if restore_columns < 1:
        raise ValueError("restore_columns must be at least 1.")

    if caption_body_position <= figure_body_position:
        raise ValueError("Caption must appear after the figure.")

    elements = list(document._element.body.iterchildren())

    if figure_body_position == 0:
        raise ValueError("No preceding paragraph exists.")

    if not (
        0 <= figure_body_position < len(elements)
        and 0 <= caption_body_position < len(elements)
    ):
        raise IndexError("Invalid document body position.")

    previous_element = elements[figure_body_position - 1]

    if not previous_element.tag.endswith("}p"):
        raise ValueError(
            "The element before the figure is not a paragraph."
        )

    figure_paragraph = _get_body_paragraph(
        document, figure_body_position
    )

    caption_paragraph = _get_body_paragraph(
        document, caption_body_position
    )

    previous_paragraph = Paragraph(previous_element, document)

    # The preceding section remains in the normal column layout.
    add_section_boundary_after(
        document,
        previous_paragraph,
        restore_columns,
    )

    # End the single-column figure section after its caption.
    add_section_boundary_after(
        document,
        caption_paragraph,
        1,
    )

    # Restore normal columns for the final document section.
    set_section_columns(
        document._element.body.sectPr,
        restore_columns,
    )

    figure_paragraph.paragraph_format.keep_with_next = True
    caption_paragraph.paragraph_format.keep_together = True

    return {
        "status": "success",
        "figure_body_position": figure_body_position,
        "caption_body_position": caption_body_position,
        "figure_section_columns": 1,
        "restored_columns": restore_columns,
    }
