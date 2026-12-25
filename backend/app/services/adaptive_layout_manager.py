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
    paragraph_properties = paragraph._p.get_or_add_pPr()

    if paragraph_properties.find(qn("w:sectPr")) is not None:
        raise ValueError(
            "A section boundary already exists after this paragraph."
        )

    body = document._element.body
    elements = list(body.iterchildren())

    try:
        position = elements.index(paragraph._p)
    except ValueError:
        raise ValueError("Paragraph does not belong to this document.")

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


def apply_adaptive_figure_layout(
    document,
    figure_body_position,
    caption_body_position,
    restore_columns=2,
):
    body = document._element.body
    elements = list(body.iterchildren())

    if restore_columns < 1:
        raise ValueError("restore_columns must be at least 1.")

    if not (
        0 <= figure_body_position < len(elements)
        and 0 <= caption_body_position < len(elements)
    ):
        raise IndexError("Invalid document body position.")

    if caption_body_position <= figure_body_position:
        raise ValueError("Caption must appear after the figure.")

    figure_element = elements[figure_body_position]
    caption_element = elements[caption_body_position]

    if not figure_element.tag.endswith("}p"):
        raise ValueError("Figure must be inside a paragraph.")

    if not caption_element.tag.endswith("}p"):
        raise ValueError("Caption must be a paragraph.")

    if figure_body_position == 0:
        raise ValueError("No preceding paragraph exists.")

    previous_element = elements[figure_body_position - 1]

    if not previous_element.tag.endswith("}p"):
        raise ValueError(
            "The element before the figure is not a paragraph."
        )

    previous_paragraph = Paragraph(previous_element, document)
    figure_paragraph = Paragraph(figure_element, document)
    caption_paragraph = Paragraph(caption_element, document)

    for paragraph in (previous_paragraph, figure_paragraph):
        if _get_paragraph_section_properties(paragraph) is not None:
            raise ValueError(
                "An existing section boundary conflicts before the figure."
            )

    existing_caption_boundary = _get_paragraph_section_properties(
        caption_paragraph
    )

    figure_paragraph.paragraph_format.keep_with_next = True
    caption_paragraph.paragraph_format.keep_together = True

    # Start the figure section in the normal two-column layout.
    add_section_boundary_after(
        document,
        previous_paragraph,
        columns=restore_columns,
    )

    # Reuse an existing caption boundary, or create one if absent.
    if existing_caption_boundary is not None:
        set_section_columns(existing_caption_boundary, 1)
        set_continuous_section(existing_caption_boundary)
    else:
        add_section_boundary_after(
            document,
            caption_paragraph,
            columns=1,
        )

    # Restore normal columns after the figure section.
    set_section_columns(body.sectPr, restore_columns)

    return {
        "status": "success",
        "figure_body_position": figure_body_position,
        "caption_body_position": caption_body_position,
        "figure_section_columns": 1,
        "restored_columns": restore_columns,
        "reused_existing_caption_boundary": (
            existing_caption_boundary is not None
        ),
    }