
from copy import deepcopy

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph


def set_section_columns(section_properties, columns):
    """Set the number of columns in section properties."""

    cols = section_properties.find(qn("w:cols"))

    if cols is None:
        cols = OxmlElement("w:cols")
        section_properties.append(cols)

    cols.set(qn("w:num"), str(columns))


def set_continuous_section(section_properties):
    """Set the section break type to continuous."""

    section_type = section_properties.find(qn("w:type"))

    if section_type is None:
        section_type = OxmlElement("w:type")
        section_properties.insert(0, section_type)

    section_type.set(qn("w:val"), "continuous")


def add_section_boundary_after(document, paragraph, columns):
    """
    End the current section after a paragraph.

    The new section starts with the following document element.
    Existing page dimensions and margins are preserved.
    """

    paragraph_properties = paragraph._p.get_or_add_pPr()

    if paragraph_properties.find(qn("w:sectPr")) is not None:
        raise ValueError(
            "A section break already exists after this paragraph."
        )

    body = document._element.body
    final_section_properties = body.sectPr

    # Clone the current final section settings.
    new_section_properties = deepcopy(
        final_section_properties
    )

    set_section_columns(
        new_section_properties,
        columns
    )

    set_continuous_section(
        new_section_properties
    )

    # Attach the section properties to this paragraph.
    paragraph_properties.append(
        new_section_properties
    )


def apply_adaptive_figure_layout(
    document,
    figure_body_position,
    caption_body_position,
    restore_columns=2
):
    """
    Place an inline figure and its caption in a
    temporary one-column continuous section.

    Layout:
    1. Content before figure: restore_columns
    2. Figure and caption: one column
    3. Content after caption: restore_columns

    This function modifies the supplied document.
    Always test on a copy.
    """

    body = document._element.body
    elements = list(body.iterchildren())

    if not (
        0 <= figure_body_position < len(elements)
        and 0 <= caption_body_position < len(elements)
    ):
        raise IndexError("Invalid document body position.")

    if caption_body_position <= figure_body_position:
        raise ValueError(
            "Caption must appear after the figure."
        )

    figure_element = elements[figure_body_position]
    caption_element = elements[caption_body_position]

    if not figure_element.tag.endswith("}p"):
        raise ValueError("Figure must be inside a paragraph.")

    if not caption_element.tag.endswith("}p"):
        raise ValueError("Caption must be a paragraph.")

    figure_paragraph = Paragraph(
        figure_element,
        document
    )

    caption_paragraph = Paragraph(
        caption_element,
        document
    )

    # Confirm that the target paragraph contains an image.
    if not (
        figure_element.xpath(".//wp:inline//a:blip")
        or figure_element.xpath(".//wp:anchor//a:blip")
    ):
        raise ValueError(
            "No embedded image found at the specified position."
        )

    if figure_paragraph._p.get_or_add_pPr().find(
        qn("w:sectPr")
    ) is not None:
        raise ValueError(
            "Figure paragraph already has a section boundary."
        )

    if caption_paragraph._p.get_or_add_pPr().find(
        qn("w:sectPr")
    ) is not None:
        raise ValueError(
            "Caption paragraph already has a section boundary."
        )

    # Keep the figure paragraph and caption together
    # where Word's pagination engine allows it.
    figure_paragraph.paragraph_format.keep_with_next = True

    # Boundary 1:
    # End the preceding two-column section before the figure.
    add_section_boundary_after(
        document,
        Paragraph(elements[figure_body_position - 1], document),
        columns=restore_columns
    )

    # Boundary 2:
    # End the one-column section after the caption.
    add_section_boundary_after(
        document,
        caption_paragraph,
        columns=1
    )

    # Final section:
    # Restore the normal two-column layout.
    set_section_columns(
        body.sectPr,
        restore_columns
    )

    return {
        "status": "success",
        "figure_body_position": figure_body_position,
        "caption_body_position": caption_body_position,
        "figure_section_columns": 1,
        "restored_columns": restore_columns
    }
