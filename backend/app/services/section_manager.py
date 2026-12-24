
from copy import deepcopy

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from app.services.document_classifier import classify_document


def set_column_count(section_properties, count):
    """Set the number of columns in a Word section."""
    cols = section_properties.find(qn("w:cols"))

    if cols is None:
        cols = OxmlElement("w:cols")
        section_properties.append(cols)

    cols.set(qn("w:num"), str(count))


def find_main_content_start(document):
    """
    Find the first likely main-content heading.
    Prefer Introduction; otherwise use the first main heading
    appearing after the abstract/keyword area.
    """
    results = classify_document(document)

    for item in results:
        text = item["text"].strip().lower()

        if (
            item["role"] in ("main_heading", "subheading")
            and (
                text == "introduction"
                or text.endswith(" introduction")
                or text.startswith("1. introduction")
                or text.startswith("i. introduction")
            )
        ):
            return item["index"]

    abstract_index = -1

    for item in results:
        if item["role"] in ("abstract", "abstract_body", "keywords"):
            abstract_index = item["index"]

    if abstract_index >= 0:
        for item in results:
            if (
                item["index"] > abstract_index
                and item["role"] == "main_heading"
            ):
                return item["index"]

    return None


def apply_two_column_layout(document, start_index):
    """
    Keep content before start_index in one column
    and content from start_index onward in two columns.
    """
    paragraphs = document.paragraphs

    if start_index <= 0 or start_index >= len(paragraphs):
        raise ValueError("Invalid section boundary.")

    previous_paragraph = paragraphs[start_index - 1]
    previous_p = previous_paragraph._p

    # The paragraph before the target heading ends the first section.
    p_pr = previous_p.get_or_add_pPr()

    if p_pr.find(qn("w:sectPr")) is not None:
        raise ValueError(
            "A section break already exists at this location."
        )

    body = document._element.body
    final_sect_pr = body.sectPr

    # Preserve the existing page setup in both sections.
    first_section_sect_pr = deepcopy(final_sect_pr)

    # First section: one column.
    set_column_count(first_section_sect_pr, 1)

    # Second section: two columns.
    set_column_count(final_sect_pr, 2)

    # Attach the first section properties to the preceding paragraph.
    p_pr.append(first_section_sect_pr)

    return True


def manage_sections(document, columns=2):
    """
    Apply a one-column front matter and configurable
    multi-column main-content layout.
    """
    if columns not in (1, 2, 3):
        raise ValueError("Supported column counts are 1, 2, and 3.")

    if columns == 1:
        return {
            "status": "skipped",
            "message": "Single-column layout requires no section split."
        }

    start_index = find_main_content_start(document)

    if start_index is None:
        return {
            "status": "skipped",
            "message": "Could not safely identify the main-content boundary."
        }

    apply_two_column_layout(document, start_index)

    if columns != 2:
        set_column_count(document._element.body.sectPr, columns)

    return {
        "status": "success",
        "boundary_paragraph": start_index,
        "main_content_columns": columns
    }
