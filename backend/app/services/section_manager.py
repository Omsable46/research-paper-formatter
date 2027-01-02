
from copy import deepcopy

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from app.services.document_classifier import classify_document


def set_column_count(section_properties, count):
    """Set the number of columns in a Word section."""
    cols = section_properties.find(qn("w:cols"))

    if cols is None:
        cols = OxmlElement("w:cols")
        section_order = (
            "headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar",
            "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign",
            "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings",
        )
        ranks = {name: index for index, name in enumerate(section_order)}
        new_rank = ranks["cols"]
        for index, child in enumerate(section_properties):
            rank = ranks.get(child.tag.rsplit("}", 1)[-1])
            if rank is not None and rank > new_rank:
                section_properties.insert(index, cols)
                break
        else:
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


def get_section_properties_for_paragraph(document, paragraph_index):
    """
    Return the section properties governing the specified paragraph.

    A paragraph-level sectPr ends the section containing that paragraph.
    If no later paragraph-level boundary exists, body.sectPr governs it.
    """
    paragraphs = document.paragraphs

    if paragraph_index < 0 or paragraph_index >= len(paragraphs):
        raise ValueError("Invalid paragraph index.")

    for paragraph in paragraphs[paragraph_index:]:
        p_pr = paragraph._p.pPr

        if p_pr is None:
            continue

        section_properties = p_pr.find(qn("w:sectPr"))

        if section_properties is not None:
            return section_properties

    return document._element.body.sectPr


def get_column_count(section_properties):
    """Return the effective column count, defaulting to one."""
    if section_properties is None:
        return 1

    cols = section_properties.find(qn("w:cols"))

    if cols is None:
        return 1

    return int(cols.get(qn("w:num"), "1"))


def apply_two_column_layout(document, start_index):
    """
    Keep content before start_index in one column
    and content from start_index onward in two columns.
    Reuse an existing section break when present.
    """
    paragraphs = document.paragraphs

    if start_index <= 0 or start_index >= len(paragraphs):
        raise ValueError("Invalid section boundary.")

    previous_paragraph = paragraphs[start_index - 1]
    previous_p = previous_paragraph._p
    p_pr = previous_p.get_or_add_pPr()

    existing_sect_pr = p_pr.find(qn("w:sectPr"))
    final_sect_pr = document._element.body.sectPr

    if existing_sect_pr is not None:
        set_column_count(existing_sect_pr, 1)
        set_column_count(final_sect_pr, 2)
        return True

    first_section_sect_pr = deepcopy(final_sect_pr)

    set_column_count(first_section_sect_pr, 1)
    set_column_count(final_sect_pr, 2)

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

    # Check the section that already governs the main-content heading.
    # Do not create another section if its column count is already correct.
    existing_section = get_section_properties_for_paragraph(
        document,
        start_index,
    )
    existing_columns = get_column_count(existing_section)

    if existing_columns == columns:
        return {
            "status": "skipped",
            "boundary_paragraph": start_index,
            "main_content_columns": columns,
            "existing_columns": existing_columns,
            "message": "Existing main-content section already matches target columns.",
        }

    apply_two_column_layout(document, start_index)

    if columns != 2:
        set_column_count(document._element.body.sectPr, columns)

    return {
        "status": "success",
        "boundary_paragraph": start_index,
        "main_content_columns": columns
    }
