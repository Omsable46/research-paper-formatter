import re
from io import BytesIO
from collections import Counter
from docx import Document


REFERENCE_HEADINGS = {
    "references",
    "bibliography",
    "works cited",
    "literature cited",
    "reference list",
    "references and notes",
}


def find_reference_section(document):
    for index, paragraph in enumerate(document.paragraphs):
        text = paragraph.text.strip().lower().strip(" .:-")

        if text in REFERENCE_HEADINGS:
            return index

    return None


def get_font_size(paragraph):
    sizes = []

    for run in paragraph.runs:
        if run.text.strip() and run.font.size:
            sizes.append(round(run.font.size.pt, 2))

    return sizes


def get_font_name(paragraph):
    fonts = []

    for run in paragraph.runs:
        if run.text.strip() and run.font.name:
            fonts.append(run.font.name)

    return fonts


def analyse_reference_template(file_source):
    if isinstance(file_source, bytes):
        document = Document(BytesIO(file_source))
    else:
        document = Document(file_source)

    heading_index = find_reference_section(document)

    if heading_index is None:
        return {
            "success": False,
            "error": "Reference section not found."
        }

    reference_paragraphs = []
    numbered_count = 0

    for paragraph in document.paragraphs[heading_index + 1:]:

        text = paragraph.text.strip()

        if not text:
            continue

        style_name = paragraph.style.name.lower() if paragraph.style else ""
        if style_name.startswith("heading") and reference_paragraphs:
            break

        reference_paragraphs.append(paragraph)
        if re.match(r"^\s*(?:\[\d+\]|\d+[.)])\s*", text):
            numbered_count += 1

        if len(reference_paragraphs) >= 20:
            break

    if not reference_paragraphs:
        return {
            "success": False,
            "error": "No reference entries found."
        }

    alignments = Counter()
    font_names = Counter()
    font_sizes = Counter()

    left_indents = []
    first_line_indents = []
    space_after = []

    italic_usage = 0

    for paragraph in reference_paragraphs:

        alignments[str(paragraph.alignment)] += 1

        for font in get_font_name(paragraph):
            font_names[font] += 1

        for size in get_font_size(paragraph):
            font_sizes[size] += 1

        pf = paragraph.paragraph_format

        if pf.left_indent is not None:
            left_indents.append(
                round(pf.left_indent.inches, 3)
            )

        if pf.first_line_indent is not None:
            first_line_indents.append(
                round(pf.first_line_indent.inches, 3)
            )

        if pf.space_after is not None:
            space_after.append(
                round(pf.space_after.pt, 2)
            )

        if any(run.italic for run in paragraph.runs):
            italic_usage += 1

    def most_common(counter, default=None):
        return counter.most_common(1)[0][0] if counter else default

    return {
        "success": True,
        "reference_count_analysed": len(reference_paragraphs),
        "formatting_rules": {
            "font_name": most_common(font_names),
            "font_size_pt": most_common(font_sizes),
            "alignment": most_common(alignments),
            "left_indent_inches": (
                round(sum(left_indents) / len(left_indents), 3)
                if left_indents else None
            ),
            "first_line_indent_inches": (
                round(sum(first_line_indents) / len(first_line_indents), 3)
                if first_line_indents else None
            ),
            "space_after_pt": (
                round(sum(space_after) / len(space_after), 2)
                if space_after else None
            ),
            "italic_reference_count": italic_usage,
            "numbering_style": (
                "NUMBERED"
                if numbered_count == len(reference_paragraphs)
                else "MIXED"
                if numbered_count
                else "AUTHOR_DATE_OR_UNNUMBERED"
            )
        }
    }
