
import re
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, Inches


REFERENCE_HEADINGS = {
    "references",
    "bibliography",
    "works cited",
    "literature cited",
    "reference list",
    "references and notes",
}

REFERENCE_NUMBER_PATTERN = re.compile(
    r"^\s*\[(\d+)\]\s*"
)

DOI_PATTERN = re.compile(
    r"(?:https?://(?:dx\.)?doi\.org/|doi:\s*)"
    r"(10\.\d{4,9}/[^\s<>\"']+)",
    re.IGNORECASE
)

URL_PATTERN = re.compile(
    r"https?://[^\s<>\"']+",
    re.IGNORECASE
)


def clean_reference_text(text):
    """Normalise whitespace without changing reference wording."""
    return re.sub(r"\s+", " ", text).strip()


def is_reference_heading(text):
    """Identify common reference section headings."""
    cleaned = clean_reference_text(text).lower()

    cleaned = re.sub(
        r"^\d+(\.\d+)*\.?\s*",
        "",
        cleaned
    )

    return cleaned.strip(" .:-") in REFERENCE_HEADINGS


def detect_reference_number(text):
    """Extract a numbered reference label."""
    match = REFERENCE_NUMBER_PATTERN.match(text)

    if match:
        return int(match.group(1))

    return None


def extract_doi(text):
    """Extract DOI identifier from a reference."""
    match = DOI_PATTERN.search(text)

    if not match:
        return None

    return match.group(1).rstrip(".,;)")


def extract_urls(text):
    """Extract URLs from a reference."""
    urls = URL_PATTERN.findall(text)

    return [
        url.rstrip(".,;)")
        for url in urls
    ]


def get_font_information(paragraph):
    """Inspect font information from paragraph runs."""
    fonts = []

    for run in paragraph.runs:
        if not run.text.strip():
            continue

        fonts.append({
            "name": run.font.name,
            "size_pt": (
                run.font.size.pt
                if run.font.size else None
            ),
            "bold": run.bold,
            "italic": run.italic
        })

    return fonts


def get_paragraph_formatting(paragraph):
    """Inspect paragraph layout properties."""

    paragraph_format = paragraph.paragraph_format

    return {
        "alignment": (
            str(paragraph.alignment)
            if paragraph.alignment is not None
            else "DEFAULT"
        ),
        "left_indent_inches": (
            round(paragraph_format.left_indent.inches, 3)
            if paragraph_format.left_indent else None
        ),
        "first_line_indent_inches": (
            round(paragraph_format.first_line_indent.inches, 3)
            if paragraph_format.first_line_indent else None
        ),
        "right_indent_inches": (
            round(paragraph_format.right_indent.inches, 3)
            if paragraph_format.right_indent else None
        ),
        "space_before_pt": (
            paragraph_format.space_before.pt
            if paragraph_format.space_before else None
        ),
        "space_after_pt": (
            paragraph_format.space_after.pt
            if paragraph_format.space_after else None
        ),
        "line_spacing": paragraph_format.line_spacing
    }


def extract_reference_paragraphs(document):
    """Extract paragraphs belonging to the reference section."""

    references = []
    references_started = False

    for paragraph_index, paragraph in enumerate(document.paragraphs):

        text = clean_reference_text(paragraph.text)

        if not text:
            continue

        if is_reference_heading(text):
            references_started = True
            continue

        if not references_started:
            continue

        # Stop when a new major section begins.
        style_name = (
            paragraph.style.name.lower()
            if paragraph.style else ""
        )

        if style_name.startswith("heading"):
            break

        references.append({
            "paragraph_index": paragraph_index,
            "text": text,
            "paragraph": paragraph
        })

    return references


def analyse_references(document):
    """Analyse reference entries and their formatting."""

    extracted = extract_reference_paragraphs(document)

    results = []

    for item in extracted:

        paragraph = item["paragraph"]
        text = item["text"]

        reference_number = detect_reference_number(text)
        doi = extract_doi(text)
        urls = extract_urls(text)

        results.append({
            "paragraph_index": item["paragraph_index"],
            "number": reference_number,
            "text": text,
            "has_number": reference_number is not None,
            "doi": doi,
            "has_doi": doi is not None,
            "urls": urls,
            "has_url": bool(urls),
            "formatting": get_paragraph_formatting(paragraph),
            "fonts": get_font_information(paragraph)
        })

    numbered = [
        item for item in results
        if item["has_number"]
    ]

    doi_count = sum(
        1 for item in results
        if item["has_doi"]
    )

    url_count = sum(
        1 for item in results
        if item["has_url"]
    )

    return {
        "total_references": len(results),
        "numbered_references": len(numbered),
        "unnumbered_references": len(results) - len(numbered),
        "references_with_doi": doi_count,
        "references_with_url": url_count,
        "reference_style_hint": (
            "NUMBERED"
            if numbered and len(numbered) == len(results)
            else "MIXED_OR_UNNUMBERED"
        ),
        "references": results
    }


def analyse_references_from_file(file_path):
    """Load a DOCX and analyse its references."""

    document = Document(file_path)

    return analyse_references(document)


def resolve_reference_alignment(alignment):
    """Convert extracted alignment information into a Word alignment."""

    alignment_map = {
        "JUSTIFY": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "CENTER": WD_ALIGN_PARAGRAPH.CENTER,
        "LEFT": WD_ALIGN_PARAGRAPH.LEFT,
        "RIGHT": WD_ALIGN_PARAGRAPH.RIGHT
    }

    if isinstance(alignment, str):
        alignment_name = alignment.upper().split(" (")[0]
        return alignment_map.get(
            alignment_name,
            WD_ALIGN_PARAGRAPH.LEFT
        )

    return alignment



def format_reference_paragraphs(
    document,
    formatting_rules=None,
    font_name=None,
    font_size=None,
    alignment=None,
    left_indent_inches=None,
    first_line_indent_inches=None,
    space_after_pt=None
):
    """
    Apply journal-derived formatting to reference paragraphs.

    Missing template properties are left unchanged. Existing reference text,
    numbering, bold and italic properties are preserved.
    """

    rules = formatting_rules or {}

    # Use template values when available.
    # None means the template did not specify that property.
    font_name = rules.get("font_name") or font_name
    font_size = rules.get("font_size_pt") if rules.get("font_size_pt") is not None else font_size

    rule_alignment = rules.get("alignment")
    if rule_alignment is not None:
        alignment = rule_alignment

    if alignment is not None:
        alignment = resolve_reference_alignment(alignment)

    rule_left_indent = rules.get("left_indent_inches")
    if rule_left_indent is not None:
        left_indent_inches = rule_left_indent

    rule_first_line_indent = rules.get("first_line_indent_inches")
    if rule_first_line_indent is not None:
        first_line_indent_inches = rule_first_line_indent

    rule_space_after = rules.get("space_after_pt")
    if rule_space_after is not None:
        space_after_pt = rule_space_after

    extracted = extract_reference_paragraphs(document)

    formatted = []

    for item in extracted:
        paragraph = item["paragraph"]

        if alignment is not None:
            paragraph.alignment = alignment

        if left_indent_inches is not None:
            paragraph.paragraph_format.left_indent = Inches(
                left_indent_inches
            )

        if first_line_indent_inches is not None:
            paragraph.paragraph_format.first_line_indent = Inches(
                first_line_indent_inches
            )

        if space_after_pt is not None:
            paragraph.paragraph_format.space_after = Pt(space_after_pt)

        # Preserve existing bold and italic properties.
        for run in paragraph.runs:
            if font_name:
                run.font.name = font_name
            if font_size is not None:
                run.font.size = Pt(font_size)

        formatted.append(item["paragraph_index"])

    return {
        "formatted_references": len(formatted),
        "formatted_indices": formatted,
        "applied_rules": {
            "font_name": font_name,
            "font_size_pt": font_size,
            "alignment": str(alignment) if alignment is not None else None,
            "left_indent_inches": left_indent_inches,
            "first_line_indent_inches": first_line_indent_inches,
            "space_after_pt": space_after_pt
        }
    }



def format_references_from_file(
    input_path,
    output_path,
    formatting_rules=None
):
    """Format references using extracted journal rules."""

    document = Document(input_path)

    report = format_reference_paragraphs(
        document,
        formatting_rules=formatting_rules
    )

    document.save(output_path)

    report["output_file"] = str(output_path)

    return report
