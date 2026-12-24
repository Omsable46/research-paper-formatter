
from io import BytesIO
from statistics import median
import re

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH


def get_column_count(section):
    """Read the number of columns in a Word section."""
    cols = section._sectPr.xpath("./w:cols")

    if not cols:
        return 1

    count = cols[0].get(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}num"
    )

    return int(count) if count else 1


def get_alignment(paragraph):
    alignment = paragraph.alignment

    mapping = {
        WD_ALIGN_PARAGRAPH.LEFT: "left",
        WD_ALIGN_PARAGRAPH.CENTER: "center",
        WD_ALIGN_PARAGRAPH.RIGHT: "right",
        WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
    }

    return mapping.get(alignment, "default")


def extract_run_formatting(paragraph):
    """Capture formatting applied directly to individual text runs."""
    runs = []

    for run in paragraph.runs:
        if not run.text.strip():
            continue

        runs.append({
            "text": run.text[:120],
            "font": run.font.name,
            "font_size_pt": (
                round(run.font.size.pt, 2)
                if run.font.size else None
            ),
            "bold": run.bold,
            "italic": run.italic,
            "underline": run.underline,
            "superscript": run.font.superscript,
            "subscript": run.font.subscript,
        })

    return runs


def classify_paragraph(text, alignment, runs):
    """Infer a paragraph's likely purpose without changing its content."""

    clean = " ".join(text.split())
    lower = clean.lower()

    if not clean:
        return "empty"

    if re.match(r"^abstract\s*[-—:]", lower):
        return "abstract"

    if re.match(r"^(index terms|keywords)\s*[-—:]", lower):
        return "keywords"

    if re.match(r"^(references|bibliography)\s*$", lower):
        return "references_heading"

    if re.match(r"^\[\d+\]", clean):
        return "reference"

    if re.match(r"^\d+(\.\d+)*\s+[A-Z]", clean):
        return "numbered_heading"

    if re.match(r"^[IVX]+\.\s+[A-Z]", clean):
        return "main_heading"

    if alignment == "center" and len(clean) < 180:
        sizes = [
            run["font_size_pt"]
            for run in runs
            if run["font_size_pt"] is not None
        ]

        if sizes and max(sizes) >= 16:
            return "title"

        if sizes and max(sizes) <= 12:
            return "centered_metadata"

    if len(clean) < 100 and runs:
        if all(run["bold"] is True for run in runs):
            return "subheading"

    return "body"


def analyse_journal_template_v2(file_bytes: bytes):
    """Extract page, section, paragraph and run-level formatting."""

    document = Document(BytesIO(file_bytes))

    sections = []

    for index, section in enumerate(document.sections):
        sections.append({
            "section": index + 1,
            "width_inches": round(section.page_width.inches, 3),
            "height_inches": round(section.page_height.inches, 3),
            "orientation": (
                "landscape"
                if section.page_width > section.page_height
                else "portrait"
            ),
            "margins_inches": {
                "top": round(section.top_margin.inches, 3),
                "bottom": round(section.bottom_margin.inches, 3),
                "left": round(section.left_margin.inches, 3),
                "right": round(section.right_margin.inches, 3),
            },
            "columns": get_column_count(section),
        })

    paragraph_profiles = []

    for index, paragraph in enumerate(document.paragraphs):
        text = paragraph.text.strip()

        if not text:
            continue

        runs = extract_run_formatting(paragraph)

        sizes = [
            run["font_size_pt"]
            for run in runs
            if run["font_size_pt"] is not None
        ]

        fonts = [
            run["font"]
            for run in runs
            if run["font"]
        ]

        paragraph_profiles.append({
            "index": index,
            "text_sample": text[:200],
            "word_style": paragraph.style.name,
            "role": classify_paragraph(
                text,
                get_alignment(paragraph),
                runs
            ),
            "alignment": get_alignment(paragraph),
            "font": max(set(fonts), key=fonts.count) if fonts else None,
            "font_size_pt": (
                round(median(sizes), 2) if sizes else None
            ),
            "bold": (
                any(run["bold"] is True for run in runs)
                if runs else None
            ),
            "italic": (
                any(run["italic"] is True for run in runs)
                if runs else None
            ),
            "runs": runs,
        })

    role_rules = {}

    for paragraph in paragraph_profiles:
        role = paragraph["role"]

        role_rules.setdefault(role, {
            "font_sizes": [],
            "fonts": [],
            "alignments": [],
        })

        if paragraph["font_size_pt"] is not None:
            role_rules[role]["font_sizes"].append(
                paragraph["font_size_pt"]
            )

        if paragraph["font"]:
            role_rules[role]["fonts"].append(paragraph["font"])

        role_rules[role]["alignments"].append(
            paragraph["alignment"]
        )

    # Summarise the most frequently observed settings per role.
    for role, values in role_rules.items():
        sizes = values["font_sizes"]
        fonts = values["fonts"]
        alignments = values["alignments"]

        role_rules[role] = {
            "font_size_pt": (
                round(median(sizes), 2) if sizes else None
            ),
            "font": max(set(fonts), key=fonts.count) if fonts else None,
            "alignment": (
                max(set(alignments), key=alignments.count)
                if alignments else "default"
            ),
            "sample_count": len(alignments),
        }

    return {
        "page": {
            "sections": sections,
        },
        "paragraph_profiles": paragraph_profiles,
        "role_rules": role_rules,
        "document_statistics": {
            "paragraph_count": len(document.paragraphs),
            "table_count": len(document.tables),
            "section_count": len(document.sections),
        },
    }
