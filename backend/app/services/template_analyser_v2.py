
from io import BytesIO
from collections import Counter
from statistics import median
import re

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


def get_column_count(section):
    cols = section._sectPr.xpath("./w:cols")
    if not cols:
        return 1
    count = cols[0].get(qn("w:num"))
    return int(count) if count else 1


def get_alignment(paragraph):
    mapping = {
        WD_ALIGN_PARAGRAPH.LEFT: "left",
        WD_ALIGN_PARAGRAPH.CENTER: "center",
        WD_ALIGN_PARAGRAPH.RIGHT: "right",
        WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
    }
    return mapping.get(paragraph.alignment, "default")


def extract_run_formatting(paragraph):
    runs = []
    for run in paragraph.runs:
        if not run.text.strip():
            continue
        runs.append({
            "text": run.text[:120],
            "font": run.font.name,
            "font_size_pt": round(run.font.size.pt, 2) if run.font.size else None,
            "bold": run.bold,
            "italic": run.italic,
            "underline": run.underline,
            "superscript": run.font.superscript,
            "subscript": run.font.subscript,
        })
    return runs


def classify_paragraph(text, alignment, runs):
    clean = " ".join(text.split())
    lower = clean.lower()

    if not clean:
        return "empty"
    if re.match(r"^abstract\s*[-—:]", lower):
        return "abstract"
    if re.match(r"^(index terms|keywords)\s*[-—:]", lower):
        return "keywords"
    if lower in {"references", "bibliography", "works cited"}:
        return "references_heading"
    if re.match(r"^\[\d+\]", clean):
        return "reference"
    if re.match(r"^\d+(\.\d+)*\.?\s+[A-Z]", clean):
        return "numbered_heading"
    if re.match(r"^[IVX]+\.\s+[A-Z]", clean):
        return "main_heading"

    sizes = [
        run["font_size_pt"]
        for run in runs
        if run["font_size_pt"] is not None
    ]

    if alignment == "center" and len(clean) < 180:
        if sizes and max(sizes) >= 16:
            return "title"
        if sizes and max(sizes) <= 12:
            return "centered_metadata"

    if len(clean) < 100 and runs:
        if all(run["bold"] is True for run in runs):
            return "subheading"

    return "body"


def extract_header_footer(section):
    def extract(container):
        paragraphs = []
        for paragraph in container.paragraphs:
            text = paragraph.text.strip()
            if text:
                paragraphs.append({
                    "text": text,
                    "alignment": get_alignment(paragraph),
                    "style": paragraph.style.name,
                })
        return paragraphs

    return {
        "header": {
            "different_first_page": section.different_first_page_header_footer,
            "is_linked_to_previous": section.header.is_linked_to_previous,
            "paragraphs": extract(section.header),
        },
        "footer": {
            "is_linked_to_previous": section.footer.is_linked_to_previous,
            "paragraphs": extract(section.footer),
        },
        "first_page_header": extract(section.first_page_header),
        "first_page_footer": extract(section.first_page_footer),
    }


def extract_page_number_fields(document):
    fields = []
    for index, paragraph in enumerate(document.paragraphs):
        xml = paragraph._p.xml
        if "PAGE" in xml or "NUMPAGES" in xml:
            fields.append({
                "paragraph_index": index,
                "contains_page_number": "PAGE" in xml,
                "contains_total_pages": "NUMPAGES" in xml,
            })
    return fields


def extract_table_profiles(document):
    results = []
    for index, table in enumerate(document.tables, start=1):
        results.append({
            "table_number": index,
            "rows": len(table.rows),
            "columns": len(table.columns),
            "style": table.style.name if table.style else None,
            "first_row": [
                cell.text.strip()[:100]
                for cell in table.rows[0].cells
            ] if table.rows else [],
        })
    return results


def extract_image_profiles(document):
    results = []
    for index, shape in enumerate(document.inline_shapes, start=1):
        results.append({
            "image_number": index,
            "width_inches": round(shape.width.inches, 3),
            "height_inches": round(shape.height.inches, 3),
        })
    return results


def extract_end_matter(document):
    labels = {
        "acknowledgement": ["acknowledgement", "acknowledgment"],
        "funding": ["funding", "financial support"],
        "conflict_of_interest": [
            "conflict of interest",
            "competing interests",
        ],
        "data_availability": [
            "data availability",
            "availability of data",
        ],
        "author_contributions": [
            "author contributions",
            "credit authorship",
        ],
        "ethics": ["ethics statement", "ethical approval"],
        "biography": ["author biography", "biographies"],
        "supplementary": ["supplementary material"],
    }

    found = {}
    for index, paragraph in enumerate(document.paragraphs):
        text = " ".join(paragraph.text.split()).lower().strip(" .:-")
        for role, names in labels.items():
            if text in names:
                found.setdefault(role, []).append(index)

    return found


def analyse_journal_template_v2(file_bytes: bytes):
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
            "header_footer": extract_header_footer(section),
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
                runs,
            ),
            "alignment": get_alignment(paragraph),
            "font": Counter(fonts).most_common(1)[0][0] if fonts else None,
            "font_size_pt": round(median(sizes), 2) if sizes else None,
            "bold": any(run["bold"] is True for run in runs) if runs else None,
            "italic": any(run["italic"] is True for run in runs) if runs else None,
            "runs": runs,
        })

    role_data = {}

    for paragraph in paragraph_profiles:
        role = paragraph["role"]
        role_data.setdefault(role, {
            "font_sizes": [],
            "fonts": [],
            "alignments": [],
        })

        if paragraph["font_size_pt"] is not None:
            role_data[role]["font_sizes"].append(paragraph["font_size_pt"])
        if paragraph["font"]:
            role_data[role]["fonts"].append(paragraph["font"])

        role_data[role]["alignments"].append(paragraph["alignment"])

    role_rules = {}

    for role, values in role_data.items():
        role_rules[role] = {
            "font_size_pt": (
                round(median(values["font_sizes"]), 2)
                if values["font_sizes"] else None
            ),
            "font": (
                Counter(values["fonts"]).most_common(1)[0][0]
                if values["fonts"] else None
            ),
            "alignment": (
                Counter(values["alignments"]).most_common(1)[0][0]
                if values["alignments"] else "default"
            ),
            "sample_count": len(values["alignments"]),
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
            "inline_figure_count": len(document.inline_shapes),
        },
        "headers_footers": [
            section["header_footer"] for section in sections
        ],
        "page_number_fields": extract_page_number_fields(document),
        "tables": extract_table_profiles(document),
        "figures": extract_image_profiles(document),
        "end_matter": extract_end_matter(document),
    }
