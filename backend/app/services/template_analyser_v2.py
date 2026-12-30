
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

def get_column_geometry(section):
    """
    Extract column count, spacing and explicit column widths.

    Word stores column spacing and widths in twips.
    1440 twips = 1 inch.
    """

    cols_elements = section._sectPr.xpath("./w:cols")

    if not cols_elements:
        return {
            "columns": 1,
            "column_spacing_inches": None,
            "column_widths_inches": None,
            "column_geometry_source": "default_single_column",
        }

    cols = cols_elements[0]

    count_value = cols.get(qn("w:num"))
    columns = int(count_value) if count_value else 1

    # A single-column layout has no inter-column spacing.
    spacing_value = (
        cols.get(qn("w:space"))
        if columns > 1
        else None
    )

    column_spacing = (
        round(int(spacing_value) / 1440, 3)
        if spacing_value is not None
        else None
    )

    explicit_widths = []

    for column in cols.findall(qn("w:col")):
        width_value = column.get(qn("w:w"))

        if width_value is None:
            explicit_widths = []
            break

        explicit_widths.append(
            round(int(width_value) / 1440, 3)
        )

    column_widths = (
        explicit_widths
        if len(explicit_widths) == columns
        else None
    )

    if columns == 1:
        source = "default_single_column"
    elif column_spacing is not None or column_widths is not None:
        source = "explicit_ooxml"
    else:
        source = "partially_or_fully_implicit"

    return {
        "columns": columns,
        "column_spacing_inches": column_spacing,
        "column_widths_inches": column_widths,
        "column_geometry_source": source,
    }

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



def classify_paragraph(text, alignment, runs, style_name=None):
    """Classify paragraphs using semantic text, Word styles and formatting."""

    clean = " ".join(text.split())
    lower = clean.lower()
    style = (style_name or "").strip().lower()

    if not clean:
        return "empty"

    # ---------------------------------------------------------
    # 1. Strong semantic patterns take priority
    # ---------------------------------------------------------

    if re.match(r"^(abstract|summary)\s*[-—:]?\s*$", lower):
        return "abstract"

    if re.match(r"^(abstract|summary)\s*[-—:]", lower):
        return "abstract"

    if re.match(r"^(index terms|keywords|keyword)\s*[-—:]", lower):
        return "keywords"

    if lower.strip(" .:-") in {
        "references",
        "bibliography",
        "works cited",
        "literature cited",
    }:
        return "references_heading"

    if re.match(
        r"^(figure|fig\.?)\s*[IVXLCDM\d]+[\s.:)\-]",
        clean,
        re.IGNORECASE
    ):
        return "caption"

    if re.match(
        r"^table\s*[IVXLCDM\d]+[\s.:)\-]",
        clean,
        re.IGNORECASE
    ):
        return "caption"

    if re.match(r"^\[\d+\]", clean):
        return "reference"

    # ---------------------------------------------------------
    # 2. Specific style mappings
    # ---------------------------------------------------------

    style_roles = {
        "title_text": "title",
        "title": "title",

        "authors_name": "author_metadata",
        "author": "author_metadata",
        "authors_aff": "author_or_affiliation",
        "member": "author_or_affiliation",

        "abstract": "abstract",

        "figure_no": "caption",
        "table_no": "caption",
        "table title": "caption",

        "section_heading": "main_heading",
        "heading 1": "main_heading",
        "iro heading": "main_heading",

        "subsection_heading": "subheading",
        "heading 2": "subheading",
        "heading 3": "subheading",

        "references": "reference",
    }

    if style in style_roles:
        return style_roles[style]

    # Figure Caption is ambiguous in some templates.
    # Do not classify biography text as a figure caption.
    if style == "figure caption":
        if re.match(r"^(figure|fig\.?)\s*\d+", clean, re.IGNORECASE):
            return "caption"
        return "subheading" if len(clean) < 100 else "body"

    # Reference Head is used for several end-matter headings.
    # Only actual references headings receive that role.
    if style == "reference head":
        if lower.strip(" .:-") in {
            "references",
            "bibliography",
            "works cited",
            "literature cited",
        }:
            return "references_heading"
        return "main_heading"


    # ---------------------------------------------------------
    # 3. Numbered and lettered heading hierarchy
    # ---------------------------------------------------------

    # Lettered subsection labels can overlap with Roman numerals.
    # Use italic formatting to distinguish labels such as C. and D.
    lettered = re.match(r"^([A-Z])\.\s+\S", clean)

    if lettered:
        marker = lettered.group(1)
        is_italic = any(
            run.get("italic") is True for run in runs
        )

        roman_markers = {"I", "V", "X", "L", "C", "D", "M"}

        if marker not in roman_markers or is_italic:
            return "subheading"

    # Numbered subsection headings
    if re.match(r"^\d+\.\d+(\.\d+)*\.?\s+", clean):
        return "subheading"

    # Numbered main headings
    if re.match(r"^\d+\.?\s+[A-Z]", clean):
        return "main_heading"

    # Roman numeral main headings
    if re.match(r"^[IVXLCDM]+\.\s+[A-Z]", clean):
        return "main_heading"


    # ---------------------------------------------------------
    # 4. Author and affiliation clues
    # ---------------------------------------------------------

    if re.match(r"^(e-?mail|correspondence)\s*:", lower):
        return "author_or_affiliation"

    if "@" in clean and len(clean) < 180:
        return "author_or_affiliation"

    if (
        len(clean) < 220
        and re.search(
            r"\b(department|institute|university|college|faculty|school)\b",
            lower
        )
    ):
        return "author_or_affiliation"

    # ---------------------------------------------------------
    # 5. Formatting-based classification
    # ---------------------------------------------------------

    sizes = [
        run["font_size_pt"]
        for run in runs
        if run.get("font_size_pt") is not None
    ]

    # Large centered text is a likely title.
    if alignment == "center" and len(clean) < 180:
        if sizes and max(sizes) >= 16:
            return "title"

    # Bold, short author names are common in title metadata.
    if (
        len(clean) < 140
        and runs
        and all(run.get("bold") is True for run in runs)
        and sizes
        and max(sizes) >= 14
    ):
        return "author_metadata"

    if alignment == "center" and len(clean) < 180:
        if sizes and max(sizes) <= 12:
            return "centered_metadata"

    if len(clean) < 100 and runs:
        if all(run.get("bold") is True for run in runs):
            return "subheading"

    # Italic lettered subsection labels.
    if re.match(r"^[A-Z]\.\s+", clean) and any(
        run.get("italic") is True for run in runs
    ):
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

def _get_paragraph_section_map(document):
    """
    Map original top-level paragraph indices to Word sections.

    A paragraph containing w:sectPr ends the current section.
    The following paragraph belongs to the next section.
    """

    paragraph_sections = {}
    section_boundaries = []

    body = document._element.body

    paragraph_index = 0
    current_section = 1
    section_start = 0

    for element in body.iterchildren():

        if not element.tag.endswith("}p"):
            continue

        paragraph_sections[paragraph_index] = current_section

        ppr = element.find(qn("w:pPr"))

        section_break = (
            ppr.find(qn("w:sectPr"))
            if ppr is not None
            else None
        )

        if section_break is not None:
            section_boundaries.append({
                "section": current_section,
                "start_paragraph": section_start,
                "end_paragraph": paragraph_index,
            })

            current_section += 1
            section_start = paragraph_index + 1

        paragraph_index += 1

    if paragraph_index > section_start:
        section_boundaries.append({
            "section": current_section,
            "start_paragraph": section_start,
            "end_paragraph": paragraph_index - 1,
        })

    return paragraph_sections, section_boundaries

def analyse_journal_template_v2(file_bytes: bytes):
    document = Document(BytesIO(file_bytes))

    sections = []

    for index, section in enumerate(document.sections):
        column_geometry = get_column_geometry(section)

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
            "columns": column_geometry["columns"],
            "column_spacing_inches": (
                column_geometry["column_spacing_inches"]
            ),
            "column_widths_inches": (
                column_geometry["column_widths_inches"]
            ),
            "column_geometry_source": (
                column_geometry["column_geometry_source"]
            ),
            "header_footer": extract_header_footer(section),
        })

    paragraph_profiles = []
    paragraph_section_map, section_ranges = (
        _get_paragraph_section_map(document)
    )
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
            "section": paragraph_section_map.get(index),
            "text_sample": text[:200],
            "word_style": paragraph.style.name,
            "role": classify_paragraph(
                text,
                get_alignment(paragraph),
                runs,
                paragraph.style.name,
            ),
            "alignment": get_alignment(paragraph),
            "font": Counter(fonts).most_common(1)[0][0] if fonts else None,
            "font_size_pt": round(median(sizes), 2) if sizes else None,
            "bold": any(run["bold"] is True for run in runs) if runs else None,
            "italic": any(run["italic"] is True for run in runs) if runs else None,
            "runs": runs,
        })

    # ---------------------------------------------------------
    # Refine author metadata using front-matter context
    # ---------------------------------------------------------

    front_matter_started = False

    front_matter_stop_roles = {
        "abstract",
        "keywords",
        "main_heading",
        "references_heading",
    }

    affiliation_terms = (
        "department",
        "institute",
        "university",
        "college",
        "faculty",
        "school",
        "organization",
        "institution",
    )

    for profile in paragraph_profiles:

        role = profile["role"]
        text = profile["text_sample"].strip()
        lower_text = text.lower()

        if role == "title":
            front_matter_started = True
            continue

        if not front_matter_started:
            continue

        if role in front_matter_stop_roles:
            break

        if (
            role == "centered_metadata"
            and any(term in lower_text for term in affiliation_terms)
        ):
            profile["role"] = "author_or_affiliation"
            continue

        if (
            not text
            or "@" in text
            or any(term in lower_text for term in affiliation_terms)
        ):
            continue

        runs = profile["runs"]

        has_superscript = any(
            run.get("superscript") is True for run in runs
        )

        is_bold_author_line = (
            profile["bold"] is True
            and profile["font_size_pt"] is not None
            and 10 <= profile["font_size_pt"] <= 14
        )

        if has_superscript or is_bold_author_line:
            profile["role"] = "author_metadata"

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
            "section_ranges": section_ranges,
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
