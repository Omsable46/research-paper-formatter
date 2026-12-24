import re
from io import BytesIO
from docx import Document


SECTION_NAMES = {
    "abstract": ["abstract"],
    "introduction": ["introduction"],
    "literature_review": [
        "literature review",
        "related work",
        "background"
    ],
    "methodology": [
        "methodology",
        "methods",
        "materials and methods",
        "research methodology"
    ],
    "results": ["results", "findings"],
    "discussion": ["discussion"],
    "conclusion": [
        "conclusion",
        "conclusions",
        "concluding remarks"
    ],
    "acknowledgements": [
        "acknowledgements",
        "acknowledgments"
    ],
    "references": [
        "references",
        "bibliography",
        "works cited"
    ]
}


def clean_text(text):
    return re.sub(r"\s+", " ", text).strip()


def normalise_heading(text):
    text = clean_text(text).lower()

    # Remove common section numbering:
    # 1. Introduction, 2.1 Methods, etc.
    text = re.sub(
        r"^\s*(\d+(\.\d+)*\.?\s*)",
        "",
        text
    )

    return text.strip(" .:-")


def identify_section(text):
    heading = normalise_heading(text)

    for section, names in SECTION_NAMES.items():
        if heading in names:
            return section

    return None


def is_heading(paragraph):
    style_name = paragraph.style.name.lower()

    if style_name.startswith("heading"):
        return True

    text = clean_text(paragraph.text)

    if not text or len(text) > 180:
        return False

    if identify_section(text):
        return True

    # Detect numbered headings such as 1, 1.1 or 2.3.1
    if re.match(r"^\d+(\.\d+)*\.?\s+\S+", text):
        return True

    return False


def analyse_manuscript(file_bytes):
    document = Document(BytesIO(file_bytes))

    paragraphs = []

    for paragraph in document.paragraphs:
        text = clean_text(paragraph.text)

        if text:
            paragraphs.append({
                "text": text,
                "style": paragraph.style.name,
                "is_heading": is_heading(paragraph)
            })

    full_text = "\n".join(
        paragraph["text"] for paragraph in paragraphs
    )

    # Identify title: first non-empty paragraph
    title = paragraphs[0]["text"] if paragraphs else None

    # Identify headings and sections
    headings = []
    sections = []

    for index, paragraph in enumerate(paragraphs):
        if paragraph["is_heading"]:
            heading_text = paragraph["text"]
            section_type = identify_section(heading_text)

            heading_data = {
                "text": heading_text,
                "style": paragraph["style"],
                "section_type": section_type,
                "paragraph_index": index
            }

            headings.append(heading_data)

            if section_type:
                sections.append(heading_data)

    # Extract abstract
    abstract = None
    abstract_started = False
    abstract_parts = []

    for paragraph in paragraphs:
        text = paragraph["text"]
        section_type = identify_section(text)

        if section_type == "abstract":
            abstract_started = True
            continue

        if abstract_started and paragraph["is_heading"]:
            break

        if abstract_started:
            abstract_parts.append(text)

    if abstract_parts:
        abstract = " ".join(abstract_parts)

    # Extract keywords
    keywords = []

    for paragraph in paragraphs:
        match = re.match(
            r"^\s*(keywords?|index terms)\s*[:\-]\s*(.+)$",
            paragraph["text"],
            re.IGNORECASE
        )

        if match:
            keywords = [
                item.strip()
                for item in re.split(
                    r"[,;]",
                    match.group(2)
                )
                if item.strip()
            ]
            break

    # Extract references
    references = []
    references_started = False

    for paragraph in paragraphs:
        text = paragraph["text"]
        section_type = identify_section(text)

        if section_type == "references":
            references_started = True
            continue

        if references_started:
            if paragraph["is_heading"]:
                break

            references.append(text)

    # Analyse tables
    tables = []

    for index, table in enumerate(document.tables, start=1):
        tables.append({
            "table_number": index,
            "rows": len(table.rows),
            "columns": len(table.columns)
        })

    # Count embedded images
    figure_count = len(document.inline_shapes)

    # Basic manuscript statistics
    word_count = len(re.findall(r"\b[\w'-]+\b", full_text))
    character_count = len(full_text)

    return {
        "document_type": "DOCX",
        "title": title,
        "abstract": abstract,
        "keywords": keywords,
        "headings": headings,
        "sections": sections,
        "references": references,
        "tables": tables,
        "statistics": {
            "paragraph_count": len(paragraphs),
            "word_count": word_count,
            "character_count": character_count,
            "heading_count": len(headings),
            "reference_count": len(references),
            "table_count": len(tables),
            "figure_count": figure_count
        },
        "analysis_notes": [
            "Title is provisionally identified from the first non-empty paragraph.",
            "Author names and affiliations are not yet reliably separated.",
            "References are extracted as paragraphs, not bibliographically verified.",
            "Figures count embedded inline images; floating images may not be included."
        ]
    }