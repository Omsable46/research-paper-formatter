import re
from io import BytesIO
from docx import Document
from docx.oxml.ns import qn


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
    "appendix": ["appendix", "appendices", "supplementary material"],
    "funding": ["funding", "funding statement"],
    "ethics": ["ethics", "ethical approval", "ethics statement"],
    "data_availability": ["data availability", "data availability statement"],
    "conflict_of_interest": [
        "conflict of interest",
        "conflicts of interest",
        "competing interests",
        "declaration of competing interest",
    ],
    "author_contributions": ["author contributions", "contributions"],
    "abbreviations": ["abbreviations", "list of abbreviations"],
    "references": [
        "references",
        "bibliography",
        "works cited",
        "literature cited",
        "reference list",
        "references and notes",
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

    # Analyse tables, including nested tables.
    tables = []

    def add_table(table):
        tables.append({
            "table_number": len(tables) + 1,
            "rows": len(table.rows),
            "columns": len(table.columns)
        })
        for row in table.rows:
            for cell in row.cells:
                for nested_table in cell.tables:
                    add_table(nested_table)

    for table in document.tables:
        add_table(table)

    # Inspect document objects that the paragraph-only analysis misses.
    root = document._element
    body_text_nodes = [
        node.text or ""
        for node in root.xpath(".//*[local-name()='t']")
    ]
    inline_drawing_count = len(root.xpath(".//wp:inline"))
    floating_drawing_count = len(root.xpath(".//wp:anchor"))
    equation_count = len(root.xpath(".//*[local-name()='oMath']"))
    textbox_count = len(root.xpath(".//*[local-name()='txbxContent']"))
    legacy_drawing_count = len(root.xpath(".//*[local-name()='pict']"))
    figure_count = len(root.xpath(".//*[local-name()='blip']"))

    from app.services.document_classifier import classify_document

    classifications = classify_document(document)
    author_information_candidates = [
        {
            "paragraph_index": item["index"],
            "role": item["role"],
            "text": item["text"],
        }
        for item in classifications
        if item["role"] in {"author_metadata", "author_or_affiliation"}
    ]
    captions = [
        {
            "paragraph_index": item["index"],
            "role": item["role"],
            "text": item["text"],
        }
        for item in classifications
        if item["role"] == "caption"
    ]

    header_footer_sections = []
    for section_number, section in enumerate(document.sections, start=1):
        header_footer_sections.append({
            "section": section_number,
            "header": [
                paragraph.text
                for paragraph in section.header.paragraphs
                if paragraph.text.strip()
            ],
            "first_page_header": [
                paragraph.text
                for paragraph in section.first_page_header.paragraphs
                if paragraph.text.strip()
            ],
            "even_page_header": [
                paragraph.text
                for paragraph in section.even_page_header.paragraphs
                if paragraph.text.strip()
            ],
            "footer": [
                paragraph.text
                for paragraph in section.footer.paragraphs
                if paragraph.text.strip()
            ],
            "first_page_footer": [
                paragraph.text
                for paragraph in section.first_page_footer.paragraphs
                if paragraph.text.strip()
            ],
            "even_page_footer": [
                paragraph.text
                for paragraph in section.even_page_footer.paragraphs
                if paragraph.text.strip()
            ],
        })

    page_number_fields = []
    header_footer_text_nodes = []
    for part in document.part.package.parts:
        part_name = str(part.partname)
        if not (
            part_name.startswith("/word/header")
            or part_name.startswith("/word/footer")
        ):
            continue
        element = getattr(part, "_element", None)
        if element is None:
            continue
        header_footer_text_nodes.extend(
            node.text or ""
            for node in element.xpath(".//*[local-name()='t']")
        )
        for instruction in element.xpath(".//*[local-name()='instrText']"):
            value = (instruction.text or "").strip()
            if value:
                page_number_fields.append({
                    "part": part_name,
                    "instruction": value,
                    "field_kind": "complex",
                })
        for field in element.xpath(".//*[local-name()='fldSimple']"):
            value = (field.get(qn("w:instr")) or "").strip()
            if value:
                page_number_fields.append({
                    "part": part_name,
                    "instruction": value,
                    "field_kind": "simple",
                })

    # Basic manuscript statistics
    all_document_text = "\n".join(
        body_text_nodes + header_footer_text_nodes
    )
    word_count = len(re.findall(r"\b[\w'-]+\b", all_document_text))
    character_count = len(all_document_text)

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
            "figure_count": figure_count,
            "inline_drawing_count": inline_drawing_count,
            "floating_drawing_count": floating_drawing_count,
            "equation_count": equation_count,
            "textbox_count": textbox_count,
            "legacy_drawing_count": legacy_drawing_count,
            "caption_count": len(captions),
            "author_information_candidate_count": len(
                author_information_candidates
            ),
        },
        "author_information_candidates": author_information_candidates,
        "captions": captions,
        "document_elements": {
            "inline_drawings": inline_drawing_count,
            "floating_drawings": floating_drawing_count,
            "native_equations": equation_count,
            "text_boxes": textbox_count,
            "legacy_vml_drawings": legacy_drawing_count,
            "headers_footers_by_section": header_footer_sections,
            "page_number_fields": page_number_fields,
            "text_inventory": {
                "body_text_node_count": len(body_text_nodes),
                "header_footer_text_node_count": len(
                    header_footer_text_nodes
                ),
                "includes_tables_text_boxes_and_equations": True,
            },
        },
        "analysis_notes": [
            "Title is provisionally identified from the first non-empty paragraph.",
            "Author and affiliation entries are heuristic candidates for author review.",
            "References are extracted as paragraphs, not bibliographically verified.",
            "Figure inventory includes inline and floating drawings, but not every drawing is necessarily a figure.",
            "Equation, header/footer and page-number inventory does not verify rendered visual fidelity."
        ]
    }
