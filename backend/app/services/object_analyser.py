
import re
from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table


CAPTION_PATTERN = re.compile(
    r"^\s*(figure|fig\.?|table)\s*"
    r"(?:\d+|[IVXLCDM]+)\s*[.:—–-]",
    re.IGNORECASE
)

def get_paragraph_role(text):
    """Identify likely figure and table captions."""
    text = text.strip()

    if not text:
        return "empty"

    if CAPTION_PATTERN.match(text):
        if re.match(r"^\s*(figure|fig\.?)", text, re.IGNORECASE):
            return "figure_caption"
        return "table_caption"

    return "other"


def get_all_paragraphs(document):
    """
    Get paragraphs throughout the document, including
    paragraphs inside tables.
    """
    paragraphs = []

    for element in document._element.body.iter():
        if element.tag.endswith("}p"):
            paragraphs.append(
                Paragraph(element, document._body)
            )

    return paragraphs


def analyse_tables(document):
    """Extract basic structural information about tables."""
    results = []

    for index, table in enumerate(document.tables, start=1):
        row_count = len(table.rows)

        column_count = max(
            (len(row.cells) for row in table.rows),
            default=0
        )

        merged_cells = 0

        for row in table.rows:
            cell_ids = [id(cell._tc) for cell in row.cells]
            merged_cells += len(cell_ids) - len(set(cell_ids))

        results.append({
            "table_number": index,
            "rows": row_count,
            "columns": column_count,
            "merged_cell_repetitions": merged_cells,
            "style": table.style.name if table.style else None,
        })

    return results


def analyse_figures(document):
    """Detect inline and floating drawing objects."""
    root = document._element

    inline_drawings = root.xpath(".//wp:inline")
    floating_drawings = root.xpath(".//wp:anchor")

    pictures = root.xpath(".//w:pict")

    results = []

    for index, drawing in enumerate(inline_drawings, start=1):
        extent = drawing.xpath("./wp:extent")

        width = None
        height = None

        if extent:
            width = int(extent[0].get("cx")) / 914400
            height = int(extent[0].get("cy")) / 914400

        results.append({
            "figure_number": index,
            "type": "inline",
            "width_inches": round(width, 2) if width else None,
            "height_inches": round(height, 2) if height else None,
        })

    for index, drawing in enumerate(floating_drawings, start=1):
        extent = drawing.xpath("./wp:extent")

        width = None
        height = None

        if extent:
            width = int(extent[0].get("cx")) / 914400
            height = int(extent[0].get("cy")) / 914400

        results.append({
            "figure_number": len(results) + 1,
            "type": "floating",
            "width_inches": round(width, 2) if width else None,
            "height_inches": round(height, 2) if height else None,
        })

    for index, picture in enumerate(pictures, start=1):
        results.append({
            "figure_number": len(results) + 1,
            "type": "legacy_picture",
            "width_inches": None,
            "height_inches": None,
        })

    return {
        "figures": results,
        "inline_count": len(inline_drawings),
        "floating_count": len(floating_drawings),
        "legacy_picture_count": len(pictures),
    }


def analyse_equations(document):
    """Detect and extract non-empty native Word equations."""
    root = document._element

    equation_elements = root.xpath(".//m:oMath")
    equation_paragraphs = root.xpath(".//m:oMathPara")

    results = []

    for equation in equation_elements:
        # Read actual mathematical text nodes.
        text_nodes = equation.xpath(".//*[local-name()='t']")
        text = "".join(node.text or "" for node in text_nodes).strip()

        # Ignore empty equation elements.
        if not text:
            continue

        results.append({
            "equation_number": len(results) + 1,
            "text_preview": text[:200],
            "has_content": True,
        })

    nonempty_paragraphs = 0

    for paragraph in equation_paragraphs:
        text_nodes = paragraph.xpath(".//*[local-name()='t']")
        text = "".join(node.text or "" for node in text_nodes).strip()

        if text:
            nonempty_paragraphs += 1

    return {
        "equation_count": len(results),
        "equation_paragraph_count": nonempty_paragraphs,
        "equations": results,
    }

def analyse_captions(document):
    """Find paragraphs that look like figure or table captions."""
    results = []

    paragraphs = get_all_paragraphs(document)

    for index, paragraph in enumerate(paragraphs):
        text = paragraph.text.strip()
        role = get_paragraph_role(text)

        if role in ("figure_caption", "table_caption"):
            results.append({
                "paragraph_index": index,
                "role": role,
                "text": text[:300],
            })

    return results


def analyse_document_objects(file_path):
    """Run the complete object analysis on a DOCX file."""
    document = Document(file_path)

    figures = analyse_figures(document)
    tables = analyse_tables(document)
    equations = analyse_equations(document)
    captions = analyse_captions(document)

    return {
        "file": str(file_path),
        "summary": {
            "tables": len(tables),
            "inline_figures": figures["inline_count"],
            "floating_figures": figures["floating_count"],
            "legacy_pictures": figures["legacy_picture_count"],
            "native_equations": equations["equation_count"],
            "equation_paragraphs": equations["equation_paragraph_count"],
            "captions": len(captions),
        },
        "figures": figures,
        "tables": tables,
        "equations": equations,
        "captions": captions,
    }
