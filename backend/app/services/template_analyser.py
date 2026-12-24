
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pathlib import Path
from io import BytesIO


def get_alignment(alignment):
    alignment_map = {
        WD_ALIGN_PARAGRAPH.LEFT: "left",
        WD_ALIGN_PARAGRAPH.CENTER: "center",
        WD_ALIGN_PARAGRAPH.RIGHT: "right",
        WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
    }

    return alignment_map.get(alignment, "default")


def analyse_journal_template(file_bytes: bytes):

    document = Document(BytesIO(file_bytes))

    profile = {
        "page": {},
        "styles": {},
        "paragraphs": [],
        "tables": [],
        "headers": [],
        "footers": [],
        "document_statistics": {}
    }

    # 1. Analyse page layout
    for section_number, section in enumerate(document.sections, start=1):

        columns = section._sectPr.xpath("./w:cols")

        column_count = 1

        if columns:
            column_count = int(columns[0].get(
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}num",
                1
            ))

        page_info = {
            "section": section_number,
            "width_inches": round(
                section.page_width.inches, 2
            ),
            "height_inches": round(
                section.page_height.inches, 2
            ),
            "orientation": (
                "landscape"
                if section.page_width > section.page_height
                else "portrait"
            ),
            "margins_inches": {
                "top": round(section.top_margin.inches, 2),
                "bottom": round(section.bottom_margin.inches, 2),
                "left": round(section.left_margin.inches, 2),
                "right": round(section.right_margin.inches, 2)
            },
            "columns": column_count
        }

        profile["page"].setdefault(
            "sections", []
        ).append(page_info)

    # 2. Analyse paragraph and heading styles
    for style in document.styles:

        if style.type != 1:
            continue

        font = style.font
        paragraph_format = style.paragraph_format

        profile["styles"][style.name] = {
            "font": font.name,
            "font_size_pt": (
                round(font.size.pt, 2)
                if font.size else None
            ),
            "bold": font.bold,
            "italic": font.italic,
            "alignment": get_alignment(
                paragraph_format.alignment
            ),
            "space_before_pt": (
                round(paragraph_format.space_before.pt, 2)
                if paragraph_format.space_before else None
            ),
            "space_after_pt": (
                round(paragraph_format.space_after.pt, 2)
                if paragraph_format.space_after else None
            ),
            "line_spacing": paragraph_format.line_spacing
        }

    # 3. Analyse actual paragraphs and text runs
    for index, paragraph in enumerate(document.paragraphs):

        if not paragraph.text.strip():
            continue

        paragraph_info = {
            "index": index,
            "text_preview": paragraph.text[:120],
            "style": paragraph.style.name,
            "alignment": get_alignment(
                paragraph.alignment
            ),
            "runs": []
        }

        for run in paragraph.runs:

            if not run.text.strip():
                continue

            paragraph_info["runs"].append({
                "text_preview": run.text[:80],
                "font": run.font.name,
                "font_size_pt": (
                    round(run.font.size.pt, 2)
                    if run.font.size else None
                ),
                "bold": run.bold,
                "italic": run.italic,
                "underline": run.underline
            })

        profile["paragraphs"].append(paragraph_info)

    # 4. Analyse tables
    for table_index, table in enumerate(document.tables):

        profile["tables"].append({
            "table_index": table_index,
            "rows": len(table.rows),
            "columns": len(table.columns),
            "style": (
                table.style.name
                if table.style else None
            )
        })

    # 5. Analyse headers and footers
    for section_number, section in enumerate(
        document.sections, start=1
    ):

        profile["headers"].append({
            "section": section_number,
            "text": [
                paragraph.text
                for paragraph in section.header.paragraphs
                if paragraph.text.strip()
            ]
        })

        profile["footers"].append({
            "section": section_number,
            "text": [
                paragraph.text
                for paragraph in section.footer.paragraphs
                if paragraph.text.strip()
            ]
        })

    # 6. Document statistics
    profile["document_statistics"] = {
        "paragraph_count": len(document.paragraphs),
        "table_count": len(document.tables),
        "section_count": len(document.sections),
        "style_count": len(profile["styles"])
    }

    return profile
