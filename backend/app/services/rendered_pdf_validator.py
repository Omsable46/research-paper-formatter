"""Structural inspection of the locally rendered PDF preview."""

from pathlib import Path

import pymupdf


def validate_rendered_pdf(pdf_path):
    """Check that a rendered PDF opens and that each page has visible content.

    This is a structural inspection, not OCR or a guarantee of visual fidelity.
    """
    path = Path(pdf_path)
    try:
        with pymupdf.open(str(path)) as document:
            pages = []
            for page_number, page in enumerate(document, start=1):
                blocks = page.get_text("dict").get("blocks", [])
                text_chars = sum(
                    len(span.get("text", "").strip())
                    for block in blocks
                    if block.get("type") == 0
                    for line in block.get("lines", [])
                    for span in line.get("spans", [])
                )
                image_blocks = sum(
                    block.get("type") == 1 for block in blocks
                )
                drawing_count = len(page.get_drawings())
                visible_content = bool(
                    text_chars or image_blocks or drawing_count
                )
                pages.append({
                    "page": page_number,
                    "width_points": round(page.rect.width, 2),
                    "height_points": round(page.rect.height, 2),
                    "text_characters": text_chars,
                    "image_blocks": image_blocks,
                    "drawing_count": drawing_count,
                    "status": "CONTENT_DETECTED" if visible_content else "EMPTY",
                })

            empty_pages = [
                page["page"] for page in pages if page["status"] == "EMPTY"
            ]
            status = "PASSED" if pages and not empty_pages else "WARNING"
            warnings = []
            if not pages:
                warnings.append("The rendered PDF contains no pages.")
            if empty_pages:
                warnings.append(
                    "No text, image, or vector drawing was detected on PDF "
                    f"page(s): {', '.join(map(str, empty_pages))}."
                )

            return {
                "status": status,
                "page_count": len(pages),
                "empty_pages": empty_pages,
                "pages": pages,
                "warnings": warnings,
                "limitations": [
                    "This check confirms PDF structure and detects pages with no text, images, or vector drawings.",
                    "It does not use OCR or compare rendered appearance against the publisher sample.",
                    "Detected page content does not prove that figures, equations, or text are visually correct.",
                ],
            }
    except Exception as error:
        return {
            "status": "ERROR",
            "page_count": 0,
            "empty_pages": [],
            "pages": [],
            "warnings": [
                f"Rendered PDF inspection failed: {type(error).__name__}."
            ],
            "limitations": [
                "The PDF could not be inspected; rendered layout remains unverified."
            ],
        }
