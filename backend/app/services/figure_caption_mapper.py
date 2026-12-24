
import re
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph


CAPTION_PATTERN = re.compile(
    r"^\s*(figure|fig\.?|table)\s*"
    r"(?:\d+|[IVXLCDM]+)\s*[.:—–-]",
    re.IGNORECASE
)


def is_figure_caption(text):
    """Check whether paragraph text is a figure caption."""

    if not text:
        return False

    match = CAPTION_PATTERN.match(text.strip())

    if not match:
        return False

    label = match.group(1).lower()

    # Table captions are not figure captions.
    return label.startswith("fig") or label == "figure"


def count_images(paragraph):
    """Count embedded inline and floating images in a paragraph."""

    inline_images = paragraph._p.xpath(".//wp:inline")
    floating_images = paragraph._p.xpath(".//wp:anchor")

    return len(inline_images) + len(floating_images)


def map_figures_to_captions(document, search_distance=4):
    """
    Map image paragraphs to nearby figure captions.

    The function analyses the document only.
    It does not modify the manuscript.
    """

    paragraphs = document.paragraphs

    image_paragraphs = []
    caption_paragraphs = []

    for index, paragraph in enumerate(paragraphs):

        image_count = count_images(paragraph)

        if image_count > 0:
            image_paragraphs.append({
                "paragraph_index": index,
                "image_count": image_count,
                "text": paragraph.text.strip()
            })

        if is_figure_caption(paragraph.text):
            caption_paragraphs.append({
                "paragraph_index": index,
                "caption": paragraph.text.strip()
            })

    results = []
    used_captions = set()

    for image in image_paragraphs:

        image_index = image["paragraph_index"]

        candidates = []

        for caption in caption_paragraphs:

            caption_index = caption["paragraph_index"]

            if caption_index in used_captions:
                continue

            distance = abs(caption_index - image_index)

            if distance <= search_distance:
                candidates.append((distance, caption))

        if candidates:

            candidates.sort(key=lambda item: item[0])

            distance, selected_caption = candidates[0]

            used_captions.add(
                selected_caption["paragraph_index"]
            )

            caption_result = selected_caption["caption"]
            caption_index = selected_caption["paragraph_index"]

        else:
            distance = None
            caption_result = None
            caption_index = None

        results.append({
            "image_paragraph": image_index,
            "image_count": image["image_count"],
            "caption": caption_result,
            "caption_paragraph": caption_index,
            "paragraph_distance": distance,
            "status": (
                "MATCHED" if caption_result else "CAPTION_NOT_FOUND"
            )
        })

    return {
        "total_image_paragraphs": len(image_paragraphs),
        "total_images": sum(
            item["image_count"] for item in image_paragraphs
        ),
        "total_figure_captions": len(caption_paragraphs),
        "matched": sum(
            item["status"] == "MATCHED" for item in results
        ),
        "unmatched": sum(
            item["status"] == "CAPTION_NOT_FOUND" for item in results
        ),
        "mappings": results
    }
