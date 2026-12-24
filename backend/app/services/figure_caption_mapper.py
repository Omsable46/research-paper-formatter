
import re


CAPTION_PATTERN = re.compile(
    r"^\s*(figure|fig\.?|table)\s*"
    r"(?:\d+|[IVXLCDM]+)\s*[.:—–-]",
    re.IGNORECASE
)


def identify_caption_type(text):
    """Identify whether a paragraph is a figure or table caption."""

    if not text:
        return None

    match = CAPTION_PATTERN.match(text.strip())

    if not match:
        return None

    label = match.group(1).lower()

    if label.startswith("fig"):
        return "FIGURE"

    if label == "figure":
        return "FIGURE"

    if label == "table":
        return "TABLE"

    return None


def is_figure_caption(text):
    return identify_caption_type(text) == "FIGURE"


def is_table_caption(text):
    return identify_caption_type(text) == "TABLE"


def count_images(paragraph):
    """Count actual embedded images, excluding decorative shapes."""

    image_elements = (
        paragraph._p.xpath(".//wp:inline")
        + paragraph._p.xpath(".//wp:anchor")
    )

    count = 0

    for element in image_elements:
        embedded_images = element.xpath(".//a:blip")

        if embedded_images:
            count += len(embedded_images)

    return count


def get_document_objects(document):
    """
    Collect embedded image paragraphs and table positions.

    Uses the underlying document body order so tables and
    paragraphs can be located in their actual sequence.
    """

    objects = []

    body = document._element.body

    paragraph_index = 0
    table_index = 0

    for element in body.iterchildren():

        if element.tag.endswith("}p"):

            image_count = 0

            image_elements = (
                element.xpath(".//wp:inline")
                + element.xpath(".//wp:anchor")
            )

            for image_element in image_elements:
                image_count += len(
                    image_element.xpath(".//a:blip")
                )

            if image_count:
                objects.append({
                    "object_type": "FIGURE",
                    "paragraph_index": paragraph_index,
                    "object_count": image_count
                })

            paragraph_index += 1

        elif element.tag.endswith("}tbl"):

            objects.append({
                "object_type": "TABLE",
                "table_index": table_index,
                "object_count": 1
            })

            table_index += 1

    return objects




def map_objects_to_captions(document, search_distance=4):
    """
    Map figures and tables to nearby captions using one
    consistent document-body position system.
    """

    from docx.text.paragraph import Paragraph
    from docx.table import Table

    body = document._element.body

    ordered_elements = []
    figure_objects = []
    table_objects = []
    figure_captions = []
    table_captions = []

    paragraph_index = 0
    table_index = 0

    # Build a single ordered sequence of paragraphs and tables.
    for position, element in enumerate(body.iterchildren()):

        if element.tag.endswith("}p"):

            paragraph = Paragraph(element, document)

            ordered_elements.append({
                "type": "PARAGRAPH",
                "position": position,
                "paragraph_index": paragraph_index
            })

            image_count = count_images(paragraph)

            if image_count:
                figure_objects.append({
                    "position": position,
                    "paragraph_index": paragraph_index,
                    "image_count": image_count
                })

            caption_type = identify_caption_type(paragraph.text)

            if caption_type == "FIGURE":
                figure_captions.append({
                    "position": position,
                    "paragraph_index": paragraph_index,
                    "caption": paragraph.text.strip()
                })

            elif caption_type == "TABLE":
                table_captions.append({
                    "position": position,
                    "paragraph_index": paragraph_index,
                    "caption": paragraph.text.strip()
                })

            paragraph_index += 1

        elif element.tag.endswith("}tbl"):

            table_objects.append({
                "position": position,
                "table_index": table_index
            })

            ordered_elements.append({
                "type": "TABLE",
                "position": position,
                "table_index": table_index
            })

            table_index += 1

    def match_caption(object_position, candidates, used):
        available = []

        for caption in candidates:

            caption_position = caption["position"]

            if caption_position in used:
                continue

            distance = abs(caption_position - object_position)

            if distance <= search_distance:
                available.append((distance, caption))

        if not available:
            return None

        available.sort(key=lambda item: item[0])

        return available[0][1]

    figure_results = []
    used_figure_captions = set()

    for figure in figure_objects:

        selected = match_caption(
            figure["position"],
            figure_captions,
            used_figure_captions
        )

        if selected:
            used_figure_captions.add(selected["position"])

        figure_results.append({
            "object_type": "FIGURE",
            "object_paragraph": figure["paragraph_index"],
            "object_position": figure["position"],
            "object_count": figure["image_count"],
            "caption": selected["caption"] if selected else None,
            "caption_paragraph": (
                selected["paragraph_index"] if selected else None
            ),
            "caption_position": (
                selected["position"] if selected else None
            ),
            "status": "MATCHED" if selected else "CAPTION_NOT_FOUND"
        })

    table_results = []
    used_table_captions = set()

    for table in table_objects:

        selected = match_caption(
            table["position"],
            table_captions,
            used_table_captions
        )

        if selected:
            used_table_captions.add(selected["position"])

        table_results.append({
            "object_type": "TABLE",
            "table_index": table["table_index"],
            "object_position": table["position"],
            "caption": selected["caption"] if selected else None,
            "caption_paragraph": (
                selected["paragraph_index"] if selected else None
            ),
            "caption_position": (
                selected["position"] if selected else None
            ),
            "status": "MATCHED" if selected else "CAPTION_NOT_FOUND"
        })

    return {
        "total_figures": len(figure_objects),
        "total_embedded_images": sum(
            item["image_count"] for item in figure_objects
        ),
        "total_figure_captions": len(figure_captions),
        "total_tables": len(table_objects),
        "total_table_captions": len(table_captions),
        "figure_mappings": figure_results,
        "table_mappings": table_results
    }
