
import re

from docx.text.paragraph import Paragraph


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

    if label.startswith("fig") or label == "figure":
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

    return sum(
        len(element.xpath(".//a:blip"))
        for element in image_elements
    )


def get_document_objects(document):
    """Collect embedded image paragraphs and table positions."""

    objects = []
    body = document._element.body

    paragraph_index = 0
    table_index = 0

    for position, element in enumerate(body.iterchildren()):

        if element.tag.endswith("}p"):

            paragraph = Paragraph(element, document)
            image_count = count_images(paragraph)

            if image_count:
                objects.append({
                    "object_type": "FIGURE",
                    "paragraph_index": paragraph_index,
                    "body_position": position,
                    "object_count": image_count
                })

            paragraph_index += 1

        elif element.tag.endswith("}tbl"):

            objects.append({
                "object_type": "TABLE",
                "table_index": table_index,
                "body_position": position,
                "object_count": 1
            })

            table_index += 1

    return objects


def map_objects_to_captions(document, search_distance=4):
    """
    Map figures and tables to nearby captions.

    Preferred caption positions:
    - Figure: caption after the image.
    - Table: caption before the table.

    If no preferred caption exists, the mapper checks
    the opposite direction within the search distance.
    """

    body = document._element.body

    figure_objects = []
    table_objects = []
    figure_captions = []
    table_captions = []

    paragraph_index = 0
    table_index = 0

    # Collect objects and captions in document-body order.
    for position, element in enumerate(body.iterchildren()):

        if element.tag.endswith("}p"):

            paragraph = Paragraph(element, document)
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

            table_index += 1

    def match_caption(
        object_position,
        candidates,
        used_positions,
        preferred_direction
    ):
        available = []

        for caption in candidates:

            caption_position = caption["position"]

            if caption_position in used_positions:
                continue

            distance = abs(
                caption_position - object_position
            )

            if distance == 0 or distance > search_distance:
                continue

            if preferred_direction == "AFTER":
                correct_direction = (
                    caption_position > object_position
                )
            else:
                correct_direction = (
                    caption_position < object_position
                )

            # Prefer the expected caption direction first.
            direction_penalty = 0 if correct_direction else 1

            available.append((
                direction_penalty,
                distance,
                caption_position,
                caption
            ))

        if not available:
            return None

        available.sort(
            key=lambda item: (
                item[0],
                item[1],
                item[2]
            )
        )

        return available[0][3]

    # Match figures. Figure captions usually follow images.
    figure_results = []
    used_figure_captions = set()

    for figure in figure_objects:

        selected = match_caption(
            figure["position"],
            figure_captions,
            used_figure_captions,
            preferred_direction="AFTER"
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
            "caption_direction": (
                "AFTER"
                if selected and selected["position"] > figure["position"]
                else "BEFORE" if selected else None
            ),
            "status": (
                "MATCHED" if selected else "CAPTION_NOT_FOUND"
            )
        })

    # Match tables. Table captions usually precede tables.
    table_results = []
    used_table_captions = set()

    for table in table_objects:

        selected = match_caption(
            table["position"],
            table_captions,
            used_table_captions,
            preferred_direction="BEFORE"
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
            "caption_direction": (
                "BEFORE"
                if selected and selected["position"] < table["position"]
                else "AFTER" if selected else None
            ),
            "status": (
                "MATCHED" if selected else "CAPTION_NOT_FOUND"
            )
        })

        
    # Preserve the original report format for existing tests
    # while exposing the newer detailed mapping structure.

    legacy_mappings = []

    for item in figure_results:
        legacy_mappings.append({
            "image_paragraph": item["object_paragraph"],
            "image_position": item["object_position"],
            "image_count": item["object_count"],
            "caption": item["caption"],
            "caption_paragraph": item["caption_paragraph"],
            "caption_position": item["caption_position"],
            "paragraph_distance": (
                abs(
                    item["object_paragraph"]
                    - item["caption_paragraph"]
                )
                if item["caption_paragraph"] is not None
                else None
            ),
            "status": item["status"]
        })

    unmatched_figures = sum(
        item["status"] == "CAPTION_NOT_FOUND"
        for item in figure_results
    )

    matched_figures = sum(
        item["status"] == "MATCHED"
        for item in figure_results
    )

    return {
        # Legacy fields
        "total_image_paragraphs": len(figure_objects),
        "total_images": sum(
            item["image_count"] for item in figure_objects
        ),
        "matched": matched_figures,
        "unmatched": unmatched_figures,
        "mappings": legacy_mappings,

        # New fields
        "total_figures": len(figure_objects),
        "total_embedded_images": sum(
            item["image_count"] for item in figure_objects
        ),
        "total_figure_captions": len(figure_captions),
        "total_tables": len(table_objects),
        "total_table_captions": len(table_captions),
        "matched_figures": matched_figures,
        "matched_tables": sum(
            item["status"] == "MATCHED"
            for item in table_results
        ),
        "unmatched_figure_captions": [
            caption for caption in figure_captions
            if caption["position"] not in used_figure_captions
        ],
        "unmatched_table_captions": [
            caption for caption in table_captions
            if caption["position"] not in used_table_captions
        ],
        "figure_mappings": figure_results,
        "table_mappings": table_results
    }



# Backward-compatible function name.
def map_figures_to_captions(document, search_distance=4):
    return map_objects_to_captions(
        document,
        search_distance=search_distance
    )
