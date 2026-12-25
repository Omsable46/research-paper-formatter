
from docx.oxml.ns import qn

from app.services.adaptive_layout_manager import (
    apply_adaptive_figure_layout,
)


EMU_PER_INCH = 914400


def get_embedded_picture_elements(document):
    """
    Return only drawing elements that contain actual embedded images.
    Excludes decorative shapes such as lines and rectangles.
    """

    body = document._element.body

    all_drawings = body.xpath(
        ".//wp:inline | .//wp:anchor"
    )

    picture_elements = []

    for element in all_drawings:
        blip = element.find(".//" + qn("a:blip"))

        if blip is None:
            continue

        relationship_id = blip.get(qn("r:embed"))

        if not relationship_id:
            continue

        image_part = document.part.related_parts.get(
            relationship_id
        )

        if image_part is None:
            continue

        picture_elements.append(element)

    return picture_elements


def resize_figure(drawing_element, width_inches, height_inches):
    """Resize a figure proportionally without distorting it."""

    width = int(width_inches * EMU_PER_INCH)
    height = int(height_inches * EMU_PER_INCH)

    extent = drawing_element.find(".//" + qn("wp:extent"))

    if extent is not None:
        extent.set("cx", str(width))
        extent.set("cy", str(height))

    transform_extent = drawing_element.find(
        ".//" + qn("a:xfrm") + "/" + qn("a:ext")
    )

    if transform_extent is not None:
        transform_extent.set("cx", str(width))
        transform_extent.set("cy", str(height))


def apply_adaptive_layout_to_figures(
    document,
    figure_mappings,
    image_reports,
    columns=2,
):
    """
    Apply image sizing and adaptive section layouts.

    Drawing elements are matched using embedded-image relationships,
    excluding decorative shapes.
    """

    picture_elements = get_embedded_picture_elements(document)

    reports_by_number = {
        report["image_number"]: report
        for report in image_reports
    }

    results = []

    # Process from the end of the document backwards.
    for image_number, mapping in reversed(
        list(enumerate(figure_mappings, start=1))
    ):
        report = reports_by_number.get(image_number)

        if report is None:
            continue

        drawing_position = image_number - 1

        if drawing_position >= len(picture_elements):
            results.append({
                "image_number": image_number,
                "figure_caption": mapping.get("caption"),
                "status": "skipped",
                "reason": "Embedded picture element not found",
            })
            continue

        drawing_element = picture_elements[drawing_position]

        if report["needs_resize"]:
            resize_figure(
                drawing_element,
                report["recommended_width"],
                report["recommended_height"],
            )

        action = (
            "resized_only"
            if report["needs_resize"]
            else "unchanged"
        )

        if report["layout_recommendation"] == "FULL_WIDTH":

            figure_position = mapping.get("object_position")
            caption_position = mapping.get("caption_position")

            if figure_position is None or caption_position is None:
                results.append({
                    "image_number": image_number,
                    "figure_caption": mapping.get("caption"),
                    "status": "skipped",
                    "reason": "Figure or caption position missing",
                })
                continue

            layout_result = apply_adaptive_figure_layout(
                document=document,
                figure_body_position=figure_position,
                caption_body_position=caption_position,
                restore_columns=columns,
            )

            action = "full_width_section"

        results.append({
            "image_number": image_number,
            "figure_caption": mapping.get("caption"),
            "layout": report["layout_recommendation"],
            "action": action,
            "status": "success",
        })

    return results
