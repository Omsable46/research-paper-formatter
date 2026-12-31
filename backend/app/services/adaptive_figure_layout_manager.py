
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

def resize_adaptive_figures(
    document,
    figure_mappings,
    image_reports,
):
    """
    Resize embedded figures without creating section boundaries.

    Section transitions are handled centrally by the document
    layout coordinator.
    """

    picture_elements = get_embedded_picture_elements(document)

    if len(picture_elements) != len(image_reports):
        return [{
            "status": "skipped",
            "reason": (
                "Image inspection and embedded-picture counts differ; "
                "no figures were modified."
            ),
            "embedded_picture_count": len(picture_elements),
            "image_report_count": len(image_reports),
        }]

    expected_images = sum(
        max(1, int(mapping.get("object_count", 1)))
        for mapping in figure_mappings
    )

    if expected_images != len(image_reports):
        return [{
            "status": "skipped",
            "reason": (
                "Caption mappings do not account for every embedded image; "
                "no figures were modified."
            ),
            "mapped_image_count": expected_images,
            "image_report_count": len(image_reports),
        }]

    results = []
    image_offset = 0

    for mapping in figure_mappings:
        count = max(1, int(mapping.get("object_count", 1)))

        group_reports = image_reports[
            image_offset:image_offset + count
        ]

        group_elements = picture_elements[
            image_offset:image_offset + count
        ]

        image_offset += count

        full_width_required = any(
            report.get("layout_recommendation") == "FULL_WIDTH"
            for report in group_reports
        )

        resized = False

        for report, drawing_element in zip(
            group_reports,
            group_elements,
        ):
            if report.get("needs_resize"):
                resize_figure(
                    drawing_element,
                    report["recommended_width"],
                    report["recommended_height"],
                )
                resized = True

        for report in group_reports:
            results.append({
                "image_number": report["image_number"],
                "figure_caption": mapping.get("caption"),
                "layout": report.get("layout_recommendation"),
                "action": (
                    "full_width_coordinated"
                    if full_width_required
                    else "resized_only" if resized else "unchanged"
                ),
                "group_image_count": count,
                "section_layout": None,
                "status": "success",
            })

    results.sort(
        key=lambda item: item.get("image_number", 0)
    )

    return results

def apply_adaptive_layout_to_figures(
    document,
    figure_mappings,
    image_reports,
    columns=2,
):
    """Apply image sizing and layout once per captioned figure group.

    The caption mapper returns one mapping per paragraph containing images,
    while image inspection returns one report per embedded image.  Use each
    mapping's ``object_count`` to associate the corresponding consecutive
    image reports with that paragraph.  A full-width section is created once
    for the paragraph group, not once per image in that paragraph.
    """

    picture_elements = get_embedded_picture_elements(document)

    if len(picture_elements) != len(image_reports):
        return [{
            "status": "skipped",
            "reason": (
                "Image inspection and embedded-picture counts differ; "
                "no figures were modified."
            ),
            "embedded_picture_count": len(picture_elements),
            "image_report_count": len(image_reports),
        }]

    expected_images = sum(
        max(1, int(mapping.get("object_count", 1)))
        for mapping in figure_mappings
    )

    if expected_images != len(image_reports):
        return [{
            "status": "skipped",
            "reason": (
                "Caption mappings do not account for every embedded image; "
                "no figures were modified."
            ),
            "mapped_image_count": expected_images,
            "image_report_count": len(image_reports),
        }]

    results = []
    image_offset = 0

    # Process groups from the end of the document backwards so section
    # boundaries inserted for later figures do not invalidate earlier ones.
    groups = []
    for mapping in figure_mappings:
        count = max(1, int(mapping.get("object_count", 1)))
        groups.append((mapping, image_offset, count))
        image_offset += count

    for mapping, offset, count in reversed(groups):
        group_reports = image_reports[offset:offset + count]
        group_elements = picture_elements[offset:offset + count]

        for report, drawing_element in zip(group_reports, group_elements):
            if report.get("needs_resize"):
                resize_figure(
                    drawing_element,
                    report["recommended_width"],
                    report["recommended_height"],
                )

        full_width_required = any(
            report.get("layout_recommendation") == "FULL_WIDTH"
            for report in group_reports
        )

        action = (
            "resized_only"
            if any(report.get("needs_resize") for report in group_reports)
            else "unchanged"
        )

        layout_result = None
        if full_width_required:
            figure_position = mapping.get("object_position")
            caption_position = mapping.get("caption_position")

            if figure_position is None or caption_position is None:
                for report in group_reports:
                    results.append({
                        "image_number": report["image_number"],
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

        for report in group_reports:
            results.append({
                "image_number": report["image_number"],
                "figure_caption": mapping.get("caption"),
                "layout": report.get("layout_recommendation"),
                "action": action,
                "group_image_count": count,
                "section_layout": layout_result,
                "status": "success",
            })

    # Keep output in original image order even though mutations were applied
    # from the end of the document backwards.
    results.sort(key=lambda item: item.get("image_number", 0))
    return results
