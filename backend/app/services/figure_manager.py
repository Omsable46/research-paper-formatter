from app.services.layout_geometry import resolve_layout_geometry
EMU_PER_INCH = 914400

WP_NS = (
    "http://schemas.openxmlformats.org/"
    "drawingml/2006/wordprocessingDrawing"
)

A_NS = (
    "http://schemas.openxmlformats.org/"
    "drawingml/2006/main"
)

R_NS = (
    "http://schemas.openxmlformats.org/"
    "officeDocument/2006/relationships"
)


def get_column_width(section, columns=1, spacing_inches=0.2):
    """Calculate usable width for one or more columns."""

    if columns < 1:
        raise ValueError("Columns must be at least 1.")

    page_width = section.page_width.inches
    left_margin = section.left_margin.inches
    right_margin = section.right_margin.inches

    usable_width = page_width - left_margin - right_margin
    total_spacing = spacing_inches * (columns - 1)

    return (usable_width - total_spacing) / columns


def calculate_image_size(
    original_width,
    original_height,
    max_width,
    max_height=None
):
    """Calculate proportional image dimensions without distortion."""

    if original_width <= 0 or original_height <= 0:
        raise ValueError("Invalid image dimensions.")

    if max_width <= 0:
        raise ValueError("Maximum width must be positive.")

    scale = min(1.0, max_width / original_width)

    if max_height is not None:
        if max_height <= 0:
            raise ValueError("Maximum height must be positive.")

        scale = min(scale, max_height / original_height)

    return {
        "width": round(original_width * scale, 3),
        "height": round(original_height * scale, 3),
        "scale": round(scale, 4)
    }


def inspect_figure_layout(document, columns=2, spacing_inches=0.2):
    """Inspect available image layout space in each section."""

    results = []

    for index, section in enumerate(document.sections, start=1):

        page_width = section.page_width.inches
        page_height = section.page_height.inches

        single_column_width = get_column_width(
            section,
            columns=columns,
            spacing_inches=spacing_inches
        )

        full_width = (
            page_width
            - section.left_margin.inches
            - section.right_margin.inches
        )

        usable_height = (
            page_height
            - section.top_margin.inches
            - section.bottom_margin.inches
        )

        results.append({
            "section": index,
            "page_width": round(page_width, 3),
            "page_height": round(page_height, 3),
            "single_column_width": round(single_column_width, 3),
            "full_width": round(full_width, 3),
            "usable_height": round(usable_height, 3),
            "columns": columns
        })

    return results



def _get_image_elements_with_locations(document):
    """
    Return DrawingML elements in document order with their
    containing paragraph or table location.

    Top-level paragraph indices match document.paragraphs.
    Images inside tables retain their table and local paragraph
    positions instead of being assigned false body paragraph indices.
    """

    body = document._element.body
    results = []

    paragraph_index = 0
    table_index = 0

    for body_position, child in enumerate(body.iterchildren()):

        if child.tag.endswith("}p"):
            container = "body"
            current_paragraph_index = paragraph_index
            local_paragraph_index = None
            current_table_index = None

            paragraph_index += 1

        elif child.tag.endswith("}tbl"):
            container = "table"
            current_table_index = table_index
            table_index += 1

            current_paragraph_index = None
            local_paragraph_index = 0

        else:
            continue

        for element in child.iter():

            if element.tag.endswith("}p") and container == "table":
                current_paragraph_index = None
                local_paragraph_index += 1

            if element.tag not in {
                f"{{{WP_NS}}}inline",
                f"{{{WP_NS}}}anchor",
            }:
                continue

            results.append({
                "element": element,
                "body_position": body_position,
                "container": container,
                "paragraph_index": current_paragraph_index,
                "table_index": current_table_index,
                "local_paragraph_index": (
                    local_paragraph_index
                    if container == "table"
                    else None
                ),
            })

    return results


def _get_image_elements_in_document_order(document):
    """
    Preserve the original interface: return DrawingML elements only.
    """

    return [
        item["element"]
        for item in _get_image_elements_with_locations(document)
    ]



def inspect_images(
    document,
    columns=2,
    spacing_inches=0.2,
    max_figure_height=7.2,
    target_geometry=None,
    geometry_resolver=None,
):
    """
    Inspect embedded images and recommend placement and sizing.

    geometry_resolver, when supplied, receives an image location
    record and returns target geometry for that specific image.

    Existing callers remain compatible.
    """

    results = []

    if not document.sections:
        return results

    fallback_section = document.sections[0]

    if max_figure_height is not None and max_figure_height <= 0:
        raise ValueError("Maximum figure height must be positive.")

    image_records = _get_image_elements_with_locations(document)

    for image_number, image_record in enumerate(image_records, start=1):

        element = image_record["element"]

        # Resolve geometry independently for each image.
        image_geometry = target_geometry

        if geometry_resolver is not None:
            resolved_geometry = geometry_resolver(image_record)

            if resolved_geometry is not None:
                image_geometry = resolved_geometry

        geometry = resolve_layout_geometry(
            fallback_section,
            target_geometry=image_geometry,
            default_columns=columns,
            default_spacing=spacing_inches,
        )

        column_width = geometry["single_column_width"]
        full_width = geometry["full_width"]
        usable_height = geometry["usable_height"]

        extent = element.find(f"{{{WP_NS}}}extent")

        if extent is None:
            continue

        width = int(extent.get("cx", 0)) / EMU_PER_INCH
        height = int(extent.get("cy", 0)) / EMU_PER_INCH

        if width <= 0 or height <= 0:
            continue

        blip = element.find(f".//{{{A_NS}}}blip")

        if blip is None:
            continue

        relationship_id = blip.get(f"{{{R_NS}}}embed")

        if not relationship_id:
            continue

        image_part = document.part.related_parts.get(relationship_id)

        if image_part is None:
            continue

        image = image_part.image

        doc_properties = element.find(f"{{{WP_NS}}}docPr")

        image_name = (
            doc_properties.get("name", f"Image {image_number}")
            if doc_properties is not None
            else f"Image {image_number}"
        )

        pixel_width = image.px_width
        pixel_height = image.px_height
        image_format = image_part.content_type

        if height > usable_height:
            layout_recommendation = "DEDICATED_PAGE"
            target_width = full_width

        elif width > column_width:
            layout_recommendation = "FULL_WIDTH"
            target_width = full_width

        else:
            layout_recommendation = "SINGLE_COLUMN"
            target_width = column_width

        effective_max_height = usable_height

        if max_figure_height is not None:
            effective_max_height = min(
                usable_height,
                max_figure_height,
            )

        recommended = calculate_image_size(
            original_width=width,
            original_height=height,
            max_width=target_width,
            max_height=effective_max_height,
        )

        needs_resize = recommended["scale"] < 1.0

        results.append({
            "image_number": len(results) + 1,
            "name": image_name,

            "display_width": round(width, 3),
            "display_height": round(height, 3),

            "pixel_width": pixel_width,
            "pixel_height": pixel_height,
            "format": image_format,

            "single_column_limit": round(column_width, 3),
            "full_width_limit": round(full_width, 3),
            "usable_page_height": round(usable_height, 3),

            "geometry_source": geometry["geometry_source"],
            "target_columns": geometry["columns"],

            "maximum_figure_height": max_figure_height,
            "layout_recommendation": layout_recommendation,

            "needs_resize": needs_resize,
            "recommended_width": recommended["width"],
            "recommended_height": recommended["height"],
            "recommended_scale": recommended["scale"],

            "height_warning": height > effective_max_height,

            "body_position": image_record["body_position"],
            "container": image_record["container"],
            "paragraph_index": image_record["paragraph_index"],
            "table_index": image_record["table_index"],
            "local_paragraph_index": image_record["local_paragraph_index"],

            "paragraph_mapping_status": (
                "IDENTIFIED"
                if image_record["container"] == "body"
                else "TABLE_CONTAINER_IDENTIFIED"
            ),
        })

    return results
