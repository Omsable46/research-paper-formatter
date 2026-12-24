
EMU_PER_INCH = 914400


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

    scale = min(1.0, max_width / original_width)

    if max_height is not None:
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

        results.append({
            "section": index,
            "page_width": round(page_width, 2),
            "page_height": round(page_height, 2),
            "single_column_width": round(single_column_width, 2),
            "full_width": round(full_width, 2),
            "columns": columns
        })

    return results



def inspect_images(document, columns=2, spacing_inches=0.2):
    """Inspect inline and floating images without modifying the document."""

    results = []

    image_elements = (
        document.part.element.xpath(".//wp:inline")
        + document.part.element.xpath(".//wp:anchor")
    )

    section = document.sections[0]

    column_width = get_column_width(
        section,
        columns=columns,
        spacing_inches=spacing_inches
    )

    full_width = (
        section.page_width.inches
        - section.left_margin.inches
        - section.right_margin.inches
    )

    for image_number, element in enumerate(image_elements, start=1):

        extent = element.find(
            "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"
        )

        if extent is None:
            continue

        width = int(extent.get("cx", 0)) / EMU_PER_INCH
        height = int(extent.get("cy", 0)) / EMU_PER_INCH

        if width <= 0 or height <= 0:
            continue

        # Extract image name.
        doc_properties = element.find(
            "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"
        )

        image_name = (
            doc_properties.get("name", f"Image {image_number}")
            if doc_properties is not None
            else f"Image {image_number}"
        )

        
        # Extract embedded image information.
        blip = element.find(
            ".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
        )

        # Ignore shapes that do not contain an embedded image.
        if blip is None:
            continue

        relationship_id = blip.get(
            "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
        )

        if not relationship_id:
            continue

        image_part = document.part.related_parts.get(
            relationship_id
        )

        if image_part is None:
            continue

        image = image_part.image

        image_format = image_part.content_type

        # Use actual pixel dimensions, not EMU dimensions.
        pixel_width = image.px_width
        pixel_height = image.px_height


        # Calculate recommended dimensions for one-column placement.
        
        # Calculate usable page height.
        usable_height = (
            section.page_height.inches
            - section.top_margin.inches
            - section.bottom_margin.inches
        )

        # Decide the appropriate image placement.
        if width <= column_width:
            layout_recommendation = "SINGLE_COLUMN"
            target_width = column_width

        elif width <= full_width:
            layout_recommendation = "FULL_WIDTH"
            target_width = full_width

        else:
            layout_recommendation = "RESIZE_REQUIRED"
            target_width = full_width

        recommended = calculate_image_size(
            width,
            height,
            target_width,
            max_height=usable_height
        )

        # Flag unusually tall images for manual layout review.
        height_warning = height > usable_height




        
        results.append({
            "image_number": image_number,
            "name": image_name,
            "display_width": round(width, 3),
            "display_height": round(height, 3),
            "pixel_width": pixel_width,
            "pixel_height": pixel_height,
            "format": image_format,
            "single_column_limit": round(column_width, 3),
            "full_width_limit": round(full_width, 3),
            "needs_resize": width > column_width,
            "recommended_width": recommended["width"],
            "recommended_height": recommended["height"],
            "recommended_scale": recommended["scale"],
            "layout_recommendation": layout_recommendation,
            "height_warning": height_warning,
            "usable_page_height": round(usable_height, 3)
        })
    return results
