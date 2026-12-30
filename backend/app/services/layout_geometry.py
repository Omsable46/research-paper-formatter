def resolve_layout_geometry(section, target_geometry=None,
                            default_columns=2,
                            default_spacing=0.2):
    """
    Resolve available layout dimensions.

    Uses publisher target geometry when supplied.
    Otherwise preserves the existing manuscript-section behaviour.
    """

    if target_geometry is None:
        page_width = section.page_width.inches
        page_height = section.page_height.inches

        left = section.left_margin.inches
        right = section.right_margin.inches
        top = section.top_margin.inches
        bottom = section.bottom_margin.inches

        columns = default_columns
        spacing = default_spacing
        column_widths = None
        source = "manuscript_section"

    else:
        page_width = float(target_geometry["width_inches"])
        page_height = float(target_geometry["height_inches"])

        margins = target_geometry["margins_inches"]

        left = float(margins["left"])
        right = float(margins["right"])
        top = float(margins["top"])
        bottom = float(margins["bottom"])

        columns = int(target_geometry.get("columns", 1))
        spacing = target_geometry.get("column_spacing_inches")
        column_widths = target_geometry.get("column_widths_inches")
        source = "template_geometry"

        if spacing is None:
            spacing = default_spacing if columns > 1 else 0.0
        else:
            spacing = float(spacing)

    if columns < 1:
        raise ValueError("Column count must be at least 1.")

    usable_width = page_width - left - right
    usable_height = page_height - top - bottom

    if usable_width <= 0 or usable_height <= 0:
        raise ValueError("Invalid page margins or dimensions.")

    if column_widths is not None:
        column_widths = [float(value) for value in column_widths]

        if len(column_widths) != columns:
            raise ValueError(
                "Explicit column widths do not match column count."
            )

        if any(width <= 0 for width in column_widths):
            raise ValueError("Column widths must be positive.")

        if sum(column_widths) + spacing * (columns - 1) > usable_width + 0.01:
            raise ValueError(
                "Explicit column widths exceed available page width."
            )

        # Conservative placement limit: an object classified as
        # SINGLE_COLUMN must fit in every column.
        single_column_width = min(column_widths)

    else:
        single_column_width = (
            usable_width - spacing * (columns - 1)
        ) / columns

        column_widths = None

    if single_column_width <= 0:
        raise ValueError("Calculated column width must be positive.")

    return {
        "page_width": round(page_width, 3),
        "page_height": round(page_height, 3),
        "single_column_width": round(single_column_width, 3),
        "column_widths": column_widths,
        "full_width": round(usable_width, 3),
        "usable_height": round(usable_height, 3),
        "columns": columns,
        "column_spacing_inches": round(spacing, 3),
        "geometry_source": source,
    }
