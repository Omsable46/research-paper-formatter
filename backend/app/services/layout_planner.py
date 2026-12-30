
from app.services.figure_manager import inspect_images
from app.services.table_manager import analyse_tables
from app.services.figure_caption_mapper import map_objects_to_captions


def build_layout_plan(
    document,
    columns=2,
    target_geometry=None,
    geometry_resolver=None,
):
    """
    Analyse figures, tables and captions using optional
    publisher target geometry.

    geometry_resolver:
        Optional callback receiving an object-location dictionary.
        It should return the applicable target geometry or None.

    Does not modify the document.
    """

    figure_results = inspect_images(
        document,
        columns=columns,
        target_geometry=target_geometry,
        geometry_resolver=geometry_resolver,
    )

    table_results = analyse_tables(
        document,
        columns=columns,
        target_geometry=target_geometry,
        geometry_resolver=geometry_resolver,
    )

    caption_report = map_objects_to_captions(
        document,
        search_distance=4,
    )

    figure_mappings = caption_report["figure_mappings"]
    table_mappings = caption_report["table_mappings"]

    objects = []

    # Build figure layout entries.
    for index, figure in enumerate(figure_results):
        mapping = (
            figure_mappings[index]
            if index < len(figure_mappings)
            else {}
        )

        objects.append({
            "object_type": "FIGURE",
            "object_number": figure["image_number"],
            "name": figure["name"],

            # Caption information
            "object_position": mapping.get("object_position"),
            "object_paragraph": mapping.get("object_paragraph"),
            "caption": mapping.get("caption"),
            "caption_position": mapping.get("caption_position"),
            "caption_paragraph": mapping.get("caption_paragraph"),
            "caption_status": mapping.get(
                "status",
                "CAPTION_NOT_FOUND",
            ),

            # Physical document location
            "body_position": figure.get("body_position"),
            "container": figure.get("container"),
            "paragraph_index": figure.get("paragraph_index"),
            "table_index": figure.get("table_index"),
            "local_paragraph_index": figure.get(
                "local_paragraph_index"
            ),

            # Layout analysis
            "placement": figure["layout_recommendation"],
            "width_inches": figure["display_width"],
            "height_inches": figure["display_height"],
            "needs_resize": figure["needs_resize"],
            "geometry_source": figure.get("geometry_source"),
            "target_columns": figure.get("target_columns"),
        })

    # Build table layout entries.
    for index, table in enumerate(table_results):
        width_info = table["width_analysis"]

        mapping = (
            table_mappings[index]
            if index < len(table_mappings)
            else {}
        )

        objects.append({
            "object_type": "TABLE",
            "object_number": table["table_number"],
            "name": f"Table {table['table_number']}",

            # Caption information
            "object_position": mapping.get("object_position"),
            "table_index": table.get(
                "table_index",
                mapping.get("table_index"),
            ),
            "caption": mapping.get("caption"),
            "caption_position": mapping.get("caption_position"),
            "caption_paragraph": mapping.get("caption_paragraph"),
            "caption_status": mapping.get(
                "status",
                "CAPTION_NOT_FOUND",
            ),

            # Physical document location
            "body_position": table.get("body_position"),
            "container": table.get("container"),

            # Layout analysis
            "placement": width_info["classification"],
            "width_inches": width_info["table_width_inches"],
            "needs_resize": width_info["needs_resize"],
            "geometry_source": width_info.get("geometry_source"),
            "target_columns": width_info.get("target_columns"),
        })

    summary = {
        "total_figures": len(figure_results),
        "total_tables": len(table_results),

        "single_column": sum(
            item["placement"] == "SINGLE_COLUMN"
            for item in objects
        ),

        "full_width": sum(
            item["placement"] == "FULL_WIDTH"
            for item in objects
        ),

        "dedicated_page": sum(
            item["placement"] == "DEDICATED_PAGE"
            for item in objects
        ),

        "figures_with_captions": sum(
            item["caption_status"] == "MATCHED"
            for item in objects
            if item["object_type"] == "FIGURE"
        ),

        "tables_with_captions": sum(
            item["caption_status"] == "MATCHED"
            for item in objects
            if item["object_type"] == "TABLE"
        ),

        "unmatched_figure_captions": len(
            caption_report["unmatched_figure_captions"]
        ),

        "unmatched_table_captions": len(
            caption_report["unmatched_table_captions"]
        ),
    }

    return {
        "summary": summary,
        "objects": objects,
        "caption_report": caption_report,
        "target_geometry": target_geometry,
    }
