
from app.services.figure_manager import inspect_images
from app.services.table_manager import analyse_tables
from app.services.figure_caption_mapper import map_objects_to_captions


def build_layout_plan(document, columns=2):
    """
    Analyse figures, tables and captions.
    Generate a unified layout plan without modifying the document.
    """

    figure_results = inspect_images(
        document,
        columns=columns
    )

    table_results = analyse_tables(
        document,
        columns=columns
    )

    caption_report = map_objects_to_captions(
        document,
        search_distance=4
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

            "object_position": mapping.get(
                "object_position"
            ),

            "object_paragraph": mapping.get(
                "object_paragraph"
            ),

            "caption": mapping.get("caption"),
            "caption_position": mapping.get(
                "caption_position"
            ),
            "caption_paragraph": mapping.get(
                "caption_paragraph"
            ),
            "caption_status": mapping.get(
                "status",
                "CAPTION_NOT_FOUND"
            ),

            "placement": figure["layout_recommendation"],
            "width_inches": figure["display_width"],
            "height_inches": figure["display_height"],
            "needs_resize": figure["needs_resize"]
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

            "object_position": mapping.get(
                "object_position"
            ),

            "table_index": mapping.get(
                "table_index"
            ),

            "caption": mapping.get("caption"),
            "caption_position": mapping.get(
                "caption_position"
            ),
            "caption_paragraph": mapping.get(
                "caption_paragraph"
            ),
            "caption_status": mapping.get(
                "status",
                "CAPTION_NOT_FOUND"
            ),

            "placement": width_info["classification"],
            "width_inches": width_info["table_width_inches"],
            "needs_resize": width_info["needs_resize"]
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
        )
    }

    return {
        "summary": summary,
        "objects": objects,
        "caption_report": caption_report
    }
