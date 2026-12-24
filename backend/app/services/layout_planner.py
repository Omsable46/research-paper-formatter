
from app.services.figure_manager import inspect_images
from app.services.table_manager import analyse_tables


def build_layout_plan(document, columns=2):
    """
    Analyse figures and tables and generate a unified
    layout plan without modifying the original document.
    """

    figure_results = inspect_images(
        document,
        columns=columns
    )

    table_results = analyse_tables(
        document,
        columns=columns
    )

    objects = []

    for figure in figure_results:
        objects.append({
            "object_type": "figure",
            "object_number": figure["image_number"],
            "name": figure["name"],
            "placement": figure["layout_recommendation"],
            "width_inches": figure["display_width"],
            "height_inches": figure["display_height"],
            "needs_resize": figure["needs_resize"]
        })

    for table in table_results:
        width_info = table["width_analysis"]

        objects.append({
            "object_type": "table",
            "object_number": table["table_number"],
            "name": f"Table {table['table_number']}",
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
        )
    }

    return {
        "summary": summary,
        "objects": objects
    }
