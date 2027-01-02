from pathlib import Path
from docx import Document

from app.services.template_manuscript_mapper import (
    build_template_manuscript_mapping,
)
from app.services.formatting_engine_v2 import (
    get_target_column_layout,
    get_object_geometry_resolver,
)
from app.services.adaptive_table_layout_manager import (
    analyse_table_layout,
)
from app.services.figure_manager import inspect_images
from app.services.figure_caption_mapper import map_figures_to_captions
from app.services.document_layout_planner import (
    collect_layout_regions,
    plan_layout_transitions,
)


BASE = Path(__file__).resolve().parent

MANUSCRIPT_PATH = (
    BASE.parent
    / "storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

TEMPLATE_DIR = BASE / "tests/fixtures/templates"

TEMPLATES = [
    "aetic.docx",
    "ecti_cit.docx",
    "ijimai.docx",
    "ijirt.docx",
    "tcsst.docx",
]


def main():
    manuscript_bytes = MANUSCRIPT_PATH.read_bytes()

    for template_name in TEMPLATES:
        print("\n" + "=" * 65)
        print("PUBLISHER:", template_name)
        print("=" * 65)

        template_path = TEMPLATE_DIR / template_name

        mapping = build_template_manuscript_mapping(
            template_path.read_bytes(),
            manuscript_bytes,
            include_layout=True,
        )

        if mapping.get("status") != "success":
            print("MAPPING FAILED:", mapping.get("warnings"))
            continue

        document = Document(MANUSCRIPT_PATH)
        formatting_profile = mapping["template_analysis"]

        page_profile = formatting_profile.get(
            "page", formatting_profile
        )

        column_layout = get_target_column_layout(page_profile)
        main_columns = column_layout["main_columns"]

        table_resolver = get_object_geometry_resolver(
            mapping, "TABLE"
        )
        figure_resolver = get_object_geometry_resolver(
            mapping, "FIGURE"
        )

        table_reports = analyse_table_layout(
            document,
            columns=main_columns,
            geometry_resolver=table_resolver,
        )

        figure_mapping_report = map_figures_to_captions(document)
        figure_mappings = figure_mapping_report.get(
            "figure_mappings", []
        )

        image_reports = inspect_images(
            document,
            columns=main_columns,
            geometry_resolver=figure_resolver,
        )

        regions = collect_layout_regions(
            document,
            table_reports,
            figure_mappings,
            image_reports,
        )

        body_count = len(
            list(document._element.body.iterchildren())
        )

        plan = plan_layout_transitions(
            regions,
            normal_columns=main_columns,
            document_end_position=body_count - 1,
        )

        print("Normal columns:", main_columns)
        print(
            "Table actions:",
            {
                action: sum(
                    1 for item in table_reports
                    if item.get("action") == action
                )
                for action in (
                    "single_column",
                    "full_width",
                    "review_unknown_width",
                )
            },
        )
        print(
            "Figure recommendations:",
            {
                recommendation: sum(
                    1 for item in image_reports
                    if item.get("layout_recommendation")
                    == recommendation
                )
                for recommendation in (
                    "SINGLE_COLUMN",
                    "FULL_WIDTH",
                    "DEDICATED_PAGE",
                )
            },
        )

        print("Collected regions:", len(regions))
        print("Merged regions:", plan["merged_region_count"])
        print("Proposed transitions:")

        for transition in plan["transitions"]:
            print(" ", transition)

        print("Merged region details:")

        for region in plan["regions"]:
            print(" ", region)

        invalid_positions = [
            item for item in plan["transitions"]
            if item["position"] < 0
            or item["position"] >= body_count
        ]

        print("Invalid transition positions:", invalid_positions)
        print("Document modified:", plan["document_modified"])


if __name__ == "__main__":
    main()
