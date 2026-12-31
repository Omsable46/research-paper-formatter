
from docx import Document

from app.services.document_layout_planner import (
    collect_layout_regions,
    plan_layout_transitions,
)


def test_adjacent_table_and_figure_use_one_region():
    regions = [
        {"start": 10, "end": 12, "source": "table"},
        {"start": 13, "end": 15, "source": "figure"},
    ]

    result = plan_layout_transitions(regions, normal_columns=2)

    assert result["merged_region_count"] == 1
    assert len(result["transitions"]) == 2
    assert result["regions"][0]["final_object_type"] == "figure"


def test_table_final_region_requires_spacer():
    regions = [
        {"start": 10, "end": 15, "source": "table"},
    ]

    result = plan_layout_transitions(regions, normal_columns=2)
    restore = result["transitions"][1]

    assert restore["requires_spacer"] is True
    assert restore["anchor"] == "spacer_paragraph"


def test_figure_final_region_does_not_require_spacer():
    regions = [
        {"start": 10, "end": 15, "source": "figure"},
    ]

    result = plan_layout_transitions(regions, normal_columns=2)
    restore = result["transitions"][1]

    assert restore["requires_spacer"] is False
    assert restore["anchor"] == "final_element"


def test_overlapping_table_and_figure_are_merged():
    regions = [
        {"start": 10, "end": 15, "source": "table"},
        {"start": 13, "end": 18, "source": "figure"},
    ]

    result = plan_layout_transitions(regions, normal_columns=2)

    assert result["merged_region_count"] == 1
    assert result["regions"][0]["final_object_type"] == "figure"


def test_empty_document_regions_produce_no_transitions():
    document = Document()

    regions = collect_layout_regions(
        document,
        [],
        [],
        [],
    )

    result = plan_layout_transitions(regions)

    assert regions == []
    assert result["transitions"] == []
    assert result["document_modified"] is False

