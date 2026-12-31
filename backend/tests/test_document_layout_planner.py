
from app.services.document_layout_planner import (
    merge_layout_regions,
    plan_layout_transitions,
)


def test_separate_regions_remain_separate():
    regions = [
        {"start": 10, "end": 12, "source": "table"},
        {"start": 20, "end": 22, "source": "figure"},
    ]

    result = merge_layout_regions(regions)

    assert len(result) == 2


def test_adjacent_regions_are_merged():
    regions = [
        {"start": 10, "end": 12, "source": "table"},
        {"start": 13, "end": 15, "source": "figure"},
    ]

    result = merge_layout_regions(regions)

    assert len(result) == 1
    assert result[0]["start"] == 10
    assert result[0]["end"] == 15
    assert len(result[0]["sources"]) == 2


def test_overlapping_regions_are_merged():
    regions = [
        {"start": 10, "end": 15, "source": "table"},
        {"start": 13, "end": 18, "source": "figure"},
    ]

    result = merge_layout_regions(regions)

    assert len(result) == 1
    assert result[0]["start"] == 10
    assert result[0]["end"] == 18


def test_transition_plan_is_analysis_only():
    regions = [
        {"start": 10, "end": 12, "source": "table"},
    ]

    result = plan_layout_transitions(regions, normal_columns=2)

    assert result["status"] == "analysis_only"
    assert result["document_modified"] is False
    assert result["merged_region_count"] == 1
    assert len(result["transitions"]) == 2


def test_empty_regions_create_no_transitions():
    result = plan_layout_transitions([], normal_columns=2)

    assert result["merged_region_count"] == 0
    assert result["transitions"] == []


def test_invalid_region_is_rejected():
    regions = [
        {"start": 15, "end": 10, "source": "table"},
    ]

    try:
        merge_layout_regions(regions)
        assert False, "Expected ValueError"
    except ValueError:
        pass


from docx import Document

from app.services.document_layout_planner import collect_layout_regions


def test_collect_table_layout_region():
    document = Document()
    document.add_paragraph("Before table")
    caption = document.add_paragraph("Table 1. Example")
    table = document.add_table(rows=1, cols=1)
    table.cell(0, 0).text = "Data"
    document.add_paragraph("After table")

    body = list(document._element.body.iterchildren())

    report = {
        "action": "full_width",
        "element": body[2],
        "caption_element": body[1],
        "caption": "Table 1. Example",
    }

    regions = collect_layout_regions(
        document,
        [report],
        [],
        [],
    )

    assert len(regions) == 1
    assert regions[0]["source"] == "table"
    assert regions[0]["start"] == 1
    assert regions[0]["end"] == 2


def test_collect_figure_layout_region():
    document = Document()
    document.add_paragraph("Before figure")
    document.add_paragraph("Figure placeholder")
    document.add_paragraph("Figure 1. Example")

    regions = collect_layout_regions(
        document,
        [],
        [{
            "object_position": 2,
            "caption_position": 3,
            "object_count": 1,
            "caption": "Figure 1. Example",
        }],
        [{
            "layout_recommendation": "FULL_WIDTH",
        }],
    )

    assert len(regions) == 1
    assert regions[0]["source"] == "figure"
    assert regions[0]["start"] == 2
    assert regions[0]["end"] == 3


def test_single_column_figure_is_not_collected():
    document = Document()
    document.add_paragraph("Figure placeholder")
    document.add_paragraph("Figure 1. Example")

    regions = collect_layout_regions(
        document,
        [],
        [{
            "object_position": 0,
            "caption_position": 1,
            "object_count": 1,
        }],
        [{
            "layout_recommendation": "SINGLE_COLUMN",
        }],
    )

    assert regions == []

def test_region_starting_at_zero_has_no_negative_position():
    result = plan_layout_transitions(
        [{"start": 0, "end": 2, "source": "figure"}],
        normal_columns=2,
    )

    assert result["transitions"][0]["position"] == 0
    assert result["transitions"][0]["boundary"] == "before"
    assert all(
        item["position"] >= 0
        for item in result["transitions"]
    )


def test_table_restore_requires_trailing_spacer():
    result = plan_layout_transitions(
        [{"start": 5, "end": 8, "source": "table"}],
        normal_columns=2,
    )

    restore = next(
        item for item in result["transitions"]
        if item["action"] == "restore_normal_columns"
    )

    assert restore["position"] == 8
    assert restore["boundary"] == "after"
    assert restore["requires_spacer"] is True


def test_figure_restore_does_not_require_spacer():
    result = plan_layout_transitions(
        [{"start": 5, "end": 8, "source": "figure"}],
        normal_columns=2,
    )

    restore = next(
        item for item in result["transitions"]
        if item["action"] == "restore_normal_columns"
    )

    assert restore["requires_spacer"] is False


def test_region_reaching_document_end_has_no_restore():
    result = plan_layout_transitions(
        [{"start": 5, "end": 9, "source": "table"}],
        normal_columns=2,
        document_end_position=10,
    )

    assert len(result["transitions"]) == 1
    assert result["transitions"][0]["action"] == "enter_full_width"



def test_table_followed_by_figure_uses_figure_as_final_object():
    regions = [
        {"start": 10, "end": 12, "source": "table"},
        {"start": 13, "end": 16, "source": "figure"},
    ]

    result = plan_layout_transitions(regions, normal_columns=2)
    merged = result["regions"][0]
    restore = result["transitions"][1]

    assert merged["final_object_type"] == "figure"
    assert merged["final_object_position"] == 16
    assert restore["requires_spacer"] is False
    assert restore["anchor"] == "final_element"


def test_figure_followed_by_table_requires_spacer():
    regions = [
        {"start": 10, "end": 12, "source": "figure"},
        {"start": 13, "end": 16, "source": "table"},
    ]

    result = plan_layout_transitions(regions, normal_columns=2)
    merged = result["regions"][0]
    restore = result["transitions"][1]

    assert merged["final_object_type"] == "table"
    assert merged["final_object_position"] == 16
    assert restore["requires_spacer"] is True
    assert restore["spacer_after_position"] == 16
    assert restore["anchor"] == "spacer_paragraph"


def test_overlapping_regions_preserve_last_object_type():
    regions = [
        {"start": 10, "end": 15, "source": "table"},
        {"start": 13, "end": 18, "source": "figure"},
    ]

    result = plan_layout_transitions(regions, normal_columns=2)

    assert result["regions"][0]["final_object_type"] == "figure"
    assert result["regions"][0]["final_object_position"] == 18


def test_unmapped_image_reports_are_rejected():
    from docx import Document
    import pytest

    document = Document()
    document.add_paragraph("Example")

    with pytest.raises(ValueError, match="Unmapped image reports"):
        collect_layout_regions(
            document,
            [],
            [],
            [{"layout_recommendation": "FULL_WIDTH"}],
        )
