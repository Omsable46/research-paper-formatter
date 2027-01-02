
from io import BytesIO

import pytest
from docx import Document
from docx.shared import Pt

from app.services.template_manuscript_mapper import (
    build_template_manuscript_mapping,
)
from app.services.template_manuscript_mapper import (
    _build_paragraph_mappings,
)

def make_template():
    document = Document()

    title = document.add_paragraph()
    title.alignment = 1
    run = title.add_run("Sample Journal Title")
    run.bold = True
    run.font.size = Pt(18)

    document.add_paragraph("Abstract")
    document.add_paragraph("Sample abstract text.")

    heading = document.add_paragraph("1. Introduction")
    heading.style = "Heading 1"

    body = document.add_paragraph("Sample journal body paragraph.")

    stream = BytesIO()
    document.save(stream)
    return stream.getvalue()


def make_manuscript():
    document = Document()

    title = document.add_paragraph()
    title.alignment = 1
    title.add_run("Research Manuscript Title").bold = True

    document.add_paragraph("Abstract")
    document.add_paragraph("This is the research abstract.")
    document.add_paragraph("Keywords: research, formatting, documents")

    heading = document.add_paragraph("1. Introduction")
    heading.style = "Heading 1"

    document.add_paragraph(
        "This is the main research content of the manuscript."
    )

    stream = BytesIO()
    document.save(stream)
    return stream.getvalue()


def test_mapper_returns_structured_mapping():
    result = build_template_manuscript_mapping(
        make_template(),
        make_manuscript(),
        include_layout=False,
    )

    assert result["status"] == "success"
    assert result["engine"] == "template_manuscript_mapper"
    assert "paragraph_mappings" in result
    assert "summary" in result
    assert "unmatched_elements" in result


def test_mapper_detects_manuscript_sections():
    result = build_template_manuscript_mapping(
        make_template(),
        make_manuscript(),
        include_layout=False,
    )

    manuscript = result["manuscript_analysis"]

    assert manuscript["title"] == "Research Manuscript Title"
    assert manuscript["abstract"] is not None
    assert len(manuscript["keywords"]) == 3


def test_mapper_records_formatting_rules_and_evidence():
    result = build_template_manuscript_mapping(
        make_template(),
        make_manuscript(),
        include_layout=False,
    )

    for item in result["paragraph_mappings"]:
        assert "status" in item
        assert "confidence" in item
        assert "formatting_rules" in item
        assert "evidence" in item


def test_mapper_summary_counts_are_consistent():
    result = build_template_manuscript_mapping(
        make_template(),
        make_manuscript(),
        include_layout=False,
    )


def test_mapper_reports_template_section_missing_from_manuscript():
    template = Document(BytesIO(make_template()))
    template.add_paragraph("Appendix")
    template_stream = BytesIO()
    template.save(template_stream)

    result = build_template_manuscript_mapping(
        template_stream.getvalue(),
        make_manuscript(),
        include_layout=False,
    )

    assert result["missing_sections"] == [
        {
            "section_type": "appendix",
            "template_heading": "Appendix",
            "status": "NOT_DETECTED",
            "action": "Review whether this section is required and add it manually if appropriate.",
        }
    ]
    assert result["summary"]["missing_template_sections"] == 1
    assert any(
        issue["type"] == "missing_section"
        for issue in result["unresolved_issues"]
    )

    summary = result["summary"]

    assert (
        summary["matched_paragraphs"]
        + summary["unmatched_paragraphs"]
        == summary["total_paragraphs"]
    )


def test_mapper_rejects_empty_template():
    with pytest.raises(ValueError, match="template document is empty"):
        build_template_manuscript_mapping(
            b"",
            make_manuscript(),
            include_layout=False,
        )


def test_mapper_rejects_empty_manuscript():
    with pytest.raises(ValueError, match="Manuscript document is empty"):
        build_template_manuscript_mapping(
            make_template(),
            b"",
            include_layout=False,
        )




def test_mapper_preserves_deep_formatting_evidence():
    result = build_template_manuscript_mapping(
        make_template(),
        make_manuscript(),
        include_layout=False,
    )

    evidence = result["template_analysis"]["formatting_evidence"]

    assert evidence["method"] == (
        "OOXML direct formatting and style inheritance"
    )
    assert evidence["paragraphs"]

    title_mapping = next(
        item
        for item in result["paragraph_mappings"]
        if item["manuscript_role"] == "title"
    )

    assert (
        title_mapping["evidence"]["formatting_evidence_count"] > 0
    )

    assert "formatting_evidence" not in title_mapping["evidence"]

    sample_indices = {
        item["paragraph_index"]
        for item in title_mapping["evidence"][
            "template_sample_sections"
        ]
    }

    central_evidence = [
        item
        for item in evidence["paragraphs"]
        if item.get("location", {}).get("container") == "body"
        and item.get("location", {}).get("paragraph") in sample_indices
    ]

    assert central_evidence



def test_mapper_preserves_direct_run_formatting_source():
    result = build_template_manuscript_mapping(
        make_template(),
        make_manuscript(),
        include_layout=False,
    )

    title_mapping = next(
        item
        for item in result["paragraph_mappings"]
        if item["manuscript_role"] == "title"
    )

    sample_indices = {
        item["paragraph_index"]
        for item in title_mapping["evidence"][
            "template_sample_sections"
        ]
    }

    template_evidence = result["template_analysis"][
        "formatting_evidence"
    ]["paragraphs"]

    title_evidence = next(
        item
        for item in template_evidence
        if item.get("location", {}).get("container") == "body"
        and item.get("location", {}).get("paragraph") in sample_indices
    )

    run_properties = [
        run["properties"]
        for run in title_evidence["runs"]
    ]

    assert any(
        properties["bold"]["value"] is True
        and properties["bold"]["source"] == "direct_formatting"
        for properties in run_properties
    )



def test_mapper_keeps_unknown_formatting_properties_unknown():
    result = build_template_manuscript_mapping(
        make_template(),
        make_manuscript(),
        include_layout=False,
    )

    evidence = result["template_analysis"]["formatting_evidence"]

    title_evidence = next(
        item
        for item in evidence["paragraphs"]
        if item["location"].get("container") == "body"
        and item["location"].get("paragraph") == 0
    )

    title_run = title_evidence["runs"][0]

    color = title_run["properties"]["color"]

    assert color["value"] is None
    assert color["status"] == "unknown"
    assert color["confidence"] == 0.0


def test_mapper_preserves_single_template_section():
    result = build_template_manuscript_mapping(
        make_template(),
        make_manuscript(),
        include_layout=False,
    )

    title_mapping = next(
        item
        for item in result["paragraph_mappings"]
        if item["manuscript_role"] == "title"
    )

    section_mapping = title_mapping["template_section_mapping"]

    assert section_mapping["status"] == "SINGLE_CANDIDATE"
    assert section_mapping["candidate_section_ids"] == [1]

    assert title_mapping["evidence"]["template_sample_sections"]


def test_mapper_reports_multiple_template_section_candidates():
    classifications = [
        {
            "index": 0,
            "text": "Research body paragraph",
            "role": "body",
            "alignment": "LEFT",
        }
    ]

    template_analysis = {
        "role_rules": {
            "body": {
                "sample_count": 3,
            }
        },
        "paragraph_profiles": [
            {"index": 5, "role": "body", "section": 1},
            {"index": 12, "role": "body", "section": 2},
            {"index": 13, "role": "body", "section": 2},
        ],
    }

    deep_evidence = {
        "paragraphs": [],
    }

    mappings = _build_paragraph_mappings(
        classifications,
        template_analysis,
        deep_evidence,
    )

    section_mapping = mappings[0]["template_section_mapping"]

    assert section_mapping["status"] == "MULTIPLE_CANDIDATES"
    assert section_mapping["candidate_section_ids"] == [1, 2]

    assert section_mapping["candidate_sections"] == [
        {"section": 1, "sample_count": 1},
        {"section": 2, "sample_count": 2},
    ]




def test_object_section_resolver_uses_caption_paragraph():
    from app.services.template_manuscript_mapper import (
        _resolve_object_template_section,
    )

    mappings = [
        {
            "manuscript_paragraph_index": 5,
            "manuscript_role": "caption",
            "template_section_mapping": {
                "candidate_section_ids": [2],
            },
        }
    ]

    result = _resolve_object_template_section(
        {"caption_paragraph": 5},
        mappings,
    )

    assert result["status"] == "RESOLVED"
    assert result["template_section"] == 2
    assert result["resolution_method"] == "CAPTION_PARAGRAPH"


def test_object_section_resolver_uses_preceding_context():
    from app.services.template_manuscript_mapper import (
        _resolve_object_template_section,
    )

    mappings = [
        {
            "manuscript_paragraph_index": 10,
            "manuscript_role": "body",
            "template_section_mapping": {
                "candidate_section_ids": [2],
            },
        }
    ]

    result = _resolve_object_template_section(
        {"caption_paragraph": 12},
        mappings,
    )

    assert result["status"] == "RESOLVED"
    assert result["template_section"] == 2
    assert result["resolution_method"] == "PRECEDING_CONTEXT"


def test_object_section_resolver_preserves_ambiguous_context():
    from app.services.template_manuscript_mapper import (
        _resolve_object_template_section,
    )

    mappings = [
        {
            "manuscript_paragraph_index": 10,
            "manuscript_role": "body",
            "template_section_mapping": {
                "candidate_section_ids": [1, 2],
            },
        }
    ]

    result = _resolve_object_template_section(
        {"caption_paragraph": 10},
        mappings,
    )

    assert result["status"] == "UNKNOWN"
    assert result["template_section"] is None


def test_object_section_resolver_handles_missing_location():
    from app.services.template_manuscript_mapper import (
        _resolve_object_template_section,
    )

    result = _resolve_object_template_section(
        {},
        [],
    )

    assert result["status"] == "UNKNOWN"
    assert result["resolution_method"] == "NO_PARAGRAPH_LOCATION"


def test_layout_objects_include_template_section_mapping():
    result = build_template_manuscript_mapping(
        make_template(),
        make_manuscript(),
        include_layout=True,
    )

    assert result["layout_plan"] is not None

    for layout_object in result["layout_plan"]["objects"]:
        assert "template_section_mapping" in layout_object

        section_mapping = layout_object["template_section_mapping"]

        assert section_mapping["status"] in {
            "RESOLVED",
            "UNKNOWN",
        }



def test_geometry_resolver_selects_figure_section_geometry(monkeypatch):
    from app.services import template_manuscript_mapper as mapper

    monkeypatch.setattr(
        mapper,
        "map_objects_to_captions",
        lambda *args, **kwargs: {
            "figure_mappings": [
                {
                    "object_paragraph": 5,
                    "object_position": 6,
                    "caption_paragraph": 6,
                }
            ],
            "table_mappings": [],
        },
    )

    paragraph_mappings = [
        {
            "manuscript_paragraph_index": 6,
            "manuscript_role": "caption",
            "template_section_mapping": {
                "candidate_section_ids": [2],
            },
        }
    ]

    section_one = {
        "section": 1,
        "columns": 1,
        "page_width_inches": 8.5,
    }

    section_two = {
        "section": 2,
        "columns": 2,
        "page_width_inches": 8.5,
    }

    resolver, resolutions = mapper._build_object_geometry_resolver(
        Document(),
        paragraph_mappings,
        [section_one, section_two],
    )

    result = resolver({
        "paragraph_index": 5,
        "body_position": 5,
        "container": "body",
    })

    assert result == section_two
    assert resolutions[
        ("FIGURE", 5, 5, None)
    ]["template_section"] == 2


def test_geometry_resolver_selects_table_section_geometry(monkeypatch):
    from app.services import template_manuscript_mapper as mapper

    monkeypatch.setattr(
        mapper,
        "map_objects_to_captions",
        lambda *args, **kwargs: {
            "figure_mappings": [],
            "table_mappings": [
                {
                    "table_index": 0,
                    "object_position": 4,
                    "caption_paragraph": 5,
                }
            ],
        },
    )

    paragraph_mappings = [
        {
            "manuscript_paragraph_index": 5,
            "manuscript_role": "caption",
            "template_section_mapping": {
                "candidate_section_ids": [2],
            },
        }
    ]

    section_one = {
        "section": 1,
        "columns": 1,
    }

    section_two = {
        "section": 2,
        "columns": 2,
    }

    resolver, resolutions = mapper._build_object_geometry_resolver(
        Document(),
        paragraph_mappings,
        [section_one, section_two],
    )

    result = resolver({
        "table_index": 0,
        "body_position": 4,
        "container": "body",
    })

    assert result == section_two
    assert resolutions[
        ("TABLE", 4, 0)
    ]["template_section"] == 2


def test_geometry_resolver_returns_none_for_ambiguous_section(
    monkeypatch,
):
    from app.services import template_manuscript_mapper as mapper

    monkeypatch.setattr(
        mapper,
        "map_objects_to_captions",
        lambda *args, **kwargs: {
            "figure_mappings": [
                {
                    "object_paragraph": 5,
                    "object_position": 5,
                    "caption_paragraph": 6,
                }
            ],
            "table_mappings": [],
        },
    )

    paragraph_mappings = [
        {
            "manuscript_paragraph_index": 6,
            "manuscript_role": "caption",
            "template_section_mapping": {
                "candidate_section_ids": [1, 2],
            },
        }
    ]

    resolver, resolutions = mapper._build_object_geometry_resolver(
        Document(),
        paragraph_mappings,
        [
            {"section": 1, "columns": 1},
            {"section": 2, "columns": 2},
        ],
    )

    result = resolver({
        "paragraph_index": 5,
        "body_position": 5,
        "container": "body",
    })

    assert result is None
    assert resolutions[
        ("FIGURE", 5, 5, None)
    ]["status"] == "UNKNOWN"


def test_geometry_resolver_handles_missing_section_geometry(
    monkeypatch,
):
    from app.services import template_manuscript_mapper as mapper

    monkeypatch.setattr(
        mapper,
        "map_objects_to_captions",
        lambda *args, **kwargs: {
            "figure_mappings": [
                {
                    "object_paragraph": 5,
                    "object_position": 5,
                    "caption_paragraph": 6,
                }
            ],
            "table_mappings": [],
        },
    )

    paragraph_mappings = [
        {
            "manuscript_paragraph_index": 6,
            "manuscript_role": "caption",
            "template_section_mapping": {
                "candidate_section_ids": [3],
            },
        }
    ]

    resolver, resolutions = mapper._build_object_geometry_resolver(
        Document(),
        paragraph_mappings,
        [
            {"section": 1, "columns": 1},
            {"section": 2, "columns": 2},
        ],
    )

    result = resolver({
        "paragraph_index": 5,
        "body_position": 5,
        "container": "body",
    })

    assert result is None
    assert resolutions[
        ("FIGURE", 5, 5, None)
    ]["template_section"] == 3
