
from app.services.formatting_evidence_aggregator import (
    aggregate_formatting_evidence,
)


def make_evidence(index, alignment="justify", bold=False, indent=0):
    return {
        "location": {
            "container": "body",
            "paragraph": index,
        },
        "properties": {
            "alignment": {
                "value": alignment,
                "source": "direct_formatting",
                "status": "verified",
            },
            "space_before_pt": {
                "value": indent,
                "source": "direct_formatting",
                "status": "verified",
            },
        },
        "runs": [
            {
                "index": 0,
                "text": "Sample text",
                "properties": {
                    "bold": {
                        "value": bold,
                        "source": "direct_formatting",
                        "status": "verified",
                    },
                },
            }
        ],
    }


def make_mapping(evidence):
    return {
        "template_role": "body",
        "evidence": {
            "formatting_evidence": evidence,
        },
    }


def test_consistent_paragraph_values_are_aggregated():
    evidence = [
        make_evidence(0),
        make_evidence(1),
    ]

    result = aggregate_formatting_evidence(
        [make_mapping(evidence)]
    )

    rule = result["roles"]["body"]["paragraph_rules"]["alignment"]

    assert rule["value"] == "justify"
    assert rule["status"] == "consistent"
    assert rule["sample_count"] == 2


def test_conflicting_values_are_not_guessed():
    evidence = [
        make_evidence(0, alignment="justify"),
        make_evidence(1, alignment="center"),
    ]

    result = aggregate_formatting_evidence(
        [make_mapping(evidence)]
    )

    rule = result["roles"]["body"]["paragraph_rules"]["alignment"]

    assert rule["value"] is None
    assert rule["status"] == "conflict"


def test_explicit_false_is_preserved():
    evidence = [
        make_evidence(0, bold=False),
        make_evidence(1, bold=False),
    ]

    result = aggregate_formatting_evidence(
        [make_mapping(evidence)]
    )

    rule = result["roles"]["body"]["run_rules"]["bold"]

    assert rule["value"] is False
    assert rule["status"] == "consistent"


def test_explicit_zero_is_preserved():
    evidence = [
        make_evidence(0, indent=0),
        make_evidence(1, indent=0),
    ]

    result = aggregate_formatting_evidence(
        [make_mapping(evidence)]
    )

    rule = result["roles"]["body"]["paragraph_rules"]["space_before_pt"]

    assert rule["value"] == 0
    assert rule["status"] == "consistent"


def test_duplicate_template_paragraphs_are_counted_once():
    evidence = make_evidence(0)

    mappings = [
        make_mapping([evidence]),
        make_mapping([evidence]),
        make_mapping([evidence]),
    ]

    result = aggregate_formatting_evidence(mappings)

    role = result["roles"]["body"]

    assert role["template_paragraph_count"] == 1
    assert role["paragraph_sample_count"] == 1


def test_unknown_values_remain_unknown():
    evidence = make_evidence(0)
    evidence["properties"]["alignment"] = {
        "value": None,
        "source": None,
        "status": "unknown",
    }

    result = aggregate_formatting_evidence(
        [make_mapping([evidence])]
    )

    rule = result["roles"]["body"]["paragraph_rules"]["alignment"]

    assert rule["value"] is None
    assert rule["status"] == "unknown"


def test_insufficient_samples_are_not_marked_consistent():
    result = aggregate_formatting_evidence(
        [make_mapping([make_evidence(0)])]
    )

    rule = result["roles"]["body"]["paragraph_rules"]["alignment"]

    assert rule["value"] == "justify"
    assert rule["status"] == "insufficient_samples"


def test_mixed_run_bold_values_are_reported_as_conflict():
    evidence = [
        make_evidence(0, bold=True),
        make_evidence(1, bold=False),
    ]

    result = aggregate_formatting_evidence(
        [make_mapping(evidence)]
    )

    rule = result["roles"]["body"]["run_rules"]["bold"]

    assert rule["status"] == "conflict"
    assert rule["value"] is None

def test_low_coverage_is_not_marked_consistent():
    evidence = [
        make_evidence(0),
        make_evidence(1),
        make_evidence(2),
        make_evidence(3),
        make_evidence(4),
    ]

    for item in evidence[1:]:
        item["properties"]["alignment"]["value"] = None

    result = aggregate_formatting_evidence(
        [make_mapping(evidence)]
    )

    rule = result["roles"]["body"]["paragraph_rules"]["alignment"]

    assert rule["value"] == "justify"
    assert rule["status"] == "insufficient_coverage"
    assert rule["coverage"] == 0.2


def test_high_coverage_can_be_consistent():
    evidence = [
        make_evidence(0),
        make_evidence(1),
        make_evidence(2),
        make_evidence(3),
        make_evidence(4),
    ]

    evidence[4]["properties"]["alignment"]["value"] = None

    result = aggregate_formatting_evidence(
        [make_mapping(evidence)]
    )

    rule = result["roles"]["body"]["paragraph_rules"]["alignment"]

    assert rule["status"] == "consistent"
    assert rule["coverage"] == 0.8


def test_aggregator_reads_central_template_evidence():
    evidence = [
        make_evidence(0, alignment="justify"),
        make_evidence(1, alignment="justify"),
    ]

    mappings = [
        {
            "template_role": "body",
            "evidence": {
                "template_sample_sections": [
                    {"paragraph_index": 0, "section": 1},
                    {"paragraph_index": 1, "section": 1},
                ],
                "formatting_evidence_count": 2,
            },
        }
    ]

    result = aggregate_formatting_evidence(
        mappings,
        template_formatting_evidence={
            "paragraphs": evidence,
        },
    )

    rule = result["roles"]["body"]["paragraph_rules"]["alignment"]

    assert rule["value"] == "justify"
    assert rule["status"] == "consistent"
    assert rule["sample_count"] == 2