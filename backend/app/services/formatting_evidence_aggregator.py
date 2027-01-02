
"""Aggregate template formatting evidence without inventing rules."""

from collections import Counter


PARAGRAPH_PROPERTIES = (
    "alignment",
    "space_before_pt",
    "space_after_pt",
    "line_spacing",
    "left_indent_pt",
    "right_indent_pt",
    "first_line_indent_pt",
    "hanging_indent_pt",
)

RUN_PROPERTIES = (
    "font_name",
    "font_size_pt",
    "bold",
    "italic",
    "color",
)


def _freeze(value):
    """Convert nested values into stable, hashable representations."""
    if isinstance(value, dict):
        return tuple(
            sorted((key, _freeze(item)) for key, item in value.items())
        )
    if isinstance(value, list):
        return tuple(_freeze(item) for item in value)
    if isinstance(value, tuple):
        return tuple(_freeze(item) for item in value)
    return value


def _deduplicate_evidence(records):
    """Deduplicate by original template location."""
    unique = {}
    anonymous = []

    for record in records:
        location = record.get("location")

        if not isinstance(location, dict):
            anonymous.append(record)
            continue

        key = _freeze(location)

        if key not in unique:
            unique[key] = record

    return list(unique.values()) + anonymous



def _aggregate_property(
    records,
    property_name,
    minimum_samples=2,
    minimum_coverage=0.8,
):
    """Aggregate a property using agreement and evidence coverage."""
    observed = []

    for record in records:
        properties = record.get("properties", {})
        evidence = properties.get(property_name, {})

        if not isinstance(evidence, dict):
            continue

        value = evidence.get("value")

        if value is None:
            continue

        observed.append({
            "value": value,
            "source": evidence.get("source"),
            "status": evidence.get("status"),
        })

    total_records = len(records)
    observed_count = len(observed)

    coverage = (
        observed_count / total_records
        if total_records else 0.0
    )

    base = {
        "value": None,
        "confidence": 0.0,
        "sample_count": observed_count,
        "total_sample_count": total_records,
        "coverage": round(coverage, 4),
    }

    if not observed:
        return {
            **base,
            "status": "unknown",
            "value_counts": {},
        }

    counts = Counter(
        _freeze(item["value"]) for item in observed
    )

    if len(counts) > 1:
        return {
            **base,
            "status": "conflict",
            "value_counts": {
                repr(key): count
                for key, count in counts.items()
            },
        }

    common_value = observed[0]["value"]

    if coverage < minimum_coverage:
        status = "insufficient_coverage"
    elif observed_count < minimum_samples:
        status = "insufficient_samples"
    else:
        status = "consistent"

    return {
        **base,
        "value": common_value,
        "status": status,
        "confidence": (
            round(coverage, 4)
            if status == "consistent" else 0.0
        ),
        "value_counts": {
            repr(_freeze(common_value)): observed_count
        },
        "sources": sorted({
            item["source"]
            for item in observed
            if item["source"] is not None
        }),
    }



def aggregate_formatting_evidence(
    mappings,
    minimum_samples=2,
    minimum_coverage=0.8,
    template_formatting_evidence=None,
):
    """
    Aggregate unique template formatting evidence by manuscript role.

    Evidence is resolved from the central template evidence store when
    available. Legacy inline evidence remains supported.
    """
    role_groups = {}

    central_evidence_by_index = {}

    if isinstance(template_formatting_evidence, dict):
        for record in template_formatting_evidence.get("paragraphs", []):
            if not isinstance(record, dict):
                continue

            location = record.get("location", {})

            if (
                isinstance(location, dict)
                and location.get("container") == "body"
                and isinstance(location.get("paragraph"), int)
            ):
                central_evidence_by_index[
                    location["paragraph"]
                ] = record

    for mapping in mappings:
        if not isinstance(mapping, dict):
            continue

        role = mapping.get("template_role")

        if not role:
            continue

        evidence = []

        mapping_evidence = mapping.get("evidence", {})

        if not isinstance(mapping_evidence, dict):
            mapping_evidence = {}

        sample_sections = mapping_evidence.get(
            "template_sample_sections", []
        )

        if central_evidence_by_index and isinstance(
            sample_sections, list
        ):
            for sample in sample_sections:
                if not isinstance(sample, dict):
                    continue

                paragraph_index = sample.get("paragraph_index")

                record = central_evidence_by_index.get(
                    paragraph_index
                )

                if record is not None:
                    evidence.append(record)

        else:
            # Backward compatibility for existing callers and tests.
            evidence = mapping_evidence.get(
                "formatting_evidence", []
            )

        if not isinstance(evidence, list) or not evidence:
            continue

        role_groups.setdefault(role, []).extend(evidence)

    results = {}

    for role, evidence_records in role_groups.items():
        unique_records = _deduplicate_evidence(evidence_records)

        paragraph_records = [
            record for record in unique_records
            if record.get("location", {}).get("container") == "body"
        ]

        paragraph_rules = {
            property_name: _aggregate_property(
                paragraph_records,
                property_name,
                minimum_samples,
                minimum_coverage=minimum_coverage,
            )
            for property_name in PARAGRAPH_PROPERTIES
        }

        run_samples = []

        for record in unique_records:
            for run in record.get("runs", []):
                run_samples.append({
                    "template_location": record.get("location"),
                    "run_index": run.get("index"),
                    "text": run.get("text"),
                    "properties": run.get("properties", {}),
                })

        run_rules = {
            property_name: _aggregate_property(
                run_samples,
                property_name,
                minimum_samples,
                minimum_coverage=minimum_coverage,
            )
            for property_name in RUN_PROPERTIES
        }

        results[role] = {
            "template_paragraph_count": len(unique_records),
            "paragraph_sample_count": len(paragraph_records),
            "paragraph_rules": paragraph_rules,
            "run_sample_count": len(run_samples),
            "run_rules": run_rules,
        }

    return {
        "method": "deduplicated_evidence_consensus",
        "minimum_samples": minimum_samples,
        "roles": results,
        "minimum_coverage": minimum_coverage,
    }
