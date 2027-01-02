
"""Publisher-independent template-to-manuscript mapping engine.

Analyses a journal template and manuscript, then produces a structured
formatting plan. This service does not modify either DOCX document.
"""

from io import BytesIO

from docx import Document

from app.services.manuscript_analyser import (
    analyse_manuscript,
    identify_section,
)
from app.services.document_classifier import classify_document
from app.services.template_analyser_v2 import analyse_journal_template_v2
from app.services.template_intelligence import (
    analyse_journal_template_complete,
)
from app.services.layout_planner import build_layout_plan
from app.services.figure_caption_mapper import map_objects_to_captions


ROLE_CANDIDATES = {
    "title": ["title", "document_title"],
    "abstract": ["abstract"],
    "keywords": ["keywords", "keyword"],
    "author_metadata": [
        "author_metadata",
        "author",
        "centered_metadata",
    ],
    "author_or_affiliation": [
        "author_or_affiliation",
        "author",
        "affiliation",
        "centered_metadata",
    ],
    "front_matter": ["front_matter", "body"],
    "main_heading": [
        "main_heading",
        "heading",
        "numbered_heading",
    ],
    "subheading": ["subheading", "secondary_heading"],
    "body": ["body", "normal"],
    "references_heading": [
        "references_heading",
        "reference_heading",
        "main_heading",
    ],
    "reference": ["reference", "references"],
    "reference_note": ["reference", "body"],
    "caption": ["caption", "figure_caption", "table_caption"],
}


def _match_template_rule(manuscript_role, role_rules):
    """Find the closest available template role."""

    candidates = ROLE_CANDIDATES.get(manuscript_role, [])

    for candidate in candidates:
        rule = role_rules.get(candidate)

        if rule and rule.get("sample_count", 0) > 0:
            exact_match = candidate == manuscript_role

            return {
                "template_role": candidate,
                "formatting_rules": rule,
                "status": "matched",
                "confidence": "medium" if exact_match else "low",
                "confidence_score": round(
                    min(0.95, (0.72 if exact_match else 0.52)
                        + min(rule.get("sample_count", 0), 5) * 0.04),
                    2,
                ),
                "confidence_basis": "semantic_role_match_only",
            }



    return {
        "template_role": None,
        "formatting_rules": {},
        "status": "unmatched",
        "confidence": "low",
        "confidence_score": 0.0,
        "confidence_basis": "no_matching_template_role",
    }




def _build_paragraph_mappings(
    classifications,
    template_analysis,
    deep_formatting_evidence,
):
    """Map manuscript paragraphs to template rules and section evidence."""

    role_rules = template_analysis.get("role_rules", {})
    template_profiles = template_analysis.get(
        "paragraph_profiles", []
    )

    # Deep evidence uses original body paragraph indices in location.
    body_evidence_by_index = {}

    for item in deep_formatting_evidence.get("paragraphs", []):
        location = item.get("location", {})

        if location.get("container") == "body":
            paragraph_index = location.get("paragraph")

            if paragraph_index is not None:
                body_evidence_by_index[paragraph_index] = item

    mappings = []

    for paragraph in classifications:
        manuscript_role = paragraph["role"]

        match = _match_template_rule(
            manuscript_role,
            role_rules,
        )

        template_samples = [
            item
            for item in template_profiles
            if item.get("role") == match["template_role"]
        ] if match["template_role"] else []

        template_evidence = []

        for sample in template_samples:
            evidence = body_evidence_by_index.get(
                sample["index"]
            )

            if evidence is not None:
                template_evidence.append(evidence)

        # Preserve the section associated with every matching sample.
        section_counts = {}

        for sample in template_samples:
            section = sample.get("section")

            if section is not None:
                section_counts[section] = (
                    section_counts.get(section, 0) + 1
                )

        section_candidates = [
            {
                "section": section,
                "sample_count": count,
            }
            for section, count in sorted(section_counts.items())
        ]

        if len(section_candidates) == 1:
            section_status = "SINGLE_CANDIDATE"
        elif len(section_candidates) > 1:
            section_status = "MULTIPLE_CANDIDATES"
        else:
            section_status = "UNKNOWN"

        mappings.append({
            "manuscript_paragraph_index": paragraph["index"],
            "manuscript_text": paragraph["text"],
            "manuscript_role": manuscript_role,
            "manuscript_alignment": paragraph.get("alignment"),
            "template_role": match["template_role"],
            "status": match["status"],
            "confidence": match["confidence"],
            "confidence_score": match.get("confidence_score", 0.0),
            "confidence_basis": match["confidence_basis"],
            "formatting_rules": match["formatting_rules"],

            "template_section_mapping": {
                "status": section_status,
                "candidate_sections": section_candidates,
                "candidate_section_ids": [
                    item["section"]
                    for item in section_candidates
                ],
            },

            "evidence": {
                "template_sample_count": len(template_samples),
                "template_sample_indices": [
                    item["index"]
                    for item in template_samples[:10]
                ],
                "template_sample_sections": [
                    {
                        "paragraph_index": item["index"],
                        "section": item.get("section"),
                        "role": item.get("role"),
                    }
                    for item in template_samples
                ],
                "evidence_source": "central_template_formatting_evidence",
                "formatting_evidence_count": len(template_evidence),
            },
        })

    return mappings


def _find_missing_template_sections(template_analysis, manuscript_analysis):
    """Report recognizable sections present in the sample but absent in the paper.

    Only explicit semantic headings shared by both documents are compared.
    A sample may be an incomplete article, so these are review prompts rather
    than hard requirements or instructions to create content.
    """
    expected = {}
    for paragraph in template_analysis.get("paragraph_profiles", []):
        text = paragraph.get("text_sample", "")
        section_type = identify_section(text)
        if section_type:
            expected.setdefault(section_type, text)

    present = {
        item.get("section_type")
        for item in manuscript_analysis.get("sections", [])
        if item.get("section_type")
    }

    return [
        {
            "section_type": section_type,
            "template_heading": heading,
            "status": "NOT_DETECTED",
            "action": "Review whether this section is required and add it manually if appropriate.",
        }
        for section_type, heading in expected.items()
        if section_type not in present
    ]


def _resolve_object_template_section(
    object_record,
    paragraph_mappings,
    max_context_distance=8,
):
    """
    Resolve an object's likely template section using manuscript context.

    Does not assume manuscript section numbers match template section IDs.
    Ambiguous template candidates remain unresolved.
    """

    mappings_by_index = {
        item["manuscript_paragraph_index"]: item
        for item in paragraph_mappings
    }

    caption_index = object_record.get("caption_paragraph")
    object_index = object_record.get("object_paragraph")

    def get_section_candidates(paragraph_index):
        if paragraph_index is None:
            return None

        mapping = mappings_by_index.get(paragraph_index)

        if mapping is None:
            return None

        section_mapping = mapping.get(
            "template_section_mapping", {}
        )

        candidates = section_mapping.get(
            "candidate_section_ids", []
        )

        if len(candidates) == 1:
            return {
                "section": candidates[0],
                "paragraph_index": paragraph_index,
                "role": mapping.get("manuscript_role"),
            }

        return None

    # Prefer the matched caption paragraph.
    caption_result = get_section_candidates(caption_index)

    if caption_result is not None:
        return {
            "status": "RESOLVED",
            "template_section": caption_result["section"],
            "resolution_method": "CAPTION_PARAGRAPH",
            "evidence": caption_result,
        }

    # Next, use the paragraph containing the figure.
    object_result = get_section_candidates(object_index)

    if object_result is not None:
        return {
            "status": "RESOLVED",
            "template_section": object_result["section"],
            "resolution_method": "OBJECT_PARAGRAPH",
            "evidence": object_result,
        }

    # Use surrounding mapped paragraphs as contextual evidence.
    anchor_index = (
        caption_index
        if caption_index is not None
        else object_index
    )

    if anchor_index is None:
        return {
            "status": "UNKNOWN",
            "template_section": None,
            "resolution_method": "NO_PARAGRAPH_LOCATION",
            "evidence": None,
        }

    preceding = [
        item
        for item in paragraph_mappings
        if item["manuscript_paragraph_index"] < anchor_index
        and anchor_index - item["manuscript_paragraph_index"]
        <= max_context_distance
    ]

    preceding.sort(
        key=lambda item: item["manuscript_paragraph_index"],
        reverse=True,
    )

    for item in preceding:
        result = get_section_candidates(
            item["manuscript_paragraph_index"]
        )

        if result is not None:
            return {
                "status": "RESOLVED",
                "template_section": result["section"],
                "resolution_method": "PRECEDING_CONTEXT",
                "evidence": result,
            }

    following = [
        item
        for item in paragraph_mappings
        if item["manuscript_paragraph_index"] > anchor_index
        and item["manuscript_paragraph_index"] - anchor_index
        <= max_context_distance
    ]

    following.sort(
        key=lambda item: item["manuscript_paragraph_index"]
    )

    for item in following:
        result = get_section_candidates(
            item["manuscript_paragraph_index"]
        )

        if result is not None:
            return {
                "status": "RESOLVED",
                "template_section": result["section"],
                "resolution_method": "FOLLOWING_CONTEXT",
                "evidence": result,
            }

    return {
        "status": "UNKNOWN",
        "template_section": None,
        "resolution_method": "NO_UNAMBIGUOUS_CONTEXT",
        "evidence": None,
    }


def _build_object_geometry_resolver(
    manuscript_document,
    paragraph_mappings,
    template_sections,
):
    """
    Build a resolver that selects template geometry separately
    for each figure or table.

    Unknown and ambiguous section mappings return None.
    """

    section_geometries = {
        item["section"]: item
        for item in template_sections
        if item.get("section") is not None
    }

    caption_report = map_objects_to_captions(
        manuscript_document,
        search_distance=4,
    )

    figure_mappings = caption_report.get(
        "figure_mappings", []
    )

    table_mappings = caption_report.get(
        "table_mappings", []
    )

    resolutions = {}

    def geometry_resolver(location):
        if not isinstance(location, dict):
            return None

        # Identify figures by their image paragraph location.
        if "paragraph_index" in location:
            paragraph_index = location.get("paragraph_index")
            body_position = location.get("body_position")

            candidates = [
                item
                for item in figure_mappings
                if item.get("object_paragraph") == paragraph_index
            ]

            # Prefer an exact body-position match when available.
            if body_position is not None:
                exact = [
                    item
                    for item in candidates
                    if item.get("object_position") == body_position
                ]

                if exact:
                    candidates = exact

            mapping = candidates[0] if len(candidates) == 1 else None

            object_record = {
                "object_paragraph": paragraph_index,
                "caption_paragraph": (
                    mapping.get("caption_paragraph")
                    if mapping else None
                ),
            }

            object_type = "FIGURE"

            object_key = (
                object_type,
                body_position,
                paragraph_index,
                location.get("table_index"),
            )

        # Identify tables by their table index.
        elif "table_index" in location:
            table_index = location.get("table_index")

            candidates = [
                item
                for item in table_mappings
                if item.get("table_index") == table_index
            ]

            mapping = candidates[0] if len(candidates) == 1 else None

            object_record = {
                "object_paragraph": None,
                "caption_paragraph": (
                    mapping.get("caption_paragraph")
                    if mapping else None
                ),
            }

            object_type = "TABLE"

            object_key = (
                object_type,
                location.get("body_position"),
                table_index,
            )

        else:
            return None

        resolution = _resolve_object_template_section(
            object_record,
            paragraph_mappings,
        )

        resolutions[object_key] = resolution

        if resolution.get("status") != "RESOLVED":
            return None

        section_id = resolution.get("template_section")

        return section_geometries.get(section_id)

    return geometry_resolver, resolutions


def build_template_manuscript_mapping(
    template_bytes,
    manuscript_bytes,
    include_layout=True,
    columns=2,
):
    """
    Analyse both DOCX documents and produce a formatting plan.

    Neither uploaded document is modified.
    """

    if not template_bytes:
        raise ValueError("Journal template document is empty.")

    if not manuscript_bytes:
        raise ValueError("Manuscript document is empty.")

    # Analyse template using existing semantic and deep analyzers.
    template_analysis = analyse_journal_template_v2(
        template_bytes
    )

    deep_template_analysis = analyse_journal_template_complete(
        template_bytes
    )

    # Analyse manuscript structure.
    manuscript_analysis = analyse_manuscript(
        manuscript_bytes
    )

    manuscript_document = Document(
        BytesIO(manuscript_bytes)
    )

    classifications = classify_document(
        manuscript_document
    )

    # Map manuscript roles to template roles.
    deep_inspection = deep_template_analysis.get(
        "deep_inspection", {}
    )

    deep_formatting_evidence = deep_inspection.get(
        "formatting_evidence", {}
    )

    mappings = _build_paragraph_mappings(
        classifications,
        template_analysis,
        deep_formatting_evidence,
    )
    matched = [
        item for item in mappings
        if item["status"] == "matched"
    ]

    unmatched = [
        item for item in mappings
        if item["status"] == "unmatched"
    ]

    warnings = []

    missing_sections = _find_missing_template_sections(
        template_analysis,
        manuscript_analysis,
    )

    if unmatched:
        warnings.append(
            f"{len(unmatched)} manuscript paragraphs "
            "have no matching template formatting rule."
        )

    if missing_sections:
        warnings.append(
            f"{len(missing_sections)} recognizable template section(s) "
            "were not detected in the manuscript and need author review."
        )


    # Analyse figure and table placement without modifying the DOCX.
    layout_plan = None

    if include_layout:
        try:
            template_sections = (
                template_analysis.get("page", {}).get(
                    "sections", []
                )
            )

            geometry_resolver, object_resolutions = (
                _build_object_geometry_resolver(
                    manuscript_document,
                    mappings,
                    template_sections,
                )
            )

            # Do not apply the first template section globally.
            # Each object resolves its own section geometry.
            layout_plan = build_layout_plan(
                manuscript_document,
                columns=columns,
                target_geometry=None,
                geometry_resolver=geometry_resolver,
            )

            for layout_object in layout_plan.get("objects", []):
                section_resolution = (
                    _resolve_object_template_section(
                        layout_object,
                        mappings,
                    )
                )

                layout_object[
                    "template_section_mapping"
                ] = section_resolution

                section_id = section_resolution.get(
                    "template_section"
                )

                geometry = (
                    {
                        key: value
                        for key, value in template_sections[
                            next(
                                index
                                for index, item in enumerate(
                                    template_sections
                                )
                                if item.get("section") == section_id
                            )
                        ].items()
                    }
                    if (
                        section_resolution.get("status")
                        == "RESOLVED"
                        and any(
                            item.get("section") == section_id
                            for item in template_sections
                        )
                    )
                    else None
                )

                layout_object["template_geometry_section"] = (
                    section_id
                    if geometry is not None
                    else None
                )

                # Preserve the exact publisher geometry selected for
                # this individual figure or table.
                layout_object["template_geometry"] = geometry

                if geometry is None:
                    layout_object["geometry_resolution_status"] = (
                        "UNKNOWN"
                    )
                else:
                    layout_object["geometry_resolution_status"] = (
                        "RESOLVED"
                    )

        except Exception as error:
            warnings.append(
                "Figure/table layout analysis failed: "
                f"{type(error).__name__}: {error}"
            )



    # Expose serializable object-level geometry resolutions.
    # The internal callable resolver remains private to M3.
    object_geometry_resolutions = []

    if layout_plan is not None:
        for item in layout_plan.get("objects", []):
            object_geometry_resolutions.append({
                "object_type": item.get("object_type"),
                "object_number": item.get("object_number"),

                # Object identity
                "object_position": item.get("object_position"),
                "object_paragraph": item.get("object_paragraph"),
                "body_position": item.get("body_position"),
                "paragraph_index": item.get("paragraph_index"),
                "table_index": item.get("table_index"),
                "container": item.get("container"),
                "local_paragraph_index": item.get(
                    "local_paragraph_index"
                ),

                # Publisher geometry resolution
                "status": item.get(
                    "geometry_resolution_status", "UNKNOWN"
                ),
                "template_section": item.get(
                    "template_geometry_section"
                ),
                "geometry": item.get("template_geometry"),
            })


    # Identify template roles that have no manuscript counterpart.
    manuscript_roles = {
        item["role"] for item in classifications
    }

    unused_template_roles = [
        role
        for role, rule in template_analysis.get(
            "role_rules", {}
        ).items()
        if role not in manuscript_roles
        and rule.get("sample_count", 0) > 0
    ]

    # Build the final structured result.
    total = len(mappings)

    return {
        "status": "success",
        "engine": "template_manuscript_mapper",
        "documents_modified": False,

        "template_analysis": {
            "page": template_analysis.get("page", {}),
            "role_rules": template_analysis.get(
                "role_rules", {}
            ),
            "formatting_evidence": deep_formatting_evidence,
            "deep_inspection": deep_inspection,
            "document_statistics": template_analysis.get(
                "document_statistics", {}
            ),
            "deep_intelligence_summary": deep_template_analysis.get(
                "summary", {}
            ),
            "deep_intelligence_limitations": deep_template_analysis.get(
                "limitations", []
            ),
        },

        "manuscript_analysis": manuscript_analysis,

        "paragraph_mappings": mappings,

        "summary": {
            "total_paragraphs": total,
            "matched_paragraphs": len(matched),
            "unmatched_paragraphs": len(unmatched),
            "match_rate": round(
                len(matched) / total * 100, 2
            ) if total else 0,
            "figure_count": manuscript_analysis[
                "statistics"
            ]["figure_count"],
            "table_count": manuscript_analysis[
                "statistics"
            ]["table_count"],
            "unused_template_roles": unused_template_roles,
            "missing_template_sections": len(missing_sections),
        },

        "unmatched_elements": unmatched,
        "missing_sections": missing_sections,
        "unresolved_issues": [
            *[
                {
                    "type": "unmatched_paragraph",
                    "paragraph_index": item.get("manuscript_paragraph_index"),
                    "text": item.get("manuscript_text"),
                    "status": item.get("status"),
                }
                for item in unmatched
            ],
            *[
                {"type": "missing_section", **item}
                for item in missing_sections
            ],
        ],

        "layout_plan": layout_plan,

        "object_geometry_resolutions": object_geometry_resolutions,

        "warnings": warnings,

        "limitations": [
            "Role matching is deterministic and based on available semantic classifications.",
            "Formatting rules are limited to properties extracted by the template analyser.",
            "A matching role does not guarantee complete visual formatting equivalence.",
            "Headers, footers, numbering, equations and complex OOXML structures require additional mapping and validation.",
            "Figure and table placement recommendations do not modify the manuscript.",
            "Uncertain or unsupported formatting properties must not be treated as verified.",
        ],
    }
