"""Build a unified, evidence-based document validation report."""


def _status(passed):
    return "PASSED" if passed else "WARNING"


def build_validation_report(
    integrity_report,
    preservation_report,
    format_result,
    template_profile,
    reference_result=None,
    compliance_report=None,
):
    """Combine preservation, structure and formatting evidence."""

    integrity_checks = integrity_report.get("checks", {})

    content_checks = {
        "text": integrity_checks.get("text_content", {}),
        "tables": integrity_checks.get("table_content", {}),
        "equations": integrity_checks.get("equations", {}),
        "images": integrity_checks.get("images", {}),
        "text_boxes": integrity_checks.get("text_boxes", {}),
    }

    content_preserved = bool(
        integrity_report.get("all_content_preserved", False)
    )

    structure_preserved = bool(
        preservation_report.get(
            "all_content_objects_preserved", False
        )
    )

    content_preservation = {
        "status": _status(content_preserved),
        "checks": content_checks,
    }

    document_structure = {
        "status": _status(structure_preserved),
        "comparisons": preservation_report.get("comparisons", {}),
        "layout_changes": {
            "paragraph_structure_changed": preservation_report.get(
                "paragraph_structure_changed", False
            ),
            "section_structure_changed": preservation_report.get(
                "section_structure_changed", False
            ),
        },
    }

    formatting_compliance = {
        "status": "NOT_VALIDATED",
        "reason": (
            "Independent formatting compliance validation was not supplied."
        ),
        "formatting_operations": {
            "paragraph_formatting": format_result.get(
                "paragraph_formatting"
            ),
            "column_layout": format_result.get("column_layout"),
            "table_layout": format_result.get(
                "adaptive_table_layout"
            ),
            "figure_layout": format_result.get("figure_layout"),
            "coordinated_layout": format_result.get(
                "coordinated_document_layout"
            ),
            "reference_formatting": format_result.get(
                "reference_formatting"
            ),
            "table_width_adjustment": format_result.get(
                "table_width_adjustment"
            ),
            "page_balance": format_result.get("page_balance"),
        },
    }

    if compliance_report is not None:
        formatting_compliance.update({
            "status": compliance_report.get("status", "UNKNOWN"),
            "summary": compliance_report.get("summary", {}),
            "checks": compliance_report.get("checks", {}),
            "scope": compliance_report.get("scope", []),
            "limitations": compliance_report.get("limitations", []),
        })

        formatting_compliance.pop("reason", None)

    unsupported_features = list(
        template_profile.get("limitations", [])
    )

    warnings = []

    if not content_preserved:
        warnings.append(
            "One or more content-preservation checks failed."
        )

    if not structure_preserved:
        warnings.append(
            "One or more document-object preservation checks failed."
        )

    compliance_status = formatting_compliance["status"]

    if compliance_status == "NOT_VALIDATED":
        warnings.append(
            "Formatting compliance has not yet been independently validated."
        )
    elif compliance_status == "PARTIAL":
        warnings.append(
            "Formatting compliance validation is partial; some properties "
            "remain unknown or are not implemented."
        )
    elif compliance_status == "FAILED":
        warnings.append(
            "One or more formatting compliance checks failed."
        )
    elif compliance_status == "UNKNOWN":
        warnings.append(
            "Formatting compliance could not be determined from available "
            "evidence."
        )

    if reference_result:
        reference_warning = reference_result.get("warning")
        if reference_warning:
            warnings.append(reference_warning)

    page_balance = format_result.get("page_balance") or {}
    if page_balance.get("status") == "error":
        warnings.append(
            page_balance.get(
                "message",
                "Page-balance analysis failed."
            )
        )

    coordinated_layout = (
        format_result.get("coordinated_document_layout") or {}
    )

    if coordinated_layout.get("regions_skipped", 0):
        warnings.append(
            f"{coordinated_layout['regions_skipped']} layout region(s) "
            "could not be applied."
        )

    overall_status = (
        "PASSED"
        if (
            content_preserved
            and structure_preserved
            and compliance_status == "PASSED"
        )
        else "WARNING"
    )

    return {
        "overall_status": overall_status,
        "content_preservation": content_preservation,
        "document_structure": document_structure,
        "formatting_compliance": formatting_compliance,
        "unsupported_features": unsupported_features,
        "warnings": warnings,
        "summary": {
            "content_preservation_status": content_preservation[
                "status"
            ],
            "document_structure_status": document_structure[
                "status"
            ],
            "formatting_compliance_status": compliance_status,
            "overall_status": overall_status,
        },
    }
