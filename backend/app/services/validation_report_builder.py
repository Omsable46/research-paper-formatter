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
    mapping_result=None,
):
    """Combine preservation, structure and formatting evidence."""

    integrity_checks = integrity_report.get("checks", {})

    content_checks = {
        "text": integrity_checks.get("text_content", {}),
        "tables": integrity_checks.get("table_content", {}),
        "equations": integrity_checks.get("equations", {}),
        "images": integrity_checks.get("images", {}),
        "text_boxes": integrity_checks.get("text_boxes", {}),
        "headers_footers": integrity_checks.get("headers_footers", {}),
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
            "table_formatting": format_result.get("table_formatting"),
            "equation_formatting": format_result.get("equation_formatting"),
            "header_footer_formatting": format_result.get("header_footer_formatting"),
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
    mapping_result = mapping_result or {}
    unresolved_issues = mapping_result.get("unresolved_issues", [])
    missing_sections = mapping_result.get("missing_sections", [])
    manuscript_analysis = mapping_result.get("manuscript_analysis", {})
    manuscript_statistics = manuscript_analysis.get("statistics", {})
    document_elements = manuscript_analysis.get("document_elements", {})
    unverified_feature_warnings = []

    if manuscript_statistics.get("table_count", 0):
        unverified_feature_warnings.append(
            "Table contents are preservation-checked and explicit table/cell properties "
            "are copied from corresponding sample tables; semantic table-role matching "
            "and rendered visual compliance still require review."
        )
    if manuscript_statistics.get("figure_count", 0):
        unverified_feature_warnings.append(
            "Figure objects are preserved and layout-adjusted where possible; "
            "rendered visual fidelity and caption correctness are not verified."
        )
    if manuscript_statistics.get("equation_count", 0):
        unverified_feature_warnings.append(
            "Native equation XML is preservation-checked; equation formatting alignment is applied "
            "only when template evidence is consistent, and equation numbering/layout "
            "still requires rendered review."
        )
    header_footer_keys = (
        "header",
        "first_page_header",
        "even_page_header",
        "footer",
        "first_page_footer",
        "even_page_footer",
    )
    has_header_footer_content = any(
        any(section.get(key) for key in header_footer_keys)
        for section in document_elements.get(
            "headers_footers_by_section", []
        )
    )
    if document_elements.get("page_number_fields") or has_header_footer_content:
        unverified_feature_warnings.append(
            "Existing header/footer content and fields are preservation-checked; paragraph "
            "and run formatting is transferred where a template paragraph matches. "
            "Page-number fields are copied from supported template fields when present; "
            "existing field values are preserved."
        )
    if manuscript_statistics.get("reference_count", 0):
        unverified_feature_warnings.append(
            "Reference text is preserved and formatting is applied only from "
            "detected sample evidence; citation links and bibliographic accuracy are not validated."
        )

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

    if missing_sections:
        warnings.append(
            f"{len(missing_sections)} recognizable template section(s) "
            "were not detected; author review is required."
        )

    if mapping_result.get("warnings"):
        warnings.extend(mapping_result["warnings"])

    warnings.extend(unverified_feature_warnings)
    unsupported_features.extend(unverified_feature_warnings)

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
            and not unresolved_issues
            and not mapping_result.get("warnings")
            and not unverified_feature_warnings
        )
        else "WARNING"
    )

    warnings = list(dict.fromkeys(warnings))

    return {
        "overall_status": overall_status,
        "content_preservation": content_preservation,
        "document_structure": document_structure,
        "formatting_compliance": formatting_compliance,
        "unsupported_features": unsupported_features,
        "unverified_feature_warnings": unverified_feature_warnings,
        "warnings": warnings,
        "missing_sections": missing_sections,
        "unresolved_issues": unresolved_issues,
        "summary": {
            "content_preservation_status": content_preservation[
                "status"
            ],
            "document_structure_status": document_structure[
                "status"
            ],
            "formatting_compliance_status": compliance_status,
            "overall_status": overall_status,
            "missing_section_count": len(missing_sections),
            "unresolved_issue_count": len(unresolved_issues),
            "unverified_feature_count": len(unverified_feature_warnings),
        },
    }
