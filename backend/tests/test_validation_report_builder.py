from app.services.validation_report_builder import (
    build_validation_report,
)


def make_integrity_report(passed=True):
    return {
        "status": "PASSED" if passed else "WARNING",
        "all_content_preserved": passed,
        "checks": {
            "text_content": {"identical": passed},
            "table_content": {"identical": passed},
            "equations": {"identical": passed},
            "images": {"identical": passed},
            "text_boxes": {"identical": passed},
            "headers_footers": {"identical": passed},
        },
    }


def make_preservation_report(passed=True):
    return {
        "status": "PASSED" if passed else "WARNING",
        "all_content_objects_preserved": passed,
        "paragraph_structure_changed": True,
        "section_structure_changed": False,
        "comparisons": {
            "tables": {"preserved": passed},
            "images": {"preserved": passed},
        },
    }


def make_format_result():
    return {
        "paragraph_formatting": {"matched": 20},
        "column_layout": {"main_content_columns": 2},
        "adaptive_table_layout": {"status": "completed"},
        "figure_layout": {"status": "completed"},
        "coordinated_document_layout": {
            "regions_applied": 2,
            "regions_skipped": 0,
        },
        "reference_formatting": None,
        "table_width_adjustment": {},
        "page_balance": {"status": "completed"},
    }


def test_successful_preservation_report_is_built():
    report = build_validation_report(
        make_integrity_report(),
        make_preservation_report(),
        make_format_result(),
        {"limitations": []},
    )

    assert report["content_preservation"]["status"] == "PASSED"
    assert report["document_structure"]["status"] == "PASSED"


def test_formatting_compliance_is_not_claimed_as_passed():
    report = build_validation_report(
        make_integrity_report(),
        make_preservation_report(),
        make_format_result(),
        {"limitations": []},
    )

    assert (
        report["formatting_compliance"]["status"]
        == "NOT_VALIDATED"
    )
    assert report["overall_status"] == "WARNING"


def test_content_failure_produces_warning():
    report = build_validation_report(
        make_integrity_report(False),
        make_preservation_report(),
        make_format_result(),
        {"limitations": []},
    )

    assert report["content_preservation"]["status"] == "WARNING"
    assert report["overall_status"] == "WARNING"


def test_structure_failure_produces_warning():
    report = build_validation_report(
        make_integrity_report(),
        make_preservation_report(False),
        make_format_result(),
        {"limitations": []},
    )

    assert report["document_structure"]["status"] == "WARNING"
    assert report["overall_status"] == "WARNING"


def test_template_limitations_are_reported():
    limitations = [
        "Rendered page positions require PDF inspection.",
        "Unsupported OOXML extensions are not fully interpreted.",
    ]

    report = build_validation_report(
        make_integrity_report(),
        make_preservation_report(),
        make_format_result(),
        {"limitations": limitations},
    )

    assert report["unsupported_features"] == limitations


def test_reference_warning_is_included():
    report = build_validation_report(
        make_integrity_report(),
        make_preservation_report(),
        make_format_result(),
        {"limitations": []},
        reference_result={
            "warning": "Reference style could not be detected."
        },
    )

    assert (
        "Reference style could not be detected."
        in report["warnings"]
    )


def test_skipped_layout_regions_are_reported():
    format_result = make_format_result()
    format_result["coordinated_document_layout"][
        "regions_skipped"
    ] = 2

    report = build_validation_report(
        make_integrity_report(),
        make_preservation_report(),
        format_result,
        {"limitations": []},
    )

    assert any(
        "2 layout region(s)" in warning
        for warning in report["warnings"]
    )


def test_page_balance_failure_is_reported():
    format_result = make_format_result()
    format_result["page_balance"] = {
        "status": "error",
        "message": "PDF analysis unavailable.",
    }

    report = build_validation_report(
        make_integrity_report(),
        make_preservation_report(),
        format_result,
        {"limitations": []},
    )

    assert "PDF analysis unavailable." in report["warnings"]


def test_passed_compliance_report_is_included():
    compliance = {
        "status": "PASSED",
        "summary": {"status": "PASSED"},
        "checks": {"sections": [], "paragraphs": []},
        "scope": ["Page dimensions"],
        "limitations": [],
    }

    report = build_validation_report(
        make_integrity_report(),
        make_preservation_report(),
        make_format_result(),
        {"limitations": []},
        compliance_report=compliance,
    )

    assert report["formatting_compliance"]["status"] == "PASSED"
    assert report["formatting_compliance"]["checks"] == compliance["checks"]
    assert report["overall_status"] == "PASSED"
    assert not any(
        "not yet been independently validated" in warning
        for warning in report["warnings"]
    )


def test_partial_compliance_produces_warning():
    compliance = {
        "status": "PARTIAL",
        "summary": {"status": "PARTIAL"},
        "checks": {},
    }

    report = build_validation_report(
        make_integrity_report(),
        make_preservation_report(),
        make_format_result(),
        {"limitations": []},
        compliance_report=compliance,
    )

    assert report["formatting_compliance"]["status"] == "PARTIAL"
    assert report["overall_status"] == "WARNING"
    assert any("partial" in warning.lower() for warning in report["warnings"])


def test_failed_compliance_produces_warning():
    compliance = {
        "status": "FAILED",
        "summary": {"status": "FAILED"},
        "checks": {},
    }

    report = build_validation_report(
        make_integrity_report(),
        make_preservation_report(),
        make_format_result(),
        {"limitations": []},
        compliance_report=compliance,
    )

    assert report["formatting_compliance"]["status"] == "FAILED"
    assert report["overall_status"] == "WARNING"
    assert any("failed" in warning.lower() for warning in report["warnings"])


def test_unknown_compliance_produces_warning():
    compliance = {
        "status": "UNKNOWN",
        "summary": {"status": "UNKNOWN"},
        "checks": {},
    }

    report = build_validation_report(
        make_integrity_report(),
        make_preservation_report(),
        make_format_result(),
        {"limitations": []},
        compliance_report=compliance,
    )

    assert report["formatting_compliance"]["status"] == "UNKNOWN"
    assert report["overall_status"] == "WARNING"
    assert any("could not be determined" in warning for warning in report["warnings"])


def test_unresolved_mapping_prevents_overall_pass():
    compliance = {
        "status": "PASSED",
        "summary": {"status": "PASSED"},
        "checks": {},
    }

    report = build_validation_report(
        make_integrity_report(),
        make_preservation_report(),
        make_format_result(),
        {"limitations": []},
        compliance_report=compliance,
        mapping_result={
            "missing_sections": [{"section_type": "appendix"}],
            "unresolved_issues": [{"type": "missing_section"}],
            "warnings": ["One template section needs author review."],
        },
    )

    assert report["overall_status"] == "WARNING"
    assert report["summary"]["missing_section_count"] == 1
    assert report["summary"]["unresolved_issue_count"] == 1
    assert report["missing_sections"][0]["section_type"] == "appendix"


def test_unverified_manuscript_objects_are_reported_not_called_passed():
    compliance = {
        "status": "PASSED",
        "summary": {"status": "PASSED"},
        "checks": {},
    }
    mapping = {
        "manuscript_analysis": {
            "statistics": {
                "table_count": 1,
                "figure_count": 1,
                "equation_count": 1,
                "reference_count": 2,
            },
            "document_elements": {
                "page_number_fields": [{"instruction": "PAGE"}],
                "headers_footers_by_section": [],
            },
        }
    }

    report = build_validation_report(
        make_integrity_report(),
        make_preservation_report(),
        make_format_result(),
        {"limitations": []},
        compliance_report=compliance,
        mapping_result=mapping,
    )

    assert report["overall_status"] == "WARNING"
    assert report["summary"]["unverified_feature_count"] == 5
    assert any("equation formatting" in warning for warning in report["warnings"])
