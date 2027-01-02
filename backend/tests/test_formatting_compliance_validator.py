from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt

from app.services.formatting_compliance_validator import (
    validate_formatting_compliance,
)


def create_template_profile(doc):
    section = doc.sections[0]

    return {
        "page": {
            "sections": [{
                "width_inches": section.page_width.inches,
                "height_inches": section.page_height.inches,
                "margins_inches": {
                    "top": section.top_margin.inches,
                    "bottom": section.bottom_margin.inches,
                    "left": section.left_margin.inches,
                    "right": section.right_margin.inches,
                },
                "columns": 1,
            }]
        }
    }


def create_mapping():
    return {
        "paragraph_mappings": [{
            "status": "matched",
            "manuscript_paragraph_index": 0,
            "template_role": "body",
            "formatting_rules": {
                "alignment": "left",
                "font": "Arial",
                "font_size_pt": 12,
            },
        }]
    }


def test_matching_page_and_paragraph_formatting_passes(tmp_path):
    doc = Document()
    paragraph = doc.add_paragraph()
    run = paragraph.add_run("Research paper content")
    run.font.name = "Arial"
    run.font.size = Pt(12)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT

    path = tmp_path / "matching.docx"
    doc.save(path)

    profile = create_template_profile(doc)
    report = validate_formatting_compliance(
        path, profile, create_mapping()
    )

    assert report["status"] == "PASSED"
    assert report["summary"]["counts"]["FAILED"] == 0


def test_page_geometry_mismatch_fails(tmp_path):
    doc = Document()
    doc.add_paragraph("Research content")

    path = tmp_path / "geometry.docx"
    doc.save(path)

    profile = create_template_profile(doc)
    profile["page"]["sections"][0]["width_inches"] = 5.0

    report = validate_formatting_compliance(path, profile)

    assert report["status"] == "FAILED"
    assert report["summary"]["counts"]["FAILED"] >= 1


def test_missing_column_evidence_is_unknown(tmp_path):
    doc = Document()
    doc.add_paragraph("Research content")

    path = tmp_path / "unknown_columns.docx"
    doc.save(path)

    profile = {
        "page": {
            "sections": [{
                "width_inches": doc.sections[0].page_width.inches,
                "height_inches": doc.sections[0].page_height.inches,
                "margins_inches": {
                    "top": doc.sections[0].top_margin.inches,
                    "bottom": doc.sections[0].bottom_margin.inches,
                    "left": doc.sections[0].left_margin.inches,
                    "right": doc.sections[0].right_margin.inches,
                },
            }]
        }
    }

    report = validate_formatting_compliance(path, profile)

    column_check = report["checks"]["sections"][0]["checks"]["columns"]
    assert column_check["status"] == "UNKNOWN"


def test_inherited_font_is_unknown_not_failed(tmp_path):
    doc = Document()
    paragraph = doc.add_paragraph()
    paragraph.style = doc.styles["Normal"]
    paragraph.style.font.name = "Arial"
    paragraph.add_run("Inherited font")

    path = tmp_path / "inherited_font.docx"
    doc.save(path)

    profile = create_template_profile(doc)
    mapping = {
        "paragraph_mappings": [{
            "status": "matched",
            "manuscript_paragraph_index": 0,
            "template_role": "body",
            "formatting_rules": {"font": "Arial"},
        }]
    }

    report = validate_formatting_compliance(path, profile, mapping)

    font_check = report["checks"]["paragraphs"][0]["checks"]["font_name"]
    assert font_check["status"] == "UNKNOWN"
    assert report["summary"]["counts"]["FAILED"] == 0


def test_unrecognised_alignment_is_unknown(tmp_path):
    doc = Document()
    doc.add_paragraph("Research content")

    path = tmp_path / "unknown_alignment.docx"
    doc.save(path)

    profile = create_template_profile(doc)
    mapping = {
        "paragraph_mappings": [{
            "status": "matched",
            "manuscript_paragraph_index": 0,
            "template_role": "body",
            "formatting_rules": {"alignment": "distributed"},
        }]
    }

    report = validate_formatting_compliance(path, profile, mapping)

    alignment_check = report["checks"]["paragraphs"][0]["checks"]["alignment"]
    assert alignment_check["status"] == "UNKNOWN"


def test_font_size_mismatch_fails(tmp_path):
    doc = Document()
    paragraph = doc.add_paragraph()
    run = paragraph.add_run("Research content")
    run.font.size = Pt(10)

    path = tmp_path / "font_size.docx"
    doc.save(path)

    profile = create_template_profile(doc)
    mapping = {
        "paragraph_mappings": [{
            "status": "matched",
            "manuscript_paragraph_index": 0,
            "template_role": "body",
            "formatting_rules": {"font_size_pt": 12},
        }]
    }

    report = validate_formatting_compliance(path, profile, mapping)

    size_check = report["checks"]["paragraphs"][0]["checks"]["font_size_pt"]
    assert size_check["status"] == "FAILED"


def test_unmatched_mapping_is_skipped(tmp_path):
    doc = Document()
    doc.add_paragraph("Research content")

    path = tmp_path / "unmatched.docx"
    doc.save(path)

    profile = create_template_profile(doc)
    mapping = {
        "paragraph_mappings": [{
            "status": "unmatched",
            "manuscript_paragraph_index": 0,
            "formatting_rules": {"font": "Arial"},
        }]
    }

    report = validate_formatting_compliance(path, profile, mapping)

    assert report["checks"]["paragraphs"] == []
    assert report["summary"]["counts"]["FAILED"] == 0


def test_column_spacing_is_reported_as_not_implemented(tmp_path):
    doc = Document()
    doc.add_paragraph("Research content")

    path = tmp_path / "column_spacing.docx"
    doc.save(path)

    profile = create_template_profile(doc)
    profile["page"]["sections"][0]["column_spacing_inches"] = 0.25

    report = validate_formatting_compliance(path, profile)

    spacing_check = report["checks"]["sections"][0]["checks"][
        "column_spacing_inches"
    ]
    assert spacing_check["status"] == "NOT_IMPLEMENTED"
    assert report["status"] == "PARTIAL"


def test_aggregated_paragraph_spacing_passes(tmp_path):
    doc = Document()
    paragraph = doc.add_paragraph("Research content")
    paragraph.paragraph_format.space_before = Pt(6)
    paragraph.paragraph_format.space_after = Pt(12)

    path = tmp_path / "aggregated_spacing.docx"
    doc.save(path)

    evidence = {
        "minimum_samples": 2,
        "minimum_coverage": 0.8,
        "roles": {
            "body": {
                "paragraph_rules": {
                    "space_before_pt": {
                        "status": "consistent",
                        "value": 6,
                        "sample_count": 3,
                        "coverage": 1.0,
                    },
                    "space_after_pt": {
                        "status": "consistent",
                        "value": 12,
                        "sample_count": 3,
                        "coverage": 1.0,
                    },
                }
            }
        },
    }

    mapping = {
        "paragraph_mappings": [{
            "status": "matched",
            "manuscript_paragraph_index": 0,
            "template_role": "body",
            "formatting_rules": {},
        }]
    }

    report = validate_formatting_compliance(
        path, create_template_profile(doc), mapping, evidence
    )

    checks = report["checks"]["paragraphs"][0]["aggregated_checks"]
    assert checks["space_before_pt"]["status"] == "PASSED"
    assert checks["space_after_pt"]["status"] == "PASSED"


def test_aggregated_paragraph_spacing_mismatch_fails(tmp_path):
    doc = Document()
    paragraph = doc.add_paragraph("Research content")
    paragraph.paragraph_format.space_after = Pt(4)

    path = tmp_path / "aggregated_spacing_mismatch.docx"
    doc.save(path)

    evidence = {
        "minimum_samples": 2,
        "minimum_coverage": 0.8,
        "roles": {
            "body": {
                "paragraph_rules": {
                    "space_after_pt": {
                        "status": "consistent",
                        "value": 12,
                        "sample_count": 3,
                        "coverage": 1.0,
                    }
                }
            }
        },
    }

    mapping = {
        "paragraph_mappings": [{
            "status": "matched",
            "manuscript_paragraph_index": 0,
            "template_role": "body",
            "formatting_rules": {},
        }]
    }

    report = validate_formatting_compliance(
        path, create_template_profile(doc), mapping, evidence
    )

    check = report["checks"]["paragraphs"][0]["aggregated_checks"][
        "space_after_pt"
    ]
    assert check["status"] == "FAILED"


def test_insufficient_aggregated_evidence_is_not_checked(tmp_path):
    doc = Document()
    doc.add_paragraph("Research content")

    path = tmp_path / "insufficient_evidence.docx"
    doc.save(path)

    evidence = {
        "minimum_samples": 2,
        "minimum_coverage": 0.8,
        "roles": {
            "body": {
                "paragraph_rules": {
                    "space_after_pt": {
                        "status": "insufficient_samples",
                        "value": 12,
                        "sample_count": 1,
                        "coverage": 1.0,
                    }
                }
            }
        },
    }

    mapping = {
        "paragraph_mappings": [{
            "status": "matched",
            "manuscript_paragraph_index": 0,
            "template_role": "body",
            "formatting_rules": {},
        }]
    }

    report = validate_formatting_compliance(
        path, create_template_profile(doc), mapping, evidence
    )

    checks = report["checks"]["paragraphs"][0]["aggregated_checks"]
    assert "space_after_pt" not in checks


def test_consistent_run_emphasis_is_independently_checked(tmp_path):
    doc = Document()
    paragraph = doc.add_paragraph()
    run = paragraph.add_run("Consistently emphasized heading")
    run.bold = True
    run.italic = True
    path = tmp_path / "run_emphasis.docx"
    doc.save(path)

    mapping = {
        "paragraph_mappings": [{
            "status": "matched",
            "manuscript_paragraph_index": 0,
            "template_role": "heading",
            "formatting_rules": {},
        }]
    }
    evidence = {
        "minimum_samples": 2,
        "minimum_coverage": 0.8,
        "roles": {
            "heading": {
                "run_rules": {
                    name: {
                        "status": "consistent",
                        "value": True,
                        "sample_count": 3,
                        "coverage": 1.0,
                    }
                    for name in ("bold", "italic")
                }
            }
        },
    }

    report = validate_formatting_compliance(
        path, create_template_profile(doc), mapping, evidence
    )

    checks = report["checks"]["paragraphs"][0]["aggregated_run_checks"]
    assert checks["bold"]["status"] == "PASSED"
    assert checks["italic"]["status"] == "PASSED"
