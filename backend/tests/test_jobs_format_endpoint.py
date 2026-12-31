import json

from fastapi.testclient import TestClient

from app.main import app
from app.api import jobs


client = TestClient(app)


def setup_format_mocks(monkeypatch, tmp_path):
    sample = tmp_path / "sample.docx"
    manuscript = tmp_path / "manuscript.docx"

    sample.write_bytes(b"sample")
    manuscript.write_bytes(b"manuscript")

    output_dir = tmp_path / "outputs"
    output_dir.mkdir()

    saved_updates = {}

    monkeypatch.setattr(jobs, "OUTPUT_DIR", output_dir)

    monkeypatch.setattr(
        jobs,
        "get_job",
        lambda job_id: {
            "status": "analysed",
            "sample_path": str(sample),
            "manuscript_path": str(manuscript),
            "template_profile": json.dumps({
                "sections": [{"columns": 2}],
                "limitations": ["Visual positioning requires PDF inspection."],
            }),
        },
    )

    def fake_update_job(job_id, **updates):
        saved_updates.update(updates)
        return {
            "status": updates.get("status", "formatted"),
            **updates,
        }

    monkeypatch.setattr(jobs, "update_job", fake_update_job)

    monkeypatch.setattr(
        jobs,
        "analyse_reference_template",
        lambda sample_bytes: {
            "success": True,
            "formatting_rules": {"style": "numeric"},
        },
    )

    monkeypatch.setattr(
        jobs,
        "build_template_manuscript_mapping",
        lambda **kwargs: {"status": "success", "paragraph_mappings": []},
    )

    def fake_formatter(**kwargs):
        output = kwargs["output_path"]
        with open(output, "wb") as file:
            file.write(b"formatted document")

        return {
            "output_file": output,
            "paragraph_formatting": {"matched": 5},
            "column_layout": {"main_content_columns": 2},
            "adaptive_table_layout": {},
            "figure_layout": {},
            "coordinated_document_layout": {
                "regions_applied": 1,
                "regions_skipped": 0,
            },
            "reference_formatting": {},
            "table_width_adjustment": {},
            "page_balance": {"status": "completed"},
        }

    monkeypatch.setattr(
        jobs,
        "format_manuscript_v2",
        fake_formatter,
    )

    monkeypatch.setattr(
        jobs,
        "validate_content_integrity",
        lambda *args: {
            "status": "PASSED",
            "all_content_preserved": True,
            "checks": {
                "text_content": {"identical": True},
                "table_content": {"identical": True},
                "equations": {"identical": True},
                "images": {"identical": True},
                "text_boxes": {"identical": True},
            },
        },
    )

    monkeypatch.setattr(
        jobs,
        "compare_document_objects",
        lambda *args: {
            "status": "PASSED",
            "all_content_objects_preserved": True,
            "paragraph_structure_changed": True,
            "section_structure_changed": False,
            "comparisons": {},
        },
    )

    monkeypatch.setattr(
        jobs,
        "validate_formatting_compliance",
        lambda **kwargs: {
            "status": "PASSED",
            "summary": {
                "status": "PASSED",
                "counts": {
                    "PASSED": 5,
                    "FAILED": 0,
                    "UNKNOWN": 0,
                    "NOT_IMPLEMENTED": 0,
                },
            },
            "checks": {
                "sections": [],
                "paragraphs": [],
            },
            "scope": ["Page dimensions", "Paragraph formatting"],
            "limitations": [],
        },
    )

    return saved_updates


def test_format_endpoint_returns_and_saves_validation_report(
    monkeypatch, tmp_path
):
    saved = setup_format_mocks(monkeypatch, tmp_path)

    response = client.post("/api/jobs/test-job/format")

    assert response.status_code == 200

    data = response.json()

    assert data["status"] == "success"
    assert data["validation_status"] == "PASSED"

    report = data["validation_report"]

    assert report["content_preservation"]["status"] == "PASSED"
    assert report["document_structure"]["status"] == "PASSED"
    assert (
        report["formatting_compliance"]["status"]
        == "PASSED"
    )
    assert report["overall_status"] == "PASSED"

    assert "validation_report" in saved["formatting_report"]
    assert (
        saved["formatting_report"]["validation_report"]
        == report
    )


def test_format_endpoint_preserves_legacy_response_fields(
    monkeypatch, tmp_path
):
    setup_format_mocks(monkeypatch, tmp_path)

    response = client.post("/api/jobs/test-job/format")

    assert response.status_code == 200

    data = response.json()

    assert "content_integrity" in data
    assert "document_preservation" in data
    assert "formatting_report" in data
    assert "overall_validation_status" in data

    assert data["formatting_report"]["overall_validation"] == "PASSED"


def test_format_endpoint_rejects_missing_job(monkeypatch):
    monkeypatch.setattr(jobs, "get_job", lambda job_id: None)

    response = client.post("/api/jobs/missing-job/format")

    assert response.status_code == 404


def test_format_endpoint_rejects_unanalysed_job(monkeypatch):
    monkeypatch.setattr(
        jobs,
        "get_job",
        lambda job_id: {"status": "uploaded"},
    )

    response = client.post("/api/jobs/test-job/format")

    assert response.status_code == 409
