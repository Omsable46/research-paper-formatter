import json

from app.api import jobs


def test_pdf_preview_inspection_is_added_to_saved_report(monkeypatch, tmp_path):
    saved = {}
    inspection = {
        "status": "WARNING",
        "page_count": 2,
        "empty_pages": [2],
        "pages": [],
        "warnings": ["No content detected on page 2."],
        "limitations": [],
    }
    monkeypatch.setattr(
        jobs,
        "validate_rendered_pdf",
        lambda path: inspection,
    )
    monkeypatch.setattr(
        jobs,
        "update_job",
        lambda job_id, **updates: saved.update(updates),
    )
    preview = tmp_path / "preview.pdf"
    preview.write_bytes(b"pdf")
    job = {
        "formatting_report": json.dumps({
            "warnings": [],
            "validation_report": {
                "overall_status": "PASSED",
                "summary": {"overall_status": "PASSED"},
                "warnings": [],
            },
        }),
    }

    result = jobs._save_rendered_pdf_validation("job-1", job, preview)

    report = saved["formatting_report"]
    assert result["status"] == inspection["status"]
    assert result["renderer"] == "LibreOffice"
    assert "does not validate Microsoft Word" in result["compatibility_scope"]
    assert report["rendered_pdf_validation"] == result
    assert report["validation_report"]["overall_status"] == "WARNING"
    assert report["validation_report"]["warnings"] == inspection["warnings"]
