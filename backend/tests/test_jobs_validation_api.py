import json

from fastapi.testclient import TestClient

from app.main import app
from app.api import jobs


client = TestClient(app)


def test_get_validation_report_from_saved_dictionary(monkeypatch):
    saved_report = {
        "overall_status": "WARNING",
        "content_preservation": {"status": "PASSED"},
        "document_structure": {"status": "PASSED"},
        "formatting_compliance": {"status": "NOT_VALIDATED"},
    }

    monkeypatch.setattr(
        jobs,
        "get_job",
        lambda job_id: {
            "status": "formatted",
            "formatting_report": {
                "validation_report": saved_report
            },
        },
    )

    response = client.get("/api/jobs/test-job/report")

    assert response.status_code == 200

    data = response.json()
    assert data["job_id"] == "test-job"
    assert data["formatting_report"]["validation_report"] == saved_report


def test_get_validation_report_from_json_string(monkeypatch):
    saved_report = {
        "overall_status": "WARNING",
        "formatting_compliance": {"status": "NOT_VALIDATED"},
    }

    monkeypatch.setattr(
        jobs,
        "get_job",
        lambda job_id: {
            "status": "formatted",
            "formatting_report": json.dumps({
                "validation_report": saved_report
            }),
        },
    )

    response = client.get("/api/jobs/test-job/report")

    assert response.status_code == 200
    assert (
        response.json()["formatting_report"]["validation_report"]
        == saved_report
    )


def test_report_returns_404_when_job_does_not_exist(monkeypatch):
    monkeypatch.setattr(jobs, "get_job", lambda job_id: None)

    response = client.get("/api/jobs/missing-job/report")

    assert response.status_code == 404


def test_report_returns_404_when_report_is_missing(monkeypatch):
    monkeypatch.setattr(
        jobs,
        "get_job",
        lambda job_id: {
            "status": "analysed",
            "formatting_report": None,
        },
    )

    response = client.get("/api/jobs/test-job/report")

    assert response.status_code == 404


def test_report_preserves_job_status(monkeypatch):
    monkeypatch.setattr(
        jobs,
        "get_job",
        lambda job_id: {
            "status": "formatted",
            "formatting_report": {
                "validation_report": {
                    "overall_status": "WARNING"
                }
            },
        },
    )

    response = client.get("/api/jobs/test-job/report")

    assert response.status_code == 200
    assert response.json()["job_status"] == "formatted"
