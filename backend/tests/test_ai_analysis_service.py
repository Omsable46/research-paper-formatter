import urllib.error

from app.services import ai_analysis_service


def test_local_ai_unavailable_returns_deterministic_fallback(monkeypatch):
    observed = {}

    def unavailable(request, timeout):
        observed["timeout"] = timeout
        raise urllib.error.URLError("connection refused")

    monkeypatch.setattr(
        ai_analysis_service.urllib.request,
        "urlopen",
        unavailable,
    )
    monkeypatch.setattr(ai_analysis_service, "TIMEOUT_SECONDS", 4)

    result = ai_analysis_service.analyse_with_ai(
        template_profile={"page": {"sections": []}},
        manuscript_analysis={"title": "Locally analysed paper"},
    )

    assert result["status"] == "unavailable"
    assert result["provider"] == "local_ollama"
    assert observed["timeout"] == 4
    assert "Deterministic document analysis remains available." in result[
        "warnings"
    ][0]
