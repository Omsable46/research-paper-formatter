
import json
import re
import urllib.request
import urllib.error


import os

OLLAMA_BASE_URL = os.getenv(
    "OLLAMA_BASE_URL",
    "http://127.0.0.1:11434"
).rstrip("/")

OLLAMA_URL = f"{OLLAMA_BASE_URL}/api/generate"

OLLAMA_MODEL = os.getenv(
    "OLLAMA_MODEL",
    "qwen2.5:3b"
)
try:
    # AI is optional; cap the wait so deterministic analysis remains usable
    # when a local Ollama instance is missing or unresponsive.
    TIMEOUT_SECONDS = max(
        1.0,
        min(float(os.getenv("OLLAMA_TIMEOUT_SECONDS", "15")), 120.0),
    )
except ValueError:
    TIMEOUT_SECONDS = 15.0


SYSTEM_PROMPT = """
You are an expert academic journal formatting analyst.

Compare the supplied journal template profile and raw manuscript analysis.

Return ONLY valid JSON. Do not use markdown.

Rules:
1. The journal template profile is the source of formatting rules.
2. Never invent fonts, sizes, margins, columns, or spacing.
3. Identify manuscript sections and map them to journal formatting roles.
4. Identify missing journal-required sections.
5. Identify figures, tables, references, headers and footers that need attention.
6. Never rewrite research content or invent citations, results, authors, or data.
7. If evidence is insufficient, use null and explain the uncertainty.
8. Distinguish detected facts from recommendations.

Return this exact structure:

{
  "status": "success",
  "journal_type": "string",
  "manuscript_type": "string",
  "section_mapping": [
    {
      "manuscript_section": "string",
      "journal_role": "string",
      "confidence": 0.0
    }
  ],
  "required_sections": [],
  "missing_sections": [],
  "formatting_observations": [],
  "figure_observations": [],
  "table_observations": [],
  "reference_observations": [],
  "header_footer_observations": [],
  "warnings": [],
  "overall_confidence": 0.0
}
"""


def _extract_json(response_text):
    """Extract JSON from the model response."""

    text = response_text.strip()

    text = re.sub(r"^```(?:json)?\s*", "", text)
    text = re.sub(r"\s*```$", "", text)

    start = text.find("{")
    end = text.rfind("}")

    if start == -1 or end == -1:
        raise ValueError("AI did not return a JSON object.")

    return json.loads(text[start:end + 1])


def _validate_plan(plan):
    """Validate the model response before storing it."""

    required_keys = {
        "status",
        "journal_type",
        "manuscript_type",
        "section_mapping",
        "required_sections",
        "missing_sections",
        "formatting_observations",
        "figure_observations",
        "table_observations",
        "reference_observations",
        "header_footer_observations",
        "warnings",
        "overall_confidence",
    }

    if not isinstance(plan, dict):
        raise ValueError("AI response must be a JSON object.")

    missing = required_keys - set(plan)

    if missing:
        raise ValueError(
            f"AI response is missing fields: {sorted(missing)}"
        )

    if not isinstance(plan["section_mapping"], list):
        raise ValueError("Invalid section_mapping.")

    list_fields = [
        "required_sections",
        "missing_sections",
        "formatting_observations",
        "figure_observations",
        "table_observations",
        "reference_observations",
        "header_footer_observations",
        "warnings",
    ]

    for field in list_fields:
        if not isinstance(plan[field], list):
            raise ValueError(f"Invalid AI field: {field}")

    confidence = plan["overall_confidence"]

    if not isinstance(confidence, (int, float)):
        raise ValueError("Invalid overall confidence.")

    if not 0 <= confidence <= 1:
        raise ValueError("Confidence must be between 0 and 1.")

    for item in plan["section_mapping"]:
        if not isinstance(item, dict):
            raise ValueError("Invalid section mapping entry.")

        score = item.get("confidence", 0)

        if not isinstance(score, (int, float)) or not 0 <= score <= 1:
            raise ValueError("Invalid section mapping confidence.")

    plan["status"] = "success"

    return plan


def analyse_with_ai(template_profile, manuscript_analysis):
    """
    Compare the extracted journal template and manuscript
    using the locally installed Ollama model.

    Returns a structured plan or a non-blocking error result.
    """

    payload = {
        "model": OLLAMA_MODEL,
        "system": SYSTEM_PROMPT,
        "prompt": json.dumps(
            {
                "journal_template": template_profile,
                "manuscript": manuscript_analysis,
            },
            ensure_ascii=False,
        ),
        "stream": False,
        "format": "json",
        "options": {
            "temperature": 0.1,
            "num_ctx": 8192,
        },
    }

    request = urllib.request.Request(
        OLLAMA_URL,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )

    try:
        with urllib.request.urlopen(
            request,
            timeout=TIMEOUT_SECONDS,
        ) as response:
            result = json.loads(response.read().decode("utf-8"))

        model_response = result.get("response", "")

        if not model_response:
            raise ValueError("Ollama returned an empty response.")

        plan = _extract_json(model_response)
        plan = _validate_plan(plan)

        plan["model"] = OLLAMA_MODEL
        plan["provider"] = "local_ollama"

        return plan

    except urllib.error.URLError as exc:
        return {
            "status": "unavailable",
            "provider": "local_ollama",
            "model": OLLAMA_MODEL,
            "error": str(exc.reason),
            "warnings": [
                "Local AI analysis was unavailable. "
                "Deterministic document analysis remains available."
            ],
        }

    except Exception as exc:
        return {
            "status": "failed",
            "provider": "local_ollama",
            "model": OLLAMA_MODEL,
            "error": f"{type(exc).__name__}: {str(exc)}",
            "warnings": [
                "AI analysis failed validation or processing. "
                "Deterministic document analysis remains available."
            ],
        }
