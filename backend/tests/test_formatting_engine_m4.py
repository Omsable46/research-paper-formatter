from io import BytesIO

import pytest
from docx import Document
from docx.shared import Pt

from app.services import formatting_engine_v2


def make_manuscript():
    document = Document()
    document.add_paragraph("Research Paper Title")
    document.add_paragraph("This is the research body.")
    stream = BytesIO()
    document.save(stream)
    return stream.getvalue()


def make_mapping():
    return {
        "status": "success",
        "paragraph_mappings": [
            {
                "manuscript_paragraph_index": 0,
                "manuscript_role": "title",
                "status": "matched",
                "formatting_rules": {
                    "font": "Arial",
                    "font_size_pt": 18,
                    "alignment": "center",
                },
            },
            {
                "manuscript_paragraph_index": 1,
                "manuscript_role": "body",
                "status": "unmatched",
                "formatting_rules": {},
            },
        ],
    }


def run_formatter(tmp_path, mapping, monkeypatch=None):
    if monkeypatch is not None:
        monkeypatch.setattr(
            formatting_engine_v2,
            "analyze_page_balance",
            lambda path: {"status": "skipped"},
        )

    output_path = tmp_path / "formatted.docx"

    result = formatting_engine_v2.format_manuscript_v2(
        manuscript_bytes=make_manuscript(),
        formatting_profile={"page": {}, "role_rules": {}},
        output_path=str(output_path),
        mapping_result=mapping,
    )

    return output_path, result


def test_m4_applies_m3_paragraph_formatting(tmp_path, monkeypatch):
    output_path, result = run_formatter(
        tmp_path, make_mapping(), monkeypatch
    )

    document = Document(str(output_path))
    title = document.paragraphs[0]

    assert title.alignment == 1
    assert title.runs[0].font.name == "Arial"
    assert title.runs[0].font.size == Pt(18)

    report = result["paragraph_formatting"]
    assert report["mode"] == "m3_mapping"
    assert report["matched"] == 1
    assert report["unmatched"] == 1


def test_m4_does_not_reclassify_paragraphs(tmp_path, monkeypatch):
    def unexpected_classification(*args, **kwargs):
        raise AssertionError(
            "Legacy paragraph classifier must not run in M3 mode."
        )

    monkeypatch.setattr(
        formatting_engine_v2,
        "classify_paragraph",
        unexpected_classification,
    )

    output_path, result = run_formatter(
        tmp_path, make_mapping(), monkeypatch
    )

    assert output_path.is_file()
    assert result["paragraph_formatting"]["mode"] == "m3_mapping"


def test_m4_rejects_unsuccessful_mapping(tmp_path, monkeypatch):
    with pytest.raises(ValueError, match="M3 mapping result"):
        run_formatter(
            tmp_path,
            {"status": "failed", "paragraph_mappings": []},
            monkeypatch,
        )


def test_m4_preserves_unmatched_paragraph_formatting(
    tmp_path, monkeypatch
):
    output_path, _ = run_formatter(
        tmp_path, make_mapping(), monkeypatch
    )

    document = Document(str(output_path))
    body = document.paragraphs[1]

    assert body.text == "This is the research body."
    assert body.runs[0].font.name is None
    assert body.runs[0].font.size is None


from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

from app.services.formatting_engine_v2 import (
    apply_aggregated_paragraph_format,
    apply_aggregated_run_format,
)


def test_applies_consistent_paragraph_formatting():
    document = Document()
    paragraph = document.add_paragraph("Test paragraph")

    rules = {
        "alignment": {
            "value": "justify",
            "status": "consistent",
            "coverage": 1.0,
            "sample_count": 5,
        },
        "space_after_pt": {
            "value": 6.0,
            "status": "consistent",
            "coverage": 1.0,
            "sample_count": 5,
        },
        "line_spacing": {
            "value": {
                "value": 18.0,
                "unit": "pt",
                "line_rule": "exact",
            },
            "status": "consistent",
            "coverage": 1.0,
            "sample_count": 5,
        },
    }

    applied = apply_aggregated_paragraph_format(
        paragraph, rules
    )

    assert paragraph.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
    assert paragraph.paragraph_format.space_after == Pt(6)
    assert paragraph.paragraph_format.line_spacing == Pt(18)
    assert "alignment" in applied
    assert "space_after_pt" in applied
    assert "line_spacing" in applied


def test_does_not_apply_insufficient_coverage():
    document = Document()
    paragraph = document.add_paragraph("Test paragraph")

    rules = {
        "alignment": {
            "value": "center",
            "status": "insufficient_coverage",
            "coverage": 0.2,
            "sample_count": 1,
        },
    }

    applied = apply_aggregated_paragraph_format(
        paragraph, rules
    )

    assert paragraph.alignment is None
    assert applied == []


def test_preserves_explicit_zero_spacing():
    document = Document()
    paragraph = document.add_paragraph("Test paragraph")

    rules = {
        "space_after_pt": {
            "value": 0,
            "status": "consistent",
            "coverage": 1.0,
            "sample_count": 4,
        },
    }

    applied = apply_aggregated_paragraph_format(
        paragraph, rules
    )

    assert paragraph.paragraph_format.space_after == Pt(0)
    assert "space_after_pt" in applied


def test_applies_only_consistent_observed_run_emphasis():
    document = Document()
    paragraph = document.add_paragraph()
    paragraph.add_run("Title ")
    paragraph.add_run("with emphasis")
    rules = {
        "bold": {
            "value": True,
            "status": "consistent",
            "sample_count": 4,
            "coverage": 1.0,
        },
        "italic": {
            "value": False,
            "status": "insufficient_coverage",
            "sample_count": 1,
            "coverage": 0.25,
        },
    }

    applied = apply_aggregated_run_format(
        paragraph,
        rules,
        {"minimum_samples": 2, "minimum_coverage": 0.8},
    )

    assert all(run.bold is True for run in paragraph.runs)
    assert all(run.italic is None for run in paragraph.runs)
    assert applied == ["bold"]
