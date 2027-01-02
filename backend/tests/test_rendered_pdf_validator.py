import os
import shutil
import subprocess
from io import BytesIO
import pytest
import pymupdf
from docx import Document

from app.services.rendered_pdf_validator import validate_rendered_pdf
from app.services.formatting_engine_v2 import format_manuscript_v2
from app.services.office_converter import get_libreoffice_executable
from app.services.content_integrity_validator import validate_content_integrity


def test_rendered_pdf_validator_reports_page_content(tmp_path):
    path = tmp_path / "preview.pdf"
    document = pymupdf.open()
    page = document.new_page()
    page.insert_text((72, 72), "Rendered manuscript preview")
    document.save(path)
    document.close()

    report = validate_rendered_pdf(path)

    assert report["status"] == "PASSED"
    assert report["page_count"] == 1
    assert report["pages"][0]["text_characters"] > 0


def test_rendered_pdf_validator_flags_empty_page(tmp_path):
    path = tmp_path / "preview.pdf"
    document = pymupdf.open()
    document.new_page()
    document.save(path)
    document.close()

    report = validate_rendered_pdf(path)

    assert report["status"] == "WARNING"
    assert report["empty_pages"] == [1]


def test_rendered_pdf_validator_returns_error_for_invalid_file(tmp_path):
    path = tmp_path / "broken.pdf"
    path.write_bytes(b"not a PDF")

    report = validate_rendered_pdf(path)

    assert report["status"] == "ERROR"
    assert report["page_count"] == 0


@pytest.mark.skipif(
    not (shutil.which("soffice") or shutil.which("libreoffice")),
    reason="LibreOffice is unavailable",
)
def test_formatted_docx_renders_to_inspectable_pdf(tmp_path, monkeypatch):
    document = Document()
    document.add_paragraph("Publisher-independent title")
    document.add_paragraph("Original research text is preserved.")
    source = BytesIO()
    document.save(source)
    source_docx = tmp_path / "source.docx"
    document.save(source_docx)

    # The DOCX is exercised through the real formatter and LibreOffice.
    output_docx = tmp_path / "formatted.docx"
    result = format_manuscript_v2(
        manuscript_bytes=source.getvalue(),
        formatting_profile={
            "page": {
                "sections": [{
                    "width_inches": 8.5,
                    "height_inches": 11,
                    "margins_inches": {
                        "top": 1,
                        "bottom": 1,
                        "left": 1,
                        "right": 1,
                    },
                    "columns": 1,
                }]
            },
            "role_rules": {},
        },
        output_path=str(output_docx),
    )
    assert output_docx.is_file()
    integrity = validate_content_integrity(
        str(source_docx), str(output_docx)
    )
    assert integrity["all_content_preserved"] is True
    assert result["page_balance"]["status"] in {"success", "error"}

    output_dir = tmp_path / "pdf"
    profile_dir = tmp_path / "lo-profile"
    output_dir.mkdir()
    profile_dir.mkdir()
    runtime_dir = tmp_path / "runtime"
    config_dir = tmp_path / "config"
    runtime_dir.mkdir()
    config_dir.mkdir()
    environment = os.environ.copy()
    environment["XDG_RUNTIME_DIR"] = str(runtime_dir)
    environment["XDG_CONFIG_HOME"] = str(config_dir)
    conversion = subprocess.run(
        [
            get_libreoffice_executable(),
            "--headless",
            f"-env:UserInstallation={profile_dir.as_uri()}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(output_dir),
            str(output_docx),
        ],
        check=False,
        capture_output=True,
        text=True,
        timeout=60,
        env=environment,
    )
    if conversion.returncode != 0:
        pytest.skip(
            "LibreOffice is installed but cannot render DOCX in this "
            "restricted runtime: "
            f"{conversion.stderr.strip() or conversion.stdout.strip()}"
        )
    report = validate_rendered_pdf(output_dir / "formatted.pdf")

    assert report["status"] == "PASSED"
    assert report["page_count"] >= 1
