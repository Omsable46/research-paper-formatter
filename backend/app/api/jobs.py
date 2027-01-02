import subprocess
import tempfile
import shutil
from fastapi.responses import FileResponse
import json
from pathlib import Path
from uuid import uuid4

from fastapi import APIRouter, HTTPException

from app.services.job_service import get_job, update_job
from app.services.office_converter import get_libreoffice_executable
from app.services.template_intelligence import (
    analyse_journal_template_complete
)

from app.services.manuscript_analyser import (
    analyse_manuscript
)

from app.services.reference_template_analyser import (
    analyse_reference_template
)

from app.services.formatting_engine_v2 import (
    format_manuscript_v2
)

from app.services.template_manuscript_mapper import (
    build_template_manuscript_mapping
)

from app.services.content_integrity_validator import (
    validate_content_integrity
)

from app.services.document_preservation_validator import (
    compare_document_objects
)
from app.services.formatting_compliance_validator import (
    validate_formatting_compliance
)
from app.services.validation_report_builder import (
    build_validation_report,
)

from app.services.ai_analysis_service import analyse_with_ai
from app.services.rendered_pdf_validator import validate_rendered_pdf
router = APIRouter()

PROJECT_ROOT = Path(__file__).resolve().parents[3]
OUTPUT_DIR = PROJECT_ROOT / "storage" / "outputs"


def _save_rendered_pdf_validation(job_id, job, preview_path):
    """Attach local PDF inspection results to the saved report when present."""
    inspection = {
        **validate_rendered_pdf(preview_path),
        "renderer": "LibreOffice",
        "compatibility_scope": (
            "PDF structural/content inspection only; this does not validate "
            "Microsoft Word DOCX rendering or publisher visual fidelity."
        ),
    }
    report_value = job.get("formatting_report")
    if not report_value:
        update_job(job_id, preview_path=str(Path(preview_path).resolve()))
        return inspection

    try:
        report = json.loads(report_value) if isinstance(report_value, str) else report_value
    except (TypeError, json.JSONDecodeError):
        update_job(job_id, preview_path=str(Path(preview_path).resolve()))
        return inspection

    if not isinstance(report, dict):
        update_job(job_id, preview_path=str(Path(preview_path).resolve()))
        return inspection

    report["rendered_pdf_validation"] = inspection
    report_warnings = report.setdefault("warnings", [])
    report_warnings.extend(
        warning for warning in inspection.get("warnings", [])
        if warning not in report_warnings
    )

    validation_report = report.get("validation_report")
    if isinstance(validation_report, dict):
        validation_report["rendered_pdf_validation"] = inspection
        validation_warnings = validation_report.setdefault("warnings", [])
        validation_warnings.extend(
            warning for warning in inspection.get("warnings", [])
            if warning not in validation_warnings
        )
        if inspection.get("status") != "PASSED":
            validation_report["overall_status"] = "WARNING"
            summary = validation_report.setdefault("summary", {})
            summary["overall_status"] = "WARNING"

    update_job(
        job_id,
        preview_path=str(Path(preview_path).resolve()),
        formatting_report=report,
    )
    return inspection


@router.post("/jobs/{job_id}/analyse")
def analyse_job(job_id: str):

    job = get_job(job_id)

    if not job:
        raise HTTPException(status_code=404, detail="Job not found.")

    if job["status"] not in {"uploaded", "failed"}:
        raise HTTPException(
            status_code=409,
            detail=f"Job cannot be analysed from status: {job['status']}"
        )

    sample_path = Path(job["sample_path"])
    manuscript_path = Path(job["manuscript_path"])

    if not sample_path.is_file() or not manuscript_path.is_file():
        raise HTTPException(
            status_code=404,
            detail="One or both uploaded files are missing."
        )

    if sample_path.suffix.lower() != ".docx":
        raise HTTPException(
            status_code=415,
            detail="PDF template analysis is not implemented yet."
        )

    if manuscript_path.suffix.lower() != ".docx":
        raise HTTPException(
            status_code=415,
            detail="The manuscript must be a DOCX file."
        )

    update_job(
        job_id,
        status="analysing",
        error_message=None
    )

    try:
        sample_bytes = sample_path.read_bytes()
        manuscript_bytes = manuscript_path.read_bytes()

        # 1. Reuse saved template profile when a library template is selected.
        if job.get("template_id") and job.get("template_profile"):
            try:
                template_profile = json.loads(job["template_profile"])
            except (TypeError, json.JSONDecodeError):
                raise ValueError(
                    "Saved publisher template profile is invalid."
                )
        else:
            template_profile = analyse_journal_template_complete(sample_bytes)

        # 2. Analyse manuscript structure and content
        manuscript_analysis = analyse_manuscript(manuscript_bytes)

        # 3. Compare both documents using local Qwen AI
        ai_template_context = {
            key: value for key, value in template_profile.items()
            if key != "deep_inspection"
        }
        ai_template_context["deep_inspection_summary"] = (
            template_profile.get("deep_inspection", {}).get("summary", {})
        )
        ai_formatting_plan = analyse_with_ai(
            template_profile=ai_template_context,
            manuscript_analysis=manuscript_analysis,
        )

        # Keep AI recommendations separate from detected template rules.
        template_profile["ai_formatting_plan"] = ai_formatting_plan

        updated_job = update_job(
            job_id,
            status="analysed",
            template_profile=template_profile,
            manuscript_analysis=manuscript_analysis,
            error_message=None
        )

        return {
            "status": "success",
            "message": "Journal template and manuscript analysis completed.",
            "job_id": job_id,
            "job_status": updated_job["status"],
            "template_profile": template_profile,
            "manuscript_analysis": manuscript_analysis,
            "ai_formatting_plan": ai_formatting_plan
        }

    except Exception as exc:
        update_job(
            job_id,
            status="failed",
            error_message=f"{type(exc).__name__}: {str(exc)}"
        )

        raise HTTPException(
            status_code=422,
            detail=f"Document analysis failed: {type(exc).__name__}"
        )


@router.post("/jobs/{job_id}/format")
def format_job(job_id: str):

    # 1. Retrieve job
    job = get_job(job_id)

    if not job:
        raise HTTPException(status_code=404, detail="Job not found.")

    if job["status"] not in {"analysed", "formatted"}:
        raise HTTPException(
            status_code=409,
            detail=f"Job must be analysed before formatting. Current status: {job['status']}"
        )

    sample_path = Path(job["sample_path"])
    manuscript_path = Path(job["manuscript_path"])

    if not sample_path.is_file() or not manuscript_path.is_file():
        raise HTTPException(
            status_code=404,
            detail="One or both original documents are missing."
        )

    if sample_path.suffix.lower() != ".docx":
        raise HTTPException(
            status_code=415,
            detail="Only DOCX journal samples are currently supported."
        )

    if manuscript_path.suffix.lower() != ".docx":
        raise HTTPException(
            status_code=415,
            detail="The manuscript must be a DOCX file."
        )

    # 2. Retrieve saved template profile
    try:
        formatting_profile = json.loads(job["template_profile"])
    except (TypeError, json.JSONDecodeError):
        raise HTTPException(
            status_code=422,
            detail="Saved template profile is missing or invalid. Analyse the job again."
        )

    if not formatting_profile:
        raise HTTPException(
            status_code=422,
            detail="Saved template profile is empty."
        )

    update_job(
        job_id,
        status="formatting",
        error_message=None
    )

    output_path = OUTPUT_DIR / f"formatted_{uuid4().hex}.docx"

    try:
        # 3. Read original documents
        sample_bytes = sample_path.read_bytes()
        manuscript_bytes = manuscript_path.read_bytes()

                # 4. Analyse journal reference formatting.
        # Reference analysis is non-blocking: preserve original references
        # when the journal's reference style cannot be detected.
        reference_result = analyse_reference_template(sample_bytes)

        reference_warning = None

        if reference_result.get("success"):
            reference_rules = reference_result.get("formatting_rules")
            reference_applied = any(
                reference_rules.get(key) is not None
                for key in (
                    "font_name",
                    "font_size_pt",
                    "alignment",
                    "left_indent_inches",
                    "first_line_indent_inches",
                    "space_after_pt",
                )
            ) if isinstance(reference_rules, dict) else False
            if not reference_applied:
                reference_warning = (
                    "The sample did not provide reliable reference-format "
                    "properties; original reference formatting was retained."
                )
        else:
            reference_rules = None
            reference_applied = False
            reference_warning = reference_result.get(
                "error",
                "Reference formatting could not be detected."
            )

        reference_result["applied"] = reference_applied
        reference_result["warning"] = reference_warning
        # 5. Build the M3 template-to-manuscript mapping.
        mapping_result = build_template_manuscript_mapping(
            template_bytes=sample_bytes,
            manuscript_bytes=manuscript_bytes,
            include_layout=True
        )

        # 6. Apply formatting using the M3 mapping.
        format_result = format_manuscript_v2(
            manuscript_bytes=manuscript_bytes,
            formatting_profile=formatting_profile,
            output_path=str(output_path),
            reference_rules=reference_rules,
            mapping_result=mapping_result,
            template_bytes=sample_bytes
        )

        generated_path = Path(format_result["output_file"])

        if not generated_path.is_file():
            raise RuntimeError("Formatted DOCX was not generated.")

        # 6. Validate exact content preservation
        integrity_report = validate_content_integrity(
            str(manuscript_path),
            str(generated_path)
        )

        # 7. Validate document object preservation
        preservation_report = compare_document_objects(
            str(manuscript_path),
            str(generated_path)
        )

        # 8. Independently validate generated DOCX formatting.
        formatting_compliance_report = validate_formatting_compliance(
            formatted_path=str(generated_path),
            template_profile=formatting_profile,
            mapping_result=mapping_result,
            aggregated_formatting_evidence=format_result.get(
                "aggregated_formatting_evidence"
            ),
        )

        # 9. Build unified validation report.
        validation_report = build_validation_report(
            integrity_report=integrity_report,
            preservation_report=preservation_report,
            format_result=format_result,
            template_profile=formatting_profile,
            reference_result=reference_result,
            compliance_report=formatting_compliance_report,
            mapping_result=mapping_result,
        )

        # Retain the legacy preservation-only validation field.
        validation_passed = (
            integrity_report["all_content_preserved"]
            and preservation_report["all_content_objects_preserved"]
        )

        formatting_report = {
            "formatting": format_result,
            "template_manuscript_mapping": mapping_result,
            "ai_analysis": formatting_profile.get("ai_formatting_plan"),
            "reference_analysis": reference_result,
            "warnings": validation_report["warnings"],
            "content_integrity": integrity_report,
            "document_preservation": preservation_report,
            "overall_validation": (
                "PASSED" if validation_passed else "WARNING"
            ),
            "validation_report": validation_report,
        }

        # 9. Save job result
        updated_job = update_job(
            job_id,
            status="formatted",
            output_path=str(generated_path.resolve()),
            formatting_report=formatting_report,
            error_message=None
        )

        return {
            "status": "success",
            "message": (
                "Formatting completed."
                if validation_report["overall_status"] == "PASSED"
                else "Formatting completed with validation warnings; review the report before submission."
            ),
            "job_id": job_id,
            "job_status": updated_job["status"],
            "output_filename": generated_path.name,
            "output_path": str(generated_path.resolve()),
            "validation_status": validation_report["overall_status"],
            "overall_validation_status": validation_report["overall_status"],
            "content_integrity": integrity_report,
            "document_preservation": preservation_report,
            "validation_report": validation_report,
            "formatting_report": formatting_report
        }

    except Exception as exc:
        output_path.unlink(missing_ok=True)

        update_job(
            job_id,
            status="failed",
            error_message=f"{type(exc).__name__}: {str(exc)}"
        )

        raise HTTPException(
            status_code=422,
            detail=f"Document formatting failed: {type(exc).__name__}: {str(exc)}"
        )


def _get_formatted_output(job):
    """Return a validated formatted DOCX path."""
    output_value = job.get("output_path")

    if not output_value:
        raise HTTPException(
            status_code=404,
            detail="Formatted document is not available."
        )

    output_path = Path(output_value).resolve()
    output_root = OUTPUT_DIR.resolve()

    if not output_path.is_relative_to(output_root):
        raise HTTPException(
            status_code=403,
            detail="Invalid output file location."
        )

    if not output_path.is_file() or output_path.suffix.lower() != ".docx":
        raise HTTPException(
            status_code=404,
            detail="Formatted DOCX file is missing."
        )

    return output_path


@router.get("/jobs/{job_id}")
def get_job_status(job_id: str):
    """Return safe job status without exposing local filesystem paths."""
    job = get_job(job_id)

    if not job:
        raise HTTPException(status_code=404, detail="Job not found.")

    return {
        "job_id": job_id,
        "status": job["status"],
        "has_formatted_document": bool(job.get("output_path")),
        "has_preview": bool(job.get("preview_path")),
        "error_message": job.get("error_message")
    }


@router.get("/jobs/{job_id}/download")
def download_formatted_document(job_id: str):
    """Download the formatted editable DOCX."""
    job = get_job(job_id)

    if not job:
        raise HTTPException(status_code=404, detail="Job not found.")

    if job["status"] != "formatted":
        raise HTTPException(
            status_code=409,
            detail="The document has not been formatted successfully."
        )

    output_path = _get_formatted_output(job)

    return FileResponse(
        path=str(output_path),
        media_type=(
            "application/vnd.openxmlformats-officedocument."
            "wordprocessingml.document"
        ),
        filename=output_path.name
    )


@router.get("/jobs/{job_id}/report")
def get_formatting_report(job_id: str):
    """Retrieve the saved formatting and validation report."""
    job = get_job(job_id)

    if not job:
        raise HTTPException(status_code=404, detail="Job not found.")

    report_value = job.get("formatting_report")

    if not report_value:
        raise HTTPException(
            status_code=404,
            detail="Formatting report is not available."
        )

    try:
        report = (
            json.loads(report_value)
            if isinstance(report_value, str)
            else report_value
        )
    except json.JSONDecodeError:
        raise HTTPException(
            status_code=500,
            detail="Saved formatting report is invalid."
        )

    return {
        "job_id": job_id,
        "job_status": job["status"],
        "formatting_report": report
    }


@router.get("/jobs/{job_id}/preview")
def get_pdf_preview(job_id: str):
    """Generate a PDF preview locally with LibreOffice and return it."""
    job = get_job(job_id)

    if not job:
        raise HTTPException(status_code=404, detail="Job not found.")

    if job["status"] != "formatted":
        raise HTTPException(
            status_code=409,
            detail="Format the manuscript before requesting its preview."
        )

    output_path = _get_formatted_output(job)

    preview_value = job.get("preview_path")
    preview_path = (
        Path(preview_value).resolve()
        if preview_value
        else OUTPUT_DIR / f"{output_path.stem}.pdf"
    )

    output_root = OUTPUT_DIR.resolve()

    if not preview_path.is_relative_to(output_root):
        raise HTTPException(
            status_code=403,
            detail="Invalid preview file location."
        )

    # Reuse an existing preview when it is newer than the DOCX.
    if (
        preview_path.is_file()
        and preview_path.stat().st_mtime >= output_path.stat().st_mtime
    ):
        _save_rendered_pdf_validation(job_id, job, preview_path)
        return FileResponse(
            path=str(preview_path),
            media_type="application/pdf",
            filename=preview_path.name
        )

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    try:
        with tempfile.TemporaryDirectory(
            prefix="research_formatter_"
        ) as temporary_directory:

            temporary_root = Path(temporary_directory)
            temporary_output = temporary_root / "output"
            temporary_profile = temporary_root / "lo_profile"

            temporary_output.mkdir()
            temporary_profile.mkdir()

            command = [
                get_libreoffice_executable(),
                "--headless",
                f"-env:UserInstallation={temporary_profile.as_uri()}",
                "--convert-to",
                "pdf",
                "--outdir",
                str(temporary_output),
                str(output_path)
            ]

            result = subprocess.run(
                command,
                capture_output=True,
                text=True,
                timeout=120,
                check=False
            )

            generated_pdf = temporary_output / f"{output_path.stem}.pdf"

            if result.returncode != 0 or not generated_pdf.is_file():
                raise RuntimeError(
                    result.stderr.strip()
                    or result.stdout.strip()
                    or "LibreOffice did not generate the PDF."
                )

            if generated_pdf.stat().st_size == 0:
                raise RuntimeError("Generated PDF is empty.")

            shutil.copy2(generated_pdf, preview_path)

        _save_rendered_pdf_validation(job_id, job, preview_path)

        return FileResponse(
            path=str(preview_path),
            media_type="application/pdf",
            filename=preview_path.name
        )

    except subprocess.TimeoutExpired:
        raise HTTPException(
            status_code=504,
            detail="PDF preview generation timed out."
        )

    except FileNotFoundError as exc:
        raise HTTPException(
            status_code=503,
            detail=f"PDF preview is unavailable: {exc}",
        )

    except Exception as exc:
        raise HTTPException(
            status_code=422,
            detail=(
                "PDF preview generation failed: "
                f"{type(exc).__name__}: {str(exc)}"
            )
        )
