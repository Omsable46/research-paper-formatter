
from fastapi import APIRouter, UploadFile, File, HTTPException
from pathlib import Path
import uuid

from app.services.job_service import create_job

router = APIRouter()

PROJECT_ROOT = Path(__file__).resolve().parents[3]
UPLOAD_DIR = PROJECT_ROOT / "storage" / "uploads"

UPLOAD_DIR.mkdir(parents=True, exist_ok=True)

ALLOWED_SAMPLE_TYPES = {".pdf", ".docx"}
ALLOWED_MANUSCRIPT_TYPES = {".docx"}

MAX_FILE_SIZE = 20 * 1024 * 1024


def save_upload(file: UploadFile, allowed_types: set):
    extension = Path(file.filename or "").suffix.lower()

    if extension not in allowed_types:
        raise HTTPException(
            status_code=400,
            detail="Unsupported file type."
        )

    unique_name = f"{uuid.uuid4().hex}{extension}"
    destination = UPLOAD_DIR / unique_name

    size = 0

    try:
        with destination.open("wb") as output:
            while True:
                chunk = file.file.read(1024 * 1024)

                if not chunk:
                    break

                size += len(chunk)

                if size > MAX_FILE_SIZE:
                    raise HTTPException(
                        status_code=413,
                        detail="File exceeds 20 MB limit."
                    )

                output.write(chunk)

        if size == 0:
            raise HTTPException(
                status_code=400,
                detail="Uploaded file is empty."
            )

        return {
            "original_filename": file.filename,
            "stored_filename": unique_name,
            "size_bytes": size,
            "path": str(destination.resolve())
        }

    except Exception:
        destination.unlink(missing_ok=True)
        raise


@router.post("/upload")
def upload_documents(
    journal_sample: UploadFile = File(...),
    manuscript: UploadFile = File(...)
):
    sample_data = None
    manuscript_data = None

    try:
        sample_data = save_upload(
            journal_sample,
            ALLOWED_SAMPLE_TYPES
        )

        manuscript_data = save_upload(
            manuscript,
            ALLOWED_MANUSCRIPT_TYPES
        )

        job = create_job(
            original_sample_filename=sample_data["original_filename"],
            original_manuscript_filename=manuscript_data["original_filename"],
            sample_path=sample_data["path"],
            manuscript_path=manuscript_data["path"],
        )

        return {
            "status": "success",
            "message": "Documents uploaded and job created successfully.",
            "job_id": job["job_id"],
            "job_status": job["status"],
            "journal_sample": {
                key: value
                for key, value in sample_data.items()
                if key != "path"
            },
            "manuscript": {
                key: value
                for key, value in manuscript_data.items()
                if key != "path"
            }
        }

    except Exception:
        if sample_data:
            (UPLOAD_DIR / sample_data["stored_filename"]).unlink(
                missing_ok=True
            )

        if manuscript_data:
            (UPLOAD_DIR / manuscript_data["stored_filename"]).unlink(
                missing_ok=True
            )

        raise

    finally:
        journal_sample.file.close()
        manuscript.file.close()
