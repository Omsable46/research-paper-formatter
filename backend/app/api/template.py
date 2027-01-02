
from pathlib import Path

from fastapi import APIRouter, UploadFile, File, Form, HTTPException

from app.services.template_intelligence import (
    analyse_journal_template_complete,
)

from app.services.template_registry import (
    register_template,
    list_templates,
    get_template,
)


router = APIRouter()

MAX_TEMPLATE_SIZE = 20 * 1024 * 1024


@router.post("/analyse-template")
async def analyse_template(
    journal_sample: UploadFile = File(...)
):
    if not journal_sample.filename.lower().endswith(".docx"):
        raise HTTPException(
            status_code=400,
            detail="Currently only DOCX journal samples are supported.",
        )

    try:
        file_bytes = await journal_sample.read()

        if not file_bytes:
            raise HTTPException(
                status_code=400,
                detail="Uploaded document is empty.",
            )

        if len(file_bytes) > MAX_TEMPLATE_SIZE:
            raise HTTPException(
                status_code=413,
                detail="Template exceeds the 20 MB limit.",
            )

        profile = analyse_journal_template_complete(file_bytes)

        return {
            "status": "success",
            "filename": journal_sample.filename,
            "formatting_profile": profile,
        }

    except HTTPException:
        raise
    except Exception as error:
        raise HTTPException(
            status_code=400,
            detail=f"Could not analyse document: {str(error)}",
        )
    finally:
        await journal_sample.close()


@router.post("/templates")
async def create_publisher_template(
    publisher_name: str = Form(...),
    template_name: str = Form(...),
    description: str = Form(""),
    journal_sample: UploadFile = File(...),
):
    if not journal_sample.filename.lower().endswith(".docx"):
        raise HTTPException(
            status_code=400,
            detail="Only DOCX publisher templates are supported.",
        )

    try:
        file_bytes = await journal_sample.read()

        if not file_bytes:
            raise HTTPException(
                status_code=400,
                detail="Uploaded template is empty.",
            )

        if len(file_bytes) > MAX_TEMPLATE_SIZE:
            raise HTTPException(
                status_code=413,
                detail="Template exceeds the 20 MB limit.",
            )

        if not publisher_name.strip() or not template_name.strip():
            raise HTTPException(
                status_code=400,
                detail="Publisher and template names are required.",
            )

        # Analyse before registering. Invalid DOCX files are not saved.
        profile = analyse_journal_template_complete(file_bytes)

        template = register_template(
            publisher_name=publisher_name,
            template_name=template_name,
            description=description,
            original_filename=journal_sample.filename,
            file_bytes=file_bytes,
            profile=profile,
        )

        return {
            "status": "success",
            "message": "Publisher template registered successfully.",
            "template": {
                "template_id": template["template_id"],
                "publisher_name": template["publisher_name"],
                "template_name": template["template_name"],
                "analysis_status": template["analysis_status"],
                "support_status": template["support_status"],
            },
        }

    except ValueError as error:
        raise HTTPException(status_code=409, detail=str(error))
    except HTTPException:
        raise
    except Exception as error:
        raise HTTPException(
            status_code=422,
            detail=f"Template registration failed: {type(error).__name__}",
        )
    finally:
        await journal_sample.close()


@router.get("/templates")
def get_publisher_templates(search: str = ""):
    return {
        "status": "success",
        "count": len(list_templates(search)),
        "templates": list_templates(search),
    }


@router.get("/templates/{template_id}")
def get_publisher_template(template_id: str):
    template = get_template(template_id)

    if not template:
        raise HTTPException(
            status_code=404,
            detail="Publisher template not found.",
        )

    # Never expose the local filesystem path.
    template.pop("template_path", None)
    template.pop("file_sha256", None)

    return {
        "status": "success",
        "template": template,
    }
