
from fastapi import APIRouter, UploadFile, File, HTTPException
from app.services.template_intelligence import analyse_journal_template_complete

router = APIRouter()


@router.post("/analyse-template")
async def analyse_template(
    journal_sample: UploadFile = File(...)
):

    if not journal_sample.filename.lower().endswith(".docx"):
        raise HTTPException(
            status_code=400,
            detail="Currently only DOCX journal samples are supported."
        )

    try:
        file_bytes = await journal_sample.read()

        if not file_bytes:
            raise HTTPException(
                status_code=400,
                detail="Uploaded document is empty."
            )

        profile = analyse_journal_template_complete(file_bytes)

        return {
            "status": "success",
            "filename": journal_sample.filename,
            "formatting_profile": profile
        }

    except HTTPException:
        raise

    except Exception as error:
        raise HTTPException(
            status_code=400,
            detail=f"Could not analyse document: {str(error)}"
        )
