from fastapi import APIRouter, UploadFile, File, HTTPException

from app.services.manuscript_analyser import analyse_manuscript

router = APIRouter()


@router.post("/analyse-manuscript")
async def analyse_manuscript_endpoint(
    manuscript: UploadFile = File(...)
):
    if not manuscript.filename.lower().endswith(".docx"):
        raise HTTPException(
            status_code=400,
            detail="Only DOCX manuscript files are supported."
        )

    try:
        file_bytes = await manuscript.read()

        if not file_bytes:
            raise HTTPException(
                status_code=400,
                detail="The uploaded manuscript is empty."
            )

        result = analyse_manuscript(file_bytes)

        return {
            "status": "success",
            "message": "Manuscript structure analysed successfully",
            "manuscript_analysis": result
        }

    except HTTPException:
        raise

    except Exception as error:
        raise HTTPException(
            status_code=400,
            detail=f"Could not analyse manuscript: {str(error)}"
        )