
from pathlib import Path
from uuid import uuid4

from fastapi import APIRouter, UploadFile, File, HTTPException
from fastapi.responses import FileResponse

from app.services.template_analyser_v2 import (
    analyse_journal_template_v2
)

from app.services.reference_template_analyser import (
    analyse_reference_template
)

from app.services.formatting_engine_v2 import (
    format_manuscript_v2
)


router = APIRouter()

PROJECT_ROOT = Path(__file__).resolve().parents[3]
OUTPUT_DIR = PROJECT_ROOT / "storage" / "outputs"


@router.post("/format-document")
async def format_document(
    journal_sample: UploadFile = File(...),
    manuscript: UploadFile = File(...)
):
    if not journal_sample.filename.lower().endswith(".docx"):
        raise HTTPException(
            status_code=400,
            detail="Journal sample must be a DOCX file."
        )

    if not manuscript.filename.lower().endswith(".docx"):
        raise HTTPException(
            status_code=400,
            detail="Manuscript must be a DOCX file."
        )

    try:
        journal_bytes = await journal_sample.read()
        manuscript_bytes = await manuscript.read()

        if not journal_bytes or not manuscript_bytes:
            raise HTTPException(
                status_code=400,
                detail="One or both files are empty."
            )

        # 1. Analyse general journal formatting.
        formatting_profile = analyse_journal_template_v2(
            journal_bytes
        )

        # 2. Analyse journal-specific reference formatting.
        reference_result = analyse_reference_template(
            journal_bytes
        )

        if not reference_result.get("success"):
            raise HTTPException(
                status_code=422,
                detail=(
                    "Could not extract reference formatting rules: "
                    + reference_result.get(
                        "error",
                        "Unknown reference analysis error."
                    )
                )
            )

        reference_rules = reference_result["formatting_rules"]

        # 3. Generate output filename.
        output_filename = f"formatted_{uuid4().hex}.docx"
        output_path = OUTPUT_DIR / output_filename

        # 4. Format the manuscript using both rule sets.
        format_result = format_manuscript_v2(
            manuscript_bytes=manuscript_bytes,
            formatting_profile=formatting_profile,
            output_path=str(output_path),
            reference_rules=reference_rules
        )

        if not Path(format_result["output_file"]).exists():
            raise RuntimeError(
                "Formatted document was not generated."
            )

        # 5. Return formatted DOCX.
        return FileResponse(
            path=str(output_path),
            media_type=(
                "application/vnd.openxmlformats-officedocument."
                "wordprocessingml.document"
            ),
            filename="formatted_manuscript.docx"
        )

    except HTTPException:
        raise

    except Exception as error:
        raise HTTPException(
            status_code=500,
            detail=f"Document formatting failed: {str(error)}"
        )

    finally:
        await journal_sample.close()
        await manuscript.close()
