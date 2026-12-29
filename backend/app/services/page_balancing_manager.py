from pathlib import Path
import subprocess
import tempfile

import pymupdf

from app.services.office_converter import get_libreoffice_executable
def _get_content_blocks(page):
    """Collect visible text and image blocks from a rendered PDF page."""
    blocks = []

    for block in page.get_text("dict").get("blocks", []):
        if block.get("type") == 0:
            has_text = any(
                span.get("text", "").strip()
                for line in block.get("lines", [])
                for span in line.get("spans", [])
            )
            if not has_text:
                continue

            kind = "TEXT"

        elif block.get("type") == 1:
            kind = "IMAGE"

        else:
            continue

        x0, y0, x1, y1 = block["bbox"]

        if x1 <= x0 or y1 <= y0:
            continue

        blocks.append({
            "type": kind,
            "bbox": (x0, y0, x1, y1),
        })

    return blocks


def _merge_vertical_intervals(intervals):
    """Merge overlapping vertical content intervals."""
    merged = []

    for start, end in sorted(intervals):
        if end <= start:
            continue

        if merged and start <= merged[-1][1]:
            merged[-1] = (
                merged[-1][0],
                max(merged[-1][1], end),
            )
        else:
            merged.append((start, end))

    return merged


def _analyse_page(page, page_number, underfilled_threshold,
                  large_gap_threshold):
    """Measure vertical page coverage using text and image blocks."""
    page_height = page.rect.height
    blocks = _get_content_blocks(page)

    if not blocks:
        return {
            "page": page_number,
            "status": "EMPTY",
            "occupancy_ratio": 0.0,
            "covered_height_inches": 0.0,
            "largest_vertical_gap_inches": round(page_height / 72, 2),
            "text_blocks": 0,
            "image_blocks": 0,
            "recommendation": "REVIEW_EMPTY_PAGE",
        }

    intervals = []

    for block in blocks:
        _, y0, _, y1 = block["bbox"]

        start = max(0.0, y0)
        end = min(page_height, y1)

        if end > start:
            intervals.append((start, end))

    merged = _merge_vertical_intervals(intervals)

    covered_height = sum(
        end - start for start, end in merged
    )

    occupancy_ratio = (
        covered_height / page_height
        if page_height > 0
        else 0.0
    )

    gaps = [
        merged[index][0] - merged[index - 1][1]
        for index in range(1, len(merged))
    ]

    largest_gap = max(gaps, default=0.0) / 72

    if occupancy_ratio < underfilled_threshold:
        status = "UNDERFILLED"
        recommendation = "REVIEW_PAGE_DISTRIBUTION"
    elif largest_gap >= large_gap_threshold:
        status = "LARGE_VERTICAL_GAP"
        recommendation = "REVIEW_CONTENT_PLACEMENT"
    else:
        status = "BALANCED"
        recommendation = "NO_CHANGE_REQUIRED"

    return {
        "page": page_number,
        "status": status,
        "occupancy_ratio": round(occupancy_ratio, 3),
        "covered_height_inches": round(covered_height / 72, 2),
        "largest_vertical_gap_inches": round(largest_gap, 2),
        "text_blocks": sum(
            block["type"] == "TEXT" for block in blocks
        ),
        "image_blocks": sum(
            block["type"] == "IMAGE" for block in blocks
        ),
        "recommendation": recommendation,
    }


def analyze_page_balance(
    docx_path,
    underfilled_threshold=0.55,
    large_gap_threshold=1.5,
):
    """
    Analyse rendered DOCX pages using LibreOffice and PyMuPDF.

    Diagnostic only. This function never modifies the DOCX.
    Images and text are included in page coverage measurements.
    """

    docx_path = Path(docx_path).resolve()

    if not docx_path.is_file():
        raise FileNotFoundError(f"DOCX not found: {docx_path}")

    if not 0 < underfilled_threshold < 1:
        raise ValueError(
            "underfilled_threshold must be between 0 and 1."
        )

    if large_gap_threshold <= 0:
        raise ValueError(
            "large_gap_threshold must be positive."
        )

    with tempfile.TemporaryDirectory(
        prefix="page_balance_"
    ) as temporary_directory:

        temporary_root = Path(temporary_directory)
        output_directory = temporary_root / "pdf"
        profile_directory = temporary_root / "lo_profile"

        output_directory.mkdir()
        profile_directory.mkdir()

        command = [
            get_libreoffice_executable(),
            "--headless",
            f"-env:UserInstallation={profile_directory.as_uri()}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(output_directory),
            str(docx_path),
        ]

        result = subprocess.run(
            command,
            capture_output=True,
            text=True,
            timeout=120,
            check=False,
        )

        pdf_path = output_directory / f"{docx_path.stem}.pdf"

        if result.returncode != 0 or not pdf_path.is_file():
            raise RuntimeError(
                result.stderr.strip()
                or result.stdout.strip()
                or "LibreOffice PDF conversion failed."
            )

        if pdf_path.stat().st_size == 0:
            raise RuntimeError("Generated PDF is empty.")

        with pymupdf.open(str(pdf_path)) as pdf:
            page_reports = [
                _analyse_page(
                    page,
                    page_number,
                    underfilled_threshold,
                    large_gap_threshold,
                )
                for page_number, page in enumerate(pdf, start=1)
            ]

        summary = {
            "total_pages": len(page_reports),
            "underfilled_pages": sum(
                item["status"] == "UNDERFILLED"
                for item in page_reports
            ),
            "pages_with_large_gaps": sum(
                item["status"] == "LARGE_VERTICAL_GAP"
                for item in page_reports
            ),
            "balanced_pages": sum(
                item["status"] == "BALANCED"
                for item in page_reports
            ),
            "empty_pages": sum(
                item["status"] == "EMPTY"
                for item in page_reports
            ),
            "total_image_blocks": sum(
                item["image_blocks"] for item in page_reports
            ),
        }

        return {
            "status": "success",
            "mode": "diagnostic_only",
            "measurement": "vertical_coverage_including_images",
            "summary": summary,
            "pages": page_reports,
        }
