
import re
from docx import Document


def get_equation_elements(paragraph):
    """Find native Word equations in a paragraph."""
    return paragraph._p.xpath(
        ".//*[local-name()='oMath']"
    )


def get_equation_text(equation):
    """Extract readable text from a native equation."""
    text_nodes = equation.xpath(
        ".//*[local-name()='t']"
    )

    return "".join(
        node.text or ""
        for node in text_nodes
    )



def detect_equation_number(text):
    """Detect equation numbers from extracted equation text."""

    if not text:
        return None

    patterns = [
        r"\(\s*\d+(?:\.\d+)*\s*\)",
        r"\[\s*\d+(?:\.\d+)*\s*\]",
        r"\(\s*[A-Z]\.\d+\s*\)",
        r"(?:…|\.{2,})\s*(\d+)\s*$"
    ]

    for pattern in patterns:
        matches = re.findall(pattern, text)

        if matches:
            match = matches[-1]

            if pattern == patterns[-1]:
                return f"({match})"

            return match

    return None



def get_paragraph_alignment(paragraph):
    """Return paragraph alignment."""
    if paragraph.alignment is None:
        return "DEFAULT"

    return str(paragraph.alignment)


def analyse_equation_paragraphs(document):
    """Inspect paragraphs containing native Word equations."""
    results = []

    for index, paragraph in enumerate(document.paragraphs):
        equations = get_equation_elements(paragraph)

        if not equations:
            continue

        equation_details = []
        equation_texts = []

        for equation_index, equation in enumerate(
            equations, start=1
        ):
            equation_text = get_equation_text(equation)
            equation_texts.append(equation_text)

            equation_details.append({
                "equation_number": equation_index,
                "text_preview": equation_text[:200],
                "has_text": bool(equation_text.strip())
            })

        full_text = paragraph.text.strip()

        combined_text = " ".join(
            [full_text] + equation_texts
        ).strip()

        results.append({
            "paragraph_index": index,
            "paragraph_text": combined_text[:300],
            "alignment": get_paragraph_alignment(paragraph),
            "equation_count": len(equations),
            "detected_number": detect_equation_number(
                combined_text
            ),
            "equations": equation_details
        })

    return results


def analyse_equations_from_file(file_path):
    """Load a DOCX and inspect native equations."""
    document = Document(file_path)

    results = analyse_equation_paragraphs(document)

    total_equations = sum(
        item["equation_count"]
        for item in results
    )

    numbered = sum(
        1 for item in results
        if item["detected_number"] is not None
    )

    return {
        "total_equation_paragraphs": len(results),
        "total_equations": total_equations,
        "numbered_equation_paragraphs": numbered,
        "unnumbered_equation_paragraphs": (
            len(results) - numbered
        ),
        "equations": results
    }


from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt


def format_equation_paragraphs(
    document,
    alignment=WD_ALIGN_PARAGRAPH.CENTER,
    space_before=None,
    space_after=None,
    keep_together=True
):
    """
    Apply paragraph formatting to non-empty native equations.

    Does not modify the mathematical equation XML or its text.
    """

    formatted = []
    skipped = []

    for index, paragraph in enumerate(document.paragraphs):
        equations = get_equation_elements(paragraph)

        if not equations:
            continue

        equation_texts = [
            get_equation_text(equation)
            for equation in equations
        ]

        # Skip empty equation wrappers.
        if not any(text.strip() for text in equation_texts):
            skipped.append(index)
            continue

        # Apply paragraph-level formatting only.
        paragraph.alignment = alignment

        paragraph.paragraph_format.keep_together = keep_together

        if space_before is not None:
            paragraph.paragraph_format.space_before = Pt(space_before)

        if space_after is not None:
            paragraph.paragraph_format.space_after = Pt(space_after)

        formatted.append(index)

    return {
        "formatted_equation_paragraphs": len(formatted),
        "skipped_empty_equation_paragraphs": len(skipped),
        "formatted_indices": formatted,
        "skipped_indices": skipped
    }


def format_equations_from_file(
    input_path,
    output_path,
    alignment=WD_ALIGN_PARAGRAPH.CENTER,
    space_before=None,
    space_after=None
):
    """Format equations and save a new DOCX file."""

    document = Document(input_path)

    report = format_equation_paragraphs(
        document,
        alignment=alignment,
        space_before=space_before,
        space_after=space_after
    )

    document.save(output_path)

    report["output_file"] = str(output_path)

    return report
