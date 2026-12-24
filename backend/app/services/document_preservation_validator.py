
from docx import Document


def count_document_objects(document):

    root = document._element

    return {
        "paragraphs": len(document.paragraphs),

        "tables": len(document.tables),

        "inline_images": len(
            root.xpath(".//wp:inline")
        ),

        "floating_drawings": len(
            root.xpath(".//wp:anchor")
        ),

        "native_equations": len(
            root.xpath(".//*[local-name()='oMath']")
        ),

        "equation_paragraphs": len(
            root.xpath(".//*[local-name()='oMathPara']")
        ),

        "text_boxes": len(
            root.xpath(".//*[local-name()='txbxContent']")
        ),

        "embedded_images": len(
            root.xpath(".//*[local-name()='blip']")
        ),

        "sections": len(document.sections)
    }


def compare_document_objects(original_path, formatted_path):

    original = Document(original_path)
    formatted = Document(formatted_path)

    original_counts = count_document_objects(original)
    formatted_counts = count_document_objects(formatted)

    comparisons = {}

    for object_type in original_counts:

        original_value = original_counts[object_type]
        formatted_value = formatted_counts[object_type]

        comparisons[object_type] = {
            "original": original_value,
            "formatted": formatted_value,
            "preserved": original_value == formatted_value
        }

    # Section count changes are allowed because the formatter
    # may introduce section breaks for journal column layouts.

    content_keys = [
        key for key in comparisons
        if key != "sections"
    ]

    all_preserved = all(
        comparisons[key]["preserved"]
        for key in content_keys
    )

    section_change = (
        comparisons["sections"]["original"]
        != comparisons["sections"]["formatted"]
    )

    return {
        "status": (
            "PASSED" if all_preserved else "WARNING"
        ),
        "all_objects_preserved": all_preserved,
        "section_structure_changed": section_change,
        "original": original_counts,
        "formatted": formatted_counts,
        "comparisons": comparisons
    }
