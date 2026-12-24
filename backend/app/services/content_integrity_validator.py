
import hashlib
from collections import Counter
from docx import Document
from lxml import etree

def sha256(data):
    """Generate a SHA-256 fingerprint."""
    return hashlib.sha256(data).hexdigest()


def extract_text_nodes(document):
    """Extract ordered text from Word text nodes."""
    nodes = document._element.xpath(
        ".//*[local-name()='t']"
    )

    return [
        node.text or ""
        for node in nodes
    ]


def extract_table_content(document):
    """Extract table cell contents, including nested tables."""

    results = []

    def process_table(table):
        for row in table.rows:
            for cell in row.cells:
                results.append(cell.text)

                for nested_table in cell.tables:
                    process_table(nested_table)

    for table in document.tables:
        process_table(table)

    return results



def extract_equation_fingerprints(document):
    """Fingerprint native Word mathematical equations."""

    equations = document._element.xpath(
        ".//*[local-name()='oMath']"
    )

    fingerprints = []

    for equation in equations:
        xml = etree.tostring(
            equation,
            method="c14n"
        )

        fingerprints.append(sha256(xml))

    return fingerprints



def extract_image_fingerprints(document):
    """Fingerprint embedded image binary data."""

    fingerprints = []

    for relationship in document.part.rels.values():

        if relationship.reltype.endswith("/image"):

            image_data = relationship.target_part.blob
            fingerprints.append(sha256(image_data))

    return fingerprints


def extract_textbox_content(document):
    """Extract text stored inside Word text boxes."""

    text_boxes = document._element.xpath(
        ".//*[local-name()='txbxContent']"
    )

    results = []

    for text_box in text_boxes:

        text_nodes = text_box.xpath(
            ".//*[local-name()='t']"
        )

        text = "".join(
            node.text or ""
            for node in text_nodes
        )

        results.append(text)

    return results


def compare_lists(original, formatted):
    """Compare ordered lists and report missing or changed content."""

    return {
        "original_count": len(original),
        "formatted_count": len(formatted),
        "identical": original == formatted,
        "original_fingerprint": sha256(
            "\n".join(original).encode("utf-8")
        ),
        "formatted_fingerprint": sha256(
            "\n".join(formatted).encode("utf-8")
        )
    }


def compare_fingerprint_sets(original, formatted):
    """Compare fingerprints without depending on their order."""

    original_counts = Counter(original)
    formatted_counts = Counter(formatted)

    return {
        "original_count": len(original),
        "formatted_count": len(formatted),
        "identical": original_counts == formatted_counts,
        "missing": sum(
            (original_counts - formatted_counts).values()
        ),
        "additional": sum(
            (formatted_counts - original_counts).values()
        )
    }


def validate_content_integrity(original_path, formatted_path):

    original = Document(original_path)
    formatted = Document(formatted_path)

    original_text = extract_text_nodes(original)
    formatted_text = extract_text_nodes(formatted)

    original_tables = extract_table_content(original)
    formatted_tables = extract_table_content(formatted)

    original_equations = extract_equation_fingerprints(original)
    formatted_equations = extract_equation_fingerprints(formatted)

    original_images = extract_image_fingerprints(original)
    formatted_images = extract_image_fingerprints(formatted)

    original_textboxes = extract_textbox_content(original)
    formatted_textboxes = extract_textbox_content(formatted)

    results = {
        "text_content": compare_lists(
            original_text,
            formatted_text
        ),

        "table_content": compare_lists(
            original_tables,
            formatted_tables
        ),

        "equations": compare_fingerprint_sets(
            original_equations,
            formatted_equations
        ),

        "images": compare_fingerprint_sets(
            original_images,
            formatted_images
        ),

        "text_boxes": compare_lists(
            original_textboxes,
            formatted_textboxes
        )
    }

    passed = all(
        result["identical"]
        for result in results.values()
    )

    return {
        "status": "PASSED" if passed else "WARNING",
        "all_content_preserved": passed,
        "checks": results
    }
