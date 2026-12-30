import base64
from io import BytesIO

from docx import Document
from docx.shared import Inches

from app.services.figure_manager import (
    _get_image_elements_in_document_order,
    _get_image_elements_with_locations,
)


def create_test_image():
    """Create a 1x1 PNG without external dependencies."""
    png = base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/pWQAAAAASUVORK5CYII="
    )
    return BytesIO(png)


def test_image_in_body_paragraph_has_location():
    document = Document()
    paragraph = document.add_paragraph("Image paragraph")
    paragraph.add_run().add_picture(
        create_test_image(), width=Inches(1)
    )

    results = _get_image_elements_with_locations(document)

    assert len(results) == 1
    assert results[0]["container"] == "body"
    assert results[0]["paragraph_index"] == 0
    assert results[0]["table_index"] is None
    assert results[0]["local_paragraph_index"] is None


def test_multiple_images_in_same_paragraph():
    document = Document()
    paragraph = document.add_paragraph("Multiple images")

    paragraph.add_run().add_picture(
        create_test_image(), width=Inches(1)
    )
    paragraph.add_run().add_picture(
        create_test_image(), width=Inches(1)
    )

    results = _get_image_elements_with_locations(document)

    assert len(results) == 2
    assert all(item["paragraph_index"] == 0 for item in results)
    assert all(item["container"] == "body" for item in results)


def test_image_inside_table_cell_has_location():
    document = Document()
    table = document.add_table(rows=1, cols=1)

    table.cell(0, 0).paragraphs[0].add_run().add_picture(
        create_test_image(), width=Inches(1)
    )

    results = _get_image_elements_with_locations(document)

    assert len(results) == 1
    assert results[0]["container"] == "table"
    assert results[0]["paragraph_index"] is None
    assert results[0]["table_index"] == 0
    assert results[0]["local_paragraph_index"] == 1


def test_original_image_helper_remains_compatible():
    document = Document()
    document.add_paragraph().add_run().add_picture(
        create_test_image(), width=Inches(1)
    )

    original = _get_image_elements_in_document_order(document)
    located = _get_image_elements_with_locations(document)

    assert len(original) == 1
    assert original[0] is located[0]["element"]
