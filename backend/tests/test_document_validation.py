from docx import Document

from app.services.content_integrity_validator import (
    validate_content_integrity,
)
from app.services.document_preservation_validator import (
    compare_document_objects,
)


def create_sample_document(path):
    document = Document()

    document.add_paragraph("Research paper introduction")

    caption = document.add_paragraph("Table 1. Results")

    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Metric"
    table.cell(0, 1).text = "Value"
    table.cell(1, 0).text = "Accuracy"
    table.cell(1, 1).text = "95%"

    document.add_paragraph("Research paper conclusion")

    document.save(path)


def test_identical_documents_pass_content_integrity(tmp_path):
    original = tmp_path / "original.docx"
    formatted = tmp_path / "formatted.docx"

    create_sample_document(original)
    create_sample_document(formatted)

    result = validate_content_integrity(
        str(original),
        str(formatted),
    )

    assert result["status"] == "PASSED"
    assert result["all_content_preserved"] is True

    for check in result["checks"].values():
        assert check["identical"] is True


def test_modified_text_fails_content_integrity(tmp_path):
    original = tmp_path / "original.docx"
    formatted = tmp_path / "formatted.docx"

    create_sample_document(original)
    create_sample_document(formatted)

    document = Document(formatted)
    document.paragraphs[0].text = "Modified introduction"
    document.save(formatted)

    result = validate_content_integrity(
        str(original),
        str(formatted),
    )

    assert result["status"] == "WARNING"
    assert result["all_content_preserved"] is False
    assert result["checks"]["text_content"]["identical"] is False


def test_modified_table_content_fails_integrity(tmp_path):
    original = tmp_path / "original.docx"
    formatted = tmp_path / "formatted.docx"

    create_sample_document(original)
    create_sample_document(formatted)

    document = Document(formatted)
    document.tables[0].cell(1, 1).text = "90%"
    document.save(formatted)

    result = validate_content_integrity(
        str(original),
        str(formatted),
    )

    assert result["status"] == "WARNING"
    assert result["all_content_preserved"] is False
    assert result["checks"]["table_content"]["identical"] is False


def test_document_object_preservation_passes_for_identical_documents(
    tmp_path,
):
    original = tmp_path / "original.docx"
    formatted = tmp_path / "formatted.docx"

    create_sample_document(original)
    create_sample_document(formatted)

    result = compare_document_objects(
        str(original),
        str(formatted),
    )

    assert result["status"] == "PASSED"
    assert result["all_content_objects_preserved"] is True


def test_added_table_is_detected_by_object_validator(tmp_path):
    original = tmp_path / "original.docx"
    formatted = tmp_path / "formatted.docx"

    create_sample_document(original)
    create_sample_document(formatted)

    document = Document(formatted)
    document.add_table(rows=1, cols=1)
    document.save(formatted)

    result = compare_document_objects(
        str(original),
        str(formatted),
    )

    assert result["status"] == "WARNING"
    assert result["all_content_objects_preserved"] is False
    assert result["comparisons"]["tables"]["preserved"] is False


def test_header_footer_text_is_checked_for_content_preservation(tmp_path):
    original = tmp_path / "original.docx"
    formatted = tmp_path / "formatted.docx"

    document = Document()
    document.sections[0].header.paragraphs[0].text = "Journal header"
    document.sections[0].footer.paragraphs[0].text = "Page footer"
    document.add_paragraph("Manuscript body")
    document.save(original)
    document.save(formatted)

    result = validate_content_integrity(str(original), str(formatted))
    assert result["checks"]["headers_footers"]["identical"] is True

    changed = Document(formatted)
    changed.sections[0].footer.paragraphs[0].text = "Changed footer"
    changed.save(formatted)

    result = validate_content_integrity(str(original), str(formatted))
    assert result["checks"]["headers_footers"]["identical"] is False
    assert result["all_content_preserved"] is False


def test_nested_tables_are_counted_by_object_validator(tmp_path):
    original = tmp_path / "original.docx"
    formatted = tmp_path / "formatted.docx"

    document = Document()
    outer = document.add_table(rows=1, cols=1)
    outer.cell(0, 0).add_table(rows=1, cols=1)
    document.save(original)
    document.save(formatted)

    result = compare_document_objects(str(original), str(formatted))
    assert result["original"]["tables"] == 2
    assert result["all_content_objects_preserved"] is True


import base64

from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls


import struct
import zlib


def make_png(red, green, blue):
    """Create a valid 1x1 RGB PNG without external dependencies."""

    def chunk(chunk_type, data):
        payload = chunk_type + data
        checksum = zlib.crc32(payload) & 0xffffffff
        return (
            struct.pack(">I", len(data))
            + payload
            + struct.pack(">I", checksum)
        )

    signature = bytes([137, 80, 78, 71, 13, 10, 26, 10])

    header = struct.pack(
        ">2I5B",
        1, 1, 8, 2, 0, 0, 0
    )

    image_data = zlib.compress(
        bytes([0, red, green, blue])
    )

    return (
        signature
        + chunk(b"IHDR", header)
        + chunk(b"IDAT", image_data)
        + chunk(b"IEND", b"")
    )


PNG_RED = make_png(255, 0, 0)
PNG_BLUE = make_png(0, 0, 255)


def add_equation(document, equation_text):
    paragraph = document.add_paragraph()

    equation = parse_xml(
        f'<m:oMath {nsdecls("m")}>'
        f'<m:r><m:t>{equation_text}</m:t></m:r>'
        f'</m:oMath>'
    )

    paragraph._p.append(equation)


def add_textbox(document, textbox_text):
    paragraph = document.add_paragraph()

    textbox = parse_xml(
        f'<w:txbxContent {nsdecls("w")}>'
        f'<w:p><w:r><w:t>{textbox_text}</w:t></w:r></w:p>'
        f'</w:txbxContent>'
    )

    paragraph._p.append(textbox)


def create_document_with_equation(path, equation_text="x+y=z"):
    document = Document()
    document.add_paragraph("Equation test")
    add_equation(document, equation_text)
    document.save(path)


def create_document_with_textbox(path, textbox_text="Important note"):
    document = Document()
    document.add_paragraph("Text box test")
    add_textbox(document, textbox_text)
    document.save(path)


def create_document_with_image(path, image_data):
    from io import BytesIO

    document = Document()
    document.add_paragraph("Image test")
    document.add_picture(BytesIO(image_data))
    document.save(path)


def test_identical_equations_pass_integrity(tmp_path):
    original = tmp_path / "original.docx"
    formatted = tmp_path / "formatted.docx"

    create_document_with_equation(original)
    create_document_with_equation(formatted)

    result = validate_content_integrity(str(original), str(formatted))

    assert result["checks"]["equations"]["identical"] is True
    assert result["checks"]["equations"]["original_count"] == 1


def test_modified_equation_is_detected(tmp_path):
    original = tmp_path / "original.docx"
    formatted = tmp_path / "formatted.docx"

    create_document_with_equation(original, "x+y=z")
    create_document_with_equation(formatted, "x-y=z")

    result = validate_content_integrity(str(original), str(formatted))

    assert result["status"] == "WARNING"
    assert result["checks"]["equations"]["identical"] is False
    assert result["checks"]["equations"]["missing"] == 1
    assert result["checks"]["equations"]["additional"] == 1


def test_identical_images_pass_integrity(tmp_path):
    original = tmp_path / "original.docx"
    formatted = tmp_path / "formatted.docx"

    create_document_with_image(original, PNG_RED)
    create_document_with_image(formatted, PNG_RED)

    result = validate_content_integrity(str(original), str(formatted))

    assert result["checks"]["images"]["identical"] is True
    assert result["checks"]["images"]["original_count"] == 1


def test_modified_image_is_detected(tmp_path):
    original = tmp_path / "original.docx"
    formatted = tmp_path / "formatted.docx"

    create_document_with_image(original, PNG_RED)
    create_document_with_image(formatted, PNG_BLUE)

    result = validate_content_integrity(str(original), str(formatted))

    assert result["status"] == "WARNING"
    assert result["checks"]["images"]["identical"] is False
    assert result["checks"]["images"]["missing"] == 1
    assert result["checks"]["images"]["additional"] == 1


def test_identical_textboxes_pass_integrity(tmp_path):
    original = tmp_path / "original.docx"
    formatted = tmp_path / "formatted.docx"

    create_document_with_textbox(original)
    create_document_with_textbox(formatted)

    result = validate_content_integrity(str(original), str(formatted))

    assert result["checks"]["text_boxes"]["identical"] is True
    assert result["checks"]["text_boxes"]["original_count"] == 1


def test_modified_textbox_is_detected(tmp_path):
    original = tmp_path / "original.docx"
    formatted = tmp_path / "formatted.docx"

    create_document_with_textbox(original, "Original note")
    create_document_with_textbox(formatted, "Modified note")

    result = validate_content_integrity(str(original), str(formatted))

    assert result["status"] == "WARNING"
    assert result["checks"]["text_boxes"]["identical"] is False
