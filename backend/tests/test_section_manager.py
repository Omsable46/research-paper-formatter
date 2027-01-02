from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

import app.services.section_manager as section_manager


def add_section_break(paragraph, columns=None):
    sect_pr = OxmlElement("w:sectPr")

    if columns is not None:
        cols = OxmlElement("w:cols")
        cols.set(qn("w:num"), str(columns))
        sect_pr.append(cols)

    paragraph._p.get_or_add_pPr().append(sect_pr)
    return sect_pr


def test_manage_sections_skips_existing_target_column_layout(monkeypatch):
    document = Document()

    document.add_paragraph("Title")
    document.add_paragraph("Abstract")
    document.add_paragraph("Keywords")
    heading = document.add_paragraph("I. INTRODUCTION")
    document.add_paragraph("Main content")

    # Existing boundary before the abstract.
    add_section_break(document.paragraphs[0], columns=1)

    # Final section already has two columns.
    cols = document._element.body.sectPr.find(qn("w:cols"))
    cols.set(qn("w:num"), "2")

    monkeypatch.setattr(
        section_manager,
        "find_main_content_start",
        lambda doc: 3,
    )

    result = section_manager.manage_sections(document, columns=2)

    assert result["status"] == "skipped"
    assert result["existing_columns"] == 2

    # No unnecessary boundary should be inserted before Introduction.
    assert heading._p.pPr is None or heading._p.pPr.find(
        qn("w:sectPr")
    ) is None


def test_manage_sections_creates_split_when_target_columns_missing(monkeypatch):
    document = Document()

    document.add_paragraph("Title")
    document.add_paragraph("Abstract")
    document.add_paragraph("Keywords")
    document.add_paragraph("I. INTRODUCTION")
    document.add_paragraph("Main content")

    # The existing final section is one column.
    cols = document._element.body.sectPr.find(qn("w:cols"))
    cols.set(qn("w:num"), "1")

    monkeypatch.setattr(
        section_manager,
        "find_main_content_start",
        lambda doc: 3,
    )

    result = section_manager.manage_sections(document, columns=2)

    assert result["status"] == "success"

    boundary = document.paragraphs[2]._p.pPr.find(qn("w:sectPr"))
    assert boundary is not None

    assert section_manager.get_column_count(boundary) == 1
    assert section_manager.get_column_count(
        document._element.body.sectPr
    ) == 2


def test_get_column_count_defaults_to_one_column():
    document = Document()

    assert section_manager.get_column_count(
        document._element.body.sectPr
    ) == 1
