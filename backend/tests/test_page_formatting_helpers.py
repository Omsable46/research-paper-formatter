from docx import Document
from docx.shared import Inches

from app.services.formatting_engine_v2 import (
    get_target_column_layout,
    apply_page_format,
    apply_template_columns,
)
from app.services.section_manager import set_column_count
from docx.oxml.ns import qn


def test_get_target_column_layout():
    profile = {
        "sections": [
            {"columns": 1},
            {"columns": 2},
        ]
    }

    result = get_target_column_layout(profile)

    assert result["front_columns"] == 1
    assert result["main_columns"] == 2
    assert len(result["sections"]) == 2


def test_get_target_column_layout_empty_profile():
    result = get_target_column_layout({})

    assert result["sections"] == []
    assert result["front_columns"] == 1
    assert result["main_columns"] == 1


def test_apply_page_format():
    document = Document()

    profile = {
        "sections": [{
            "width_inches": 8.5,
            "height_inches": 11,
            "margins_inches": {
                "top": 1.0,
                "bottom": 1.0,
                "left": 1.25,
                "right": 1.25,
            },
        }]
    }

    apply_page_format(document, profile)

    section = document.sections[0]

    assert abs(section.page_width.inches - 8.5) < 0.01
    assert abs(section.page_height.inches - 11) < 0.01
    assert abs(section.top_margin.inches - 1.0) < 0.01
    assert abs(section.bottom_margin.inches - 1.0) < 0.01
    assert abs(section.left_margin.inches - 1.25) < 0.01
    assert abs(section.right_margin.inches - 1.25) < 0.01


def test_apply_page_format_uses_last_template_section():
    document = Document()
    document.add_paragraph("Section one")
    document.add_section()

    profile = {
        "sections": [
            {
                "width_inches": 8.5,
                "height_inches": 11,
                "margins_inches": {"left": 1.0},
            },
            {
                "width_inches": 8.27,
                "height_inches": 11.69,
                "margins_inches": {"left": 1.5},
            },
        ]
    }

    apply_page_format(document, profile)

    assert abs(
        document.sections[1].page_width.inches - 8.27
    ) < 0.01
    assert abs(
        document.sections[1].left_margin.inches - 1.5
    ) < 0.01


def test_apply_template_columns():
    document = Document()
    document.add_paragraph("Section one")
    document.add_section()

    profile = [
        {"columns": 1},
        {"columns": 2},
    ]

    report = apply_template_columns(document, profile)

    for section, expected in zip(document.sections, (1, 2)):
        cols = section._sectPr.find(qn("w:cols"))
        assert int(cols.get(qn("w:num"))) == expected

    assert len(report) == 2


def test_apply_template_columns_reuses_last_template_section():
    document = Document()
    document.add_paragraph("Section one")
    document.add_section()
    document.add_paragraph("Section two")
    document.add_section()

    report = apply_template_columns(
        document,
        [{"columns": 1}, {"columns": 2}],
    )

    expected = [1, 2, 2]

    for section, columns in zip(document.sections, expected):
        cols = section._sectPr.find(qn("w:cols"))
        assert int(cols.get(qn("w:num"))) == columns

    assert len(report) == 3


def test_set_column_count():
    document = Document()
    section_properties = document.sections[0]._sectPr

    set_column_count(section_properties, 3)

    cols = section_properties.find(qn("w:cols"))

    assert cols is not None
    assert cols.get(qn("w:num")) == "3"
