"""Deep DOCX template inspection.

This module extracts verifiable evidence from both python-docx's object model
and the underlying OOXML package. It does not infer missing values or modify
the uploaded document.
"""
from __future__ import annotations

from collections import Counter
from io import BytesIO
from pathlib import PurePosixPath
import re
import zipfile

from docx import Document
from docx.oxml.ns import qn
from lxml import etree


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS = {"w": W_NS, "r": R_NS, "wp": WP_NS, "a": A_NS}
MAX_TEXT_SAMPLE = 500
MAX_XML_PARTS_REPORTED = 250


def _int_or_none(value):
    try:
        return int(value) if value is not None else None
    except (TypeError, ValueError):
        return None


def _twips_to_points(value):
    number = _int_or_none(value)
    return round(number / 20, 2) if number is not None else None


def _emu_to_inches(value):
    number = _int_or_none(value)
    return round(number / 914400, 4) if number is not None else None


def _color_value(element):
    """Return explicit OOXML color information without guessing theme colors."""
    if element is None:
        return None
    return {
        "rgb": element.get(qn("w:val")),
        "theme": element.get(qn("w:themeColor")),
        "theme_tint": element.get(qn("w:themeTint")),
        "theme_shade": element.get(qn("w:themeShade")),
    }


def _border_map(parent, tag):
    node = parent.find(qn(tag)) if parent is not None else None
    if node is None:
        return None
    result = {}
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV", "start", "end"):
        item = node.find(qn(f"w:{edge}"))
        if item is not None:
            result[edge] = {
                "style": item.get(qn("w:val")),
                "size_eighth_points": _int_or_none(item.get(qn("w:sz"))),
                "space_points": _int_or_none(item.get(qn("w:space"))),
                "color": item.get(qn("w:color")),
                "theme_color": item.get(qn("w:themeColor")),
            }
    return result or None


def _paragraph_properties(paragraph):
    ppr = paragraph._p.pPr
    if ppr is None:
        return {}
    spacing = ppr.find(qn("w:spacing"))
    ind = ppr.find(qn("w:ind"))
    jc = ppr.find(qn("w:jc"))
    numpr = ppr.find(qn("w:numPr"))
    tabs = ppr.find(qn("w:tabs"))
    return {
        "style_id": ppr.find(qn("w:pStyle")).get(qn("w:val"))
        if ppr.find(qn("w:pStyle")) is not None else None,
        "alignment_ooxml": jc.get(qn("w:val")) if jc is not None else None,
        "spacing": {
            "before_pt": _twips_to_points(spacing.get(qn("w:before"))) if spacing is not None else None,
            "after_pt": _twips_to_points(spacing.get(qn("w:after"))) if spacing is not None else None,
            "line": spacing.get(qn("w:line")) if spacing is not None else None,
            "line_rule": spacing.get(qn("w:lineRule")) if spacing is not None else None,
        } if spacing is not None else None,
        "indentation": {
            "left_pt": _twips_to_points(ind.get(qn("w:left"))) if ind is not None else None,
            "right_pt": _twips_to_points(ind.get(qn("w:right"))) if ind is not None else None,
            "first_line_pt": _twips_to_points(ind.get(qn("w:firstLine"))) if ind is not None else None,
            "hanging_pt": _twips_to_points(ind.get(qn("w:hanging"))) if ind is not None else None,
        } if ind is not None else None,
        "numbering": {
            "num_id": _int_or_none(numpr.find(qn("w:numId")).get(qn("w:val")))
            if numpr is not None and numpr.find(qn("w:numId")) is not None else None,
            "level": _int_or_none(numpr.find(qn("w:ilvl")).get(qn("w:val")))
            if numpr is not None and numpr.find(qn("w:ilvl")) is not None else None,
        } if numpr is not None else None,
        "tab_stops": [
            {"position_twips": _int_or_none(tab.get(qn("w:pos"))), "alignment": tab.get(qn("w:val"))}
            for tab in (tabs.findall(qn("w:tab")) if tabs is not None else [])
        ],
        "borders": _border_map(ppr, "w:pBdr"),
        "shading": (
            {"fill": ppr.find(qn("w:shd")).get(qn("w:fill")),
             "color": ppr.find(qn("w:shd")).get(qn("w:color")),
             "pattern": ppr.find(qn("w:shd")).get(qn("w:val"))}
            if ppr.find(qn("w:shd")) is not None else None
        ),
    }


def _run_profile(run):
    font = run.font
    rpr = run._r.rPr
    color = None
    highlight = None
    if rpr is not None:
        color = _color_value(rpr.find(qn("w:color")))
        highlight_node = rpr.find(qn("w:highlight"))
        shading_node = rpr.find(qn("w:shd"))
        highlight = {
            "value": highlight_node.get(qn("w:val")) if highlight_node is not None else None,
            "shading_fill": shading_node.get(qn("w:fill")) if shading_node is not None else None,
        }
    return {
        "text_sample": run.text[:MAX_TEXT_SAMPLE],
        "font": font.name,
        "font_size_pt": round(font.size.pt, 2) if font.size else None,
        "bold": font.bold,
        "italic": font.italic,
        "underline": str(font.underline) if font.underline is not None else None,
        "strike": font.strike,
        "double_strike": font.double_strike,
        "all_caps": font.all_caps,
        "small_caps": font.small_caps,
        "superscript": font.superscript,
        "subscript": font.subscript,
        "color": color,
        "highlight": highlight,
        "character_spacing_twips": _int_or_none(
            rpr.find(qn("w:spacing")).get(qn("w:val"))
        ) if rpr is not None and rpr.find(qn("w:spacing")) is not None else None,
        "vertical_alignment": (
            rpr.find(qn("w:vertAlign")).get(qn("w:val"))
            if rpr is not None and rpr.find(qn("w:vertAlign")) is not None else None
        ),
    }


def _paragraph_profile(paragraph, index, container):
    return {
        "index": index,
        "container": container,
        "text": paragraph.text[:MAX_TEXT_SAMPLE],
        "style": paragraph.style.name if paragraph.style else None,
        "alignment": str(paragraph.alignment) if paragraph.alignment is not None else None,
        "properties": _paragraph_properties(paragraph),
        "runs": [_run_profile(run) for run in paragraph.runs],
        "hyperlink_count": len(paragraph._p.xpath(".//w:hyperlink")),
        "drawing_count": len(paragraph._p.xpath(".//w:drawing")),
        "field_instructions": [
            node.text or "" for node in paragraph._p.xpath(".//w:instrText")
        ],
    }


def _cell_profile(cell, row_index, column_index):
    tcpr = cell._tc.tcPr
    width = tcpr.find(qn("w:tcW")) if tcpr is not None else None
    shading = tcpr.find(qn("w:shd")) if tcpr is not None else None
    v_align = tcpr.find(qn("w:vAlign")) if tcpr is not None else None
    return {
        "row": row_index,
        "column": column_index,
        "text": cell.text[:MAX_TEXT_SAMPLE],
        "width": {
            "value": _int_or_none(width.get(qn("w:w"))) if width is not None else None,
            "type": width.get(qn("w:type")) if width is not None else None,
        } if width is not None else None,
        "vertical_alignment": v_align.get(qn("w:val")) if v_align is not None else None,
        "shading": {
            "fill": shading.get(qn("w:fill")),
            "color": shading.get(qn("w:color")),
            "pattern": shading.get(qn("w:val")),
        } if shading is not None else None,
        "borders": _border_map(tcpr, "w:tcBorders"),
        "paragraphs": [
            {
                "text": p.text[:MAX_TEXT_SAMPLE],
                "style": p.style.name if p.style else None,
                "alignment": str(p.alignment) if p.alignment is not None else None,
                "runs": [_run_profile(r) for r in p.runs],
            }
            for p in cell.paragraphs
        ],
    }


def _table_profile(table, index, container):
    tblpr = table._tbl.tblPr
    width = tblpr.find(qn("w:tblW")) if tblpr is not None else None
    layout = tblpr.find(qn("w:tblLayout")) if tblpr is not None else None
    indent = tblpr.find(qn("w:tblInd")) if tblpr is not None else None
    return {
        "index": index,
        "container": container,
        "rows": len(table.rows),
        "columns": len(table.columns),
        "style": table.style.name if table.style else None,
        "width": {
            "value": _int_or_none(width.get(qn("w:w"))) if width is not None else None,
            "type": width.get(qn("w:type")) if width is not None else None,
        } if width is not None else None,
        "layout": layout.get(qn("w:type")) if layout is not None else None,
        "indent_twips": _int_or_none(indent.get(qn("w:w"))) if indent is not None else None,
        "borders": _border_map(tblpr, "w:tblBorders"),
        "cells": [
            _cell_profile(cell, r_index, c_index)
            for r_index, row in enumerate(table.rows)
            for c_index, cell in enumerate(row.cells)
        ],
    }


def _container_blocks(container, name):
    paragraphs = [
        _paragraph_profile(p, i, name)
        for i, p in enumerate(container.paragraphs) if p.text.strip()
    ]
    tables = [
        _table_profile(t, i + 1, name)
        for i, t in enumerate(container.tables)
    ]
    return {"paragraphs": paragraphs, "tables": tables}


def _section_profile(section, index):
    sect = section._sectPr
    cols = sect.find(qn("w:cols"))
    col_items = cols.findall(qn("w:col")) if cols is not None else []
    pg_num = sect.find(qn("w:pgNumType"))
    pg_borders = sect.find(qn("w:pgBorders"))
    return {
        "section": index,
        "page_width_inches": _emu_to_inches(section.page_width),
        "page_height_inches": _emu_to_inches(section.page_height),
        "orientation": "landscape" if section.page_width > section.page_height else "portrait",
        "margins_inches": {
            "top": _emu_to_inches(section.top_margin),
            "bottom": _emu_to_inches(section.bottom_margin),
            "left": _emu_to_inches(section.left_margin),
            "right": _emu_to_inches(section.right_margin),
            "header": _emu_to_inches(section.header_distance),
            "footer": _emu_to_inches(section.footer_distance),
            "gutter": _emu_to_inches(section.gutter),
        },
        "columns": {
            "count": _int_or_none(cols.get(qn("w:num"))) if cols is not None else 1,
            "equal_width": cols.get(qn("w:equalWidth")) if cols is not None else None,
            "space_twips": _int_or_none(cols.get(qn("w:space"))) if cols is not None else None,
            "separator": cols.get(qn("w:sep")) if cols is not None else None,
            "definitions": [
                {
                    "width_twips": _int_or_none(c.get(qn("w:w"))),
                    "space_twips": _int_or_none(c.get(qn("w:space"))),
                } for c in col_items
            ],
        },
        "different_first_page_header_footer": section.different_first_page_header_footer,
        "page_numbering": {
            "format": pg_num.get(qn("w:fmt")) if pg_num is not None else None,
            "start": _int_or_none(pg_num.get(qn("w:start"))) if pg_num is not None else None,
        },
        "page_borders_xml": etree.tostring(pg_borders, encoding="unicode")
            if pg_borders is not None else None,
        "section_type": (
            sect.find(qn("w:type")).get(qn("w:val"))
            if sect.find(qn("w:type")) is not None else "nextPage"
        ),
    }


def _extract_styles(document):
    result = []
    for style in document.styles:
        entry = {
            "style_id": style.style_id,
            "name": style.name,
            "type": str(style.type),
            "base_style": getattr(getattr(style, "base_style", None), "style_id", None),
        }
        if style.type == 1:
            f = style.font
            entry["font"] = {
                "name": f.name,
                "size_pt": round(f.size.pt, 2) if f.size else None,
                "bold": f.bold,
                "italic": f.italic,
                "underline": str(f.underline) if f.underline is not None else None,
                "color": _color_value(style._element.rPr.find(qn("w:color")))
                    if style._element.rPr is not None else None,
            }
            pf = style.paragraph_format
            entry["paragraph"] = {
                "alignment": str(pf.alignment) if pf.alignment is not None else None,
                "left_indent_pt": round(pf.left_indent.pt, 2) if pf.left_indent else None,
                "right_indent_pt": round(pf.right_indent.pt, 2) if pf.right_indent else None,
                "first_line_indent_pt": round(pf.first_line_indent.pt, 2) if pf.first_line_indent else None,
                "space_before_pt": round(pf.space_before.pt, 2) if pf.space_before else None,
                "space_after_pt": round(pf.space_after.pt, 2) if pf.space_after else None,
                "line_spacing": pf.line_spacing,
                "keep_with_next": pf.keep_with_next,
                "keep_together": pf.keep_together,
                "page_break_before": pf.page_break_before,
            }
        result.append(entry)
    return result


def _extract_numbering(document):
    try:
        root = document.part.numbering_part.element
    except (KeyError, NotImplementedError):
        # Some valid DOCX packages omit numbering.xml entirely.
        return {"abstract_numbering": [], "numbering_instances": []}
    abstract = []
    for item in root.findall(qn("w:abstractNum")):
        levels = []
        for lvl in item.findall(qn("w:lvl")):
            num_fmt = lvl.find(qn("w:numFmt"))
            lvl_text = lvl.find(qn("w:lvlText"))
            levels.append({
                "level": _int_or_none(lvl.get(qn("w:ilvl"))),
                "format": num_fmt.get(qn("w:val")) if num_fmt is not None else None,
                "text": lvl_text.get(qn("w:val")) if lvl_text is not None else None,
            })
        abstract.append({
            "abstract_num_id": _int_or_none(item.get(qn("w:abstractNumId"))),
            "levels": levels,
        })
    nums = [
        {
            "num_id": _int_or_none(n.get(qn("w:numId"))),
            "abstract_num_id": _int_or_none(n.find(qn("w:abstractNumId")).get(qn("w:val")))
                if n.find(qn("w:abstractNumId")) is not None else None,
        }
        for n in root.findall(qn("w:num"))
    ]
    return {"abstract_numbering": abstract, "numbering_instances": nums}


def _xml_part_inventory(archive):
    names = [n for n in archive.namelist() if n.endswith(".xml")]
    parts = []
    for name in names[:MAX_XML_PARTS_REPORTED]:
        try:
            root = etree.fromstring(archive.read(name))
            parts.append({
                "part": name,
                "root_element": etree.QName(root).localname,
                "paragraph_count": len(root.xpath(".//w:p", namespaces=NS)),
                "table_count": len(root.xpath(".//w:tbl", namespaces=NS)),
                "drawing_count": len(root.xpath(".//w:drawing", namespaces=NS)),
                "text_node_count": len(root.xpath(".//w:t", namespaces=NS)),
            })
        except (etree.XMLSyntaxError, KeyError):
            parts.append({"part": name, "parse_status": "unavailable"})
    return {"xml_part_count": len(names), "parts": parts}


def _package_visual_assets(archive):
    images = []
    for name in archive.namelist():
        if not name.startswith("word/media/") or name.endswith("/"):
            continue
        data = archive.read(name)
        images.append({
            "part": name,
            "extension": PurePosixPath(name).suffix.lower().lstrip("."),
            "size_bytes": len(data),
        })
    return images



def _extract_drawing_extents(archive):
    """Extract DrawingML, VML and native equation objects.

    This is an inventory of visual objects, not a claim that every
    embedded image is a research figure.
    """
    drawings = []
    objects = []
    equations = []

    drawing_index = 0
    object_index = 0
    equation_index = 0

    for part_name in archive.namelist():
        if not (part_name.startswith("word/") and part_name.endswith(".xml")):
            continue

        part_drawing_index = 0

        try:
            root = etree.fromstring(archive.read(part_name))
        except etree.XMLSyntaxError:
            continue
        # DrawingML inline and floating objects.
        for drawing in root.xpath(
            ".//wp:inline | .//wp:anchor",
            namespaces=NS
        ):
            part_drawing_index += 1
            object_index += 1

            extent = drawing.find(f"{{{WP_NS}}}extent")
            docpr = drawing.find(f"{{{WP_NS}}}docPr")
            graphic = drawing.find(f"{{{WP_NS}}}graphic")
            blip = drawing.find(f".//{{{A_NS}}}blip")

            text_boxes = drawing.xpath(
                ".//*[local-name()='txbxContent']"
            )
            text_box_text = []

            for text_box in text_boxes:
                text = "".join(
                    node.text or ""
                    for node in text_box.xpath(
                        ".//*[local-name()='t']"
                    )
                ).strip()

                if text:
                    text_box_text.append(text)

            relationship_id = (
                blip.get(f"{{{R_NS}}}embed")
                or blip.get(f"{{{R_NS}}}link")
                if blip is not None else None
            )

            if text_boxes and relationship_id:
                object_type = "DRAWING_WITH_TEXTBOX_AND_IMAGE"
            elif text_boxes:
                object_type = "TEXT_BOX"
            elif relationship_id:
                object_type = "IMAGE"
            elif graphic is not None:
                object_type = "VECTOR_OR_GRAPHIC"
            else:
                object_type = "UNKNOWN_DRAWING"

            item = {
                "object_id": f"object_{object_index}",
                "part": part_name,
                "index": part_drawing_index,
                "object_type": object_type,
                "positioning": (
                    "floating"
                    if etree.QName(drawing).localname == "anchor"
                    else "inline"
                ),
                "name": docpr.get("name") if docpr is not None else None,
                "description": docpr.get("descr") if docpr is not None else None,
                "width_inches": (
                    _emu_to_inches(extent.get("cx"))
                    if extent is not None else None
                ),
                "height_inches": (
                    _emu_to_inches(extent.get("cy"))
                    if extent is not None else None
                ),
                "relationship_id": relationship_id,
                "text_box_count": len(text_boxes),
                "text_box_content": text_box_text,
                "graphic_present": graphic is not None,
                "extraction_status": "detected",
            }

            objects.append(item)

            # Preserve the old drawing record structure.
            drawings.append({
                "part": part_name,
                "index": drawing_index,
                "positioning": item["positioning"],
                "name": item["name"],
                "description": item["description"],
                "width_inches": item["width_inches"],
                "height_inches": item["height_inches"],
                "relationship_id": relationship_id,
                "graphic_present": item["graphic_present"],
            })

        # Legacy VML pictures.
        for picture in root.xpath(
            ".//*[local-name()='pict']"
        ):
            object_index += 1

            shape = picture.xpath(
                ".//*[local-name()='shape']"
            )
            image_data = picture.xpath(
                ".//*[local-name()='imagedata']"
            )
            textbox = picture.xpath(
                ".//*[local-name()='textbox']"
            )

            relationship_id = (
                image_data[0].get(
                    "{http://schemas.openxmlformats.org/"
                    "officeDocument/2006/relationships}id"
                )
                if image_data else None
            )

            style = shape[0].get("style") if shape else None
            width_inches = None
            height_inches = None

            if style:
                width_match = re.search(
                    r"width\s*:\s*([\d.]+)\s*in",
                    style,
                    re.I
                )
                height_match = re.search(
                    r"height\s*:\s*([\d.]+)\s*in",
                    style,
                    re.I
                )

                if width_match:
                    width_inches = float(width_match.group(1))
                if height_match:
                    height_inches = float(height_match.group(1))

            text_content = []

            for box in textbox:
                text = "".join(
                    node.text or ""
                    for node in box.xpath(
                        ".//*[local-name()='t']"
                    )
                ).strip()

                if text:
                    text_content.append(text)

            objects.append({
                "object_id": f"object_{object_index}",
                "part": part_name,
                "index": object_index,
                "object_type": (
                    "VML_TEXT_BOX"
                    if textbox and not image_data
                    else "LEGACY_VML_PICTURE"
                ),
                "positioning": "legacy",
                "name": shape[0].get("id") if shape else None,
                "description": None,
                "width_inches": width_inches,
                "height_inches": height_inches,
                "relationship_id": relationship_id,
                "text_box_count": len(textbox),
                "text_box_content": text_content,
                "graphic_present": bool(image_data),
                "extraction_status": "detected",
            })

        # Native Office Math equations.
        for equation in root.xpath(
            ".//*[local-name()='oMath']"
        ):
            equation_index += 1

            text = "".join(
                node.text or ""
                for node in equation.xpath(
                    ".//*[local-name()='t']"
                )
            ).strip()

            equations.append({
                "equation_id": f"equation_{equation_index}",
                "part": part_name,
                "text_preview": text[:200],
                "has_content": bool(text),
                "extraction_status": "detected",
            })

    # Identify likely DrawingML/VML compatibility pairs.
    def normalize_text(value):
        return re.sub(r"\s+", " ", value or "").strip().casefold()

    text_box_groups = {}

    for item in objects:
        if item["object_type"] not in {
            "TEXT_BOX",
            "VML_TEXT_BOX"
        }:
            continue

        content = " ".join(item.get("text_box_content", []))
        normalized = normalize_text(content)

        if not normalized:
            continue

        key = (item["part"], normalized)
        text_box_groups.setdefault(key, []).append(item)

    compatibility_group_index = 0

    for group in text_box_groups.values():
        drawingml = [
            item for item in group
            if item["object_type"] == "TEXT_BOX"
        ]
        vml = [
            item for item in group
            if item["object_type"] == "VML_TEXT_BOX"
        ]

        if drawingml and vml:
            compatibility_group_index += 1
            group_id = f"compatibility_{compatibility_group_index}"

            for item in group:
                item["compatibility_group"] = group_id
                item["possible_compatibility_duplicate"] = True
        else:
            for item in group:
                item["compatibility_group"] = None
                item["possible_compatibility_duplicate"] = False

    for item in objects:
        item.setdefault("compatibility_group", None)
        item.setdefault("possible_compatibility_duplicate", False)

    object_counts = {}

    for item in objects:
        object_type = item["object_type"]
        object_counts[object_type] = (
            object_counts.get(object_type, 0) + 1
        )

    return {
        "drawings": drawings,
        "objects": objects,
        "equations": equations,
        "object_summary": {
            "total_objects": len(objects),
            "object_counts": object_counts,
            "legacy_vml_count": sum(
                item["object_type"] == "LEGACY_VML_PICTURE"
                for item in objects
            ),
            "text_box_count": sum(
                "TEXT_BOX" in item["object_type"]
                for item in objects
            ),
            "equation_count": len(equations),
        },
    }


def _extract_page_number_fields(archive):
    """
    Extract PAGE, NUMPAGES and SECTIONPAGES fields
    from every XML part in the DOCX package.
    """
    import re

    supported_fields = {"PAGE", "NUMPAGES", "SECTIONPAGES"}
    results = []

    for part_name in archive.namelist():
        if not part_name.endswith(".xml"):
            continue

        try:
            root = etree.fromstring(archive.read(part_name))
        except etree.XMLSyntaxError:
            continue

        # Complex fields: w:instrText
        for node in root.xpath('//*[local-name()="instrText"]'):
            instruction = (node.text or "").strip()

            match = re.match(r"([A-Za-z]+)", instruction)
            if not match:
                continue

            field_type = match.group(1).upper()

            if field_type in supported_fields:
                results.append({
                    "part": part_name,
                    "field_type": field_type,
                    "instruction": instruction,
                    "field_kind": "complex",
                })

        # Simple fields: w:fldSimple
        for node in root.xpath('//*[local-name()="fldSimple"]'):
            instruction = node.get(
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}instr",
                ""
            ).strip()

            match = re.match(r"([A-Za-z]+)", instruction)
            if not match:
                continue

            field_type = match.group(1).upper()

            if field_type in supported_fields:
                results.append({
                    "part": part_name,
                    "field_type": field_type,
                    "instruction": instruction,
                    "field_kind": "simple",
                })

    return results


def _extract_core_properties(document):
    cp = document.core_properties
    return {
        "title": cp.title,
        "subject": cp.subject,
        "author": cp.author,
        "keywords": cp.keywords,
        "comments": cp.comments,
        "category": cp.category,
        "created": cp.created.isoformat() if cp.created else None,
        "modified": cp.modified.isoformat() if cp.modified else None,
        "last_modified_by": cp.last_modified_by,
        "revision": cp.revision,
    }


def analyse_template_intelligence(file_bytes: bytes) -> dict:
    """Return a complete evidence-oriented inspection profile for a DOCX."""
    if not isinstance(file_bytes, (bytes, bytearray)) or not file_bytes:
        raise ValueError("Template file is empty or is not bytes.")

    try:
        with zipfile.ZipFile(BytesIO(file_bytes)) as archive:
            bad_member = archive.testzip()
            if bad_member:
                raise ValueError(f"DOCX package contains a corrupt member: {bad_member}")
            document = Document(BytesIO(file_bytes))
            body = _container_blocks(document, "document")
            sections = []
            header_footer = []
            for index, section in enumerate(document.sections, 1):
                sections.append(_section_profile(section, index))
                header_footer.append({
                    "section": index,
                    "default_header": _container_blocks(section.header, f"section_{index}_default_header"),
                    "default_footer": _container_blocks(section.footer, f"section_{index}_default_footer"),
                    "first_page_header": _container_blocks(section.first_page_header, f"section_{index}_first_page_header"),
                    "first_page_footer": _container_blocks(section.first_page_footer, f"section_{index}_first_page_footer"),
                    "even_page_header": _container_blocks(section.even_page_header, f"section_{index}_even_page_header"),
                    "even_page_footer": _container_blocks(section.even_page_footer, f"section_{index}_even_page_footer"),
                    "header_linked_to_previous": section.header.is_linked_to_previous,
                    "footer_linked_to_previous": section.footer.is_linked_to_previous,
                })

            tables = body["tables"][:]
            for hf in header_footer:
                for key in ("default_header", "default_footer", "first_page_header",
                            "first_page_footer", "even_page_header", "even_page_footer"):
                    tables.extend(hf[key]["tables"])

            visual_inventory = _extract_drawing_extents(archive)

            drawings = visual_inventory["drawings"]
            visual_objects = visual_inventory["objects"]
            equations = visual_inventory["equations"]
            object_summary = visual_inventory["object_summary"]
            page_number_fields = _extract_page_number_fields(archive)
            colors = Counter()
            fonts = Counter()
            font_sizes = Counter()
            for p in body["paragraphs"]:
                for run in p["runs"]:
                    if run["font"]:
                        fonts[run["font"]] += 1
                    if run["font_size_pt"] is not None:
                        font_sizes[str(run["font_size_pt"])] += 1
                    color = run["color"] or {}
                    if color.get("rgb"):
                        colors[color["rgb"]] += 1

            xml_inventory = _xml_part_inventory(archive)
            image_assets = _package_visual_assets(archive)
            numbering = _extract_numbering(document)

        profile = {
            "schema_version": "1.0.0",
            "extraction_method": ["python-docx", "OOXML", "ZIP package inspection"],
            "document_properties": _extract_core_properties(document),
            "document_content": body,
            "sections": sections,
            "headers_footers": header_footer,
            "page_number_fields": page_number_fields,
            "styles": _extract_styles(document),
            "tables": tables,
            "drawings": drawings,
            "visual_objects": visual_objects,
            "object_summary": object_summary,
            "equations": equations,
            "image_assets": image_assets,
            "numbering": numbering,
            "package_inventory": xml_inventory,
            "summary": {
                "body_paragraph_count": len(body["paragraphs"]),
                "body_table_count": len(body["tables"]),
                "section_count": len(sections),
                "style_count": len(document.styles),
                "drawing_count": len(drawings),
                "inline_drawing_count": sum(d["positioning"] == "inline" for d in drawings),
                "floating_drawing_count": sum(d["positioning"] == "floating" for d in drawings),
                "image_asset_count": len(image_assets),
                "xml_part_count": xml_inventory["xml_part_count"],
                "most_common_fonts": fonts.most_common(15),
                "most_common_font_sizes_pt": font_sizes.most_common(15),
                "explicit_text_colors": colors.most_common(20),
                "visual_object_count": len(visual_objects),
                "legacy_vml_count": object_summary["legacy_vml_count"],
                "text_box_count": object_summary["text_box_count"],
                "equation_count": object_summary["equation_count"],
            },
            "limitations": [
                "Theme-based colors are reported as theme references; they are not converted to rendered RGB values.",
                "Rendered page positions, exact line wrapping and visual appearance require PDF rendering and page-image inspection.",
                "Embedded objects and unsupported OOXML extensions are inventoried but are not fully semantically interpreted.",
                "A DOCX sample may not contain every journal rule; absent properties remain unknown rather than being invented.",
            ],
        }
        return profile
    except zipfile.BadZipFile as exc:
        raise ValueError("Uploaded file is not a valid DOCX package.") from exc


def analyse_journal_template_complete(file_bytes: bytes) -> dict:
    """Compatibility wrapper: preserve V2 fields and append deep evidence."""
    from app.services.template_analyser_v2 import analyse_journal_template_v2

    base_profile = analyse_journal_template_v2(file_bytes)
    deep_profile = analyse_template_intelligence(file_bytes)

    base_profile["deep_inspection"] = deep_profile
    base_profile["page_number_fields"] = deep_profile["page_number_fields"]

    return base_profile