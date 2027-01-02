
from io import BytesIO
from pathlib import Path
import re
from copy import deepcopy

from docx import Document
from docx.oxml import OxmlElement
from docx.shared import Inches, Pt
from docx.shared import RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from app.services.page_balancing_manager import analyze_page_balance
from app.services.adaptive_table_layout_manager import (
    analyse_table_layout,
    adjust_table_column_widths,
)

from app.services.adaptive_figure_layout_manager import (
    resize_adaptive_figures,
)

from app.services.document_layout_coordinator import (
    coordinate_document_layout,
)
from app.services.figure_caption_mapper import (
    map_figures_to_captions,
)
from app.services.figure_manager import inspect_images

from app.services.template_analyser_v2 import (
    classify_paragraph,
    get_alignment,
    extract_run_formatting,
)
from app.services.formatting_evidence_aggregator import (
    aggregate_formatting_evidence,
)
from app.services.reference_manager import format_reference_paragraphs
from app.services.section_manager import (
    manage_sections,
    set_column_count,
)


ALIGNMENTS = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}

_OOXML_CHILD_ORDER = {
    "tblPr": ("tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
              "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders",
              "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription"),
    "tcPr": ("cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap",
             "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark", "headers"),
    "pPr": ("pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
            "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
            "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
            "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorInd", "suppressOverlap",
            "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle",
            "rPr", "sectPr"),
    "rPr": ("rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike",
            "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden",
            "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
            "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
            "specVanish", "oMath"),
    "sectPr": ("headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar",
               "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign",
               "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings"),
}


def _insert_schema_ordered(parent, node):
    """Insert a w:* property in the OOXML schema order for known parents."""
    parent_name = parent.tag.rsplit("}", 1)[-1]
    child_order = _OOXML_CHILD_ORDER.get(parent_name)
    if not child_order:
        parent.append(node)
        return
    ranks = {name: index for index, name in enumerate(child_order)}
    node_name = node.tag.rsplit("}", 1)[-1]
    node_rank = ranks.get(node_name)
    if node_rank is None:
        parent.append(node)
        return
    for index, existing in enumerate(parent):
        rank = ranks.get(existing.tag.rsplit("}", 1)[-1])
        if rank is not None and rank > node_rank:
            parent.insert(index, node)
            return
    parent.append(node)


def _copy_xml_child(source_parent, target_parent, tag):
    """Replace one formatting property while leaving all content XML alone."""
    source = source_parent.find(qn(tag)) if source_parent is not None else None
    if source is None:
        return False
    target = target_parent.find(qn(tag))
    if target is not None:
        target_parent.remove(target)
    _insert_schema_ordered(target_parent, deepcopy(source))
    return True


def _nested_tables(tables):
    for table in tables:
        yield table
        for row in table.rows:
            for cell in row.cells:
                yield from _nested_tables(cell.tables)


def _table_caption(table):
    element = table._tbl
    node = element.getprevious()
    while node is not None:
        if node.tag.endswith("}p"):
            text = "".join(node.xpath(".//w:t/text()") or []).strip()
            if not text:
                node = node.getprevious()
                continue
            if re.match(r"^(?:table|tab\.)\s*[0-9ivxlcdm]+", text, re.I):
                return text
            break
        if node.tag.endswith("}tbl"):
            break
        node = node.getprevious()
    return ""


def _word_tokens(value):
    return set(re.findall(r"[a-z0-9]+", (value or "").casefold()))


def _table_similarity(target, source):
    target_rows, source_rows = len(target.rows), len(source.rows)
    target_cols, source_cols = len(target.columns), len(source.columns)
    score = 0.32 if target_cols == source_cols else 0.0
    score += 0.15 * (min(target_rows, source_rows) / max(target_rows, source_rows))
    target_text = _word_tokens(" ".join(cell.text for row in target.rows for cell in row.cells))
    source_text = _word_tokens(" ".join(cell.text for row in source.rows for cell in row.cells))
    union = target_text | source_text
    score += 0.35 * (len(target_text & source_text) / len(union) if union else 0)
    if target.rows and source.rows:
        target_head = _word_tokens(" ".join(cell.text for cell in target.rows[0].cells))
        source_head = _word_tokens(" ".join(cell.text for cell in source.rows[0].cells))
        head_union = target_head | source_head
        score += 0.25 * (len(target_head & source_head) / len(head_union) if head_union else 0)
    target_caption = _word_tokens(_table_caption(target))
    source_caption = _word_tokens(_table_caption(source))
    if target_caption and source_caption:
        caption_union = target_caption | source_caption
        score += 0.45 * len(target_caption & source_caption) / len(caption_union)
    return round(score, 4)


def _document_paragraphs(document):
    yield from document.paragraphs
    for table in _nested_tables(document.tables):
        for row in table.rows:
            for cell in row.cells:
                yield from cell.paragraphs


def _apply_table_template(document, template_document):
    """Apply explicit table/cell and text styling from matching template tables."""
    target_tables = list(_nested_tables(document.tables))
    source_tables = list(_nested_tables(template_document.tables))
    applied = {"tables": 0, "cells": 0, "paragraphs": 0, "runs": 0}
    available = set(range(len(source_tables)))
    matches = []
    ambiguous = []
    for target_index, target in enumerate(target_tables):
        ranked = sorted(
            ((_table_similarity(target, source_tables[index]), index) for index in available),
            reverse=True,
        )
        if not ranked:
            continue
        best_score, source_index = ranked[0]
        second_score = ranked[1][0] if len(ranked) > 1 else -1
        if best_score < 0.42 or (len(ranked) > 1 and best_score - second_score < 0.06):
            ambiguous.append({"manuscript_table": target_index + 1, "best_score": best_score,
                              "runner_up_score": second_score, "reason": "No confident unique structural/content match."})
            continue
        source = source_tables[source_index]
        matches.append({"manuscript_table": target_index + 1, "template_table": source_index + 1,
                        "confidence_score": best_score})
        available.remove(source_index)
        source_pr, target_pr = source._tbl.tblPr, target._tbl.tblPr
        # Width/grid values are calculated from the manuscript's available
        # column geometry. Copying template widths here would conflict with
        # the already-updated tblGrid and tcW values across renderers.
        for tag in ("w:tblBorders", "w:tblLayout", "w:tblInd", "w:jc"):
            if _copy_xml_child(source_pr, target_pr, tag):
                applied["tables"] += 1
        rows = min(len(target.rows), len(source.rows))
        for row_index in range(rows):
            columns = min(len(target.rows[row_index].cells), len(source.rows[row_index].cells))
            for col_index in range(columns):
                target_cell = target.rows[row_index].cells[col_index]
                source_cell = source.rows[row_index].cells[col_index]
                for tag in ("w:tcBorders", "w:shd", "w:vAlign", "w:tcMar"):
                    if _copy_xml_child(source_cell._tc.tcPr, target_cell._tc.get_or_add_tcPr(), tag):
                        applied["cells"] += 1
                for p_index, target_p in enumerate(target_cell.paragraphs):
                    if p_index >= len(source_cell.paragraphs):
                        break
                    source_p = source_cell.paragraphs[p_index]
                    if source_p._p.pPr is not None:
                        target_p._p.get_or_add_pPr()
                        for tag in ("w:jc", "w:spacing", "w:ind", "w:pBdr", "w:shd", "w:tabs"):
                            if _copy_xml_child(source_p._p.pPr, target_p._p.pPr, tag):
                                applied["paragraphs"] += 1
                    for run_index, target_run in enumerate(target_p.runs):
                        if run_index >= len(source_p.runs):
                            break
                        src_rpr = source_p.runs[run_index]._r.rPr
                        if src_rpr is not None and _copy_xml_child(src_rpr, target_run._r.get_or_add_rPr(), "w:rFonts"):
                            applied["runs"] += 1
                        if src_rpr is not None:
                            for tag in ("w:sz", "w:b", "w:i", "w:color", "w:vertAlign", "w:spacing"):
                                if _copy_xml_child(src_rpr, target_run._r.get_or_add_rPr(), tag):
                                    applied["runs"] += 1
    return {"template_tables": len(source_tables), "manuscript_tables": len(target_tables), **applied,
            "matches": matches, "ambiguous_tables": ambiguous,
            "unmatched_template_tables": len(available),
            "unmatched_manuscript_tables": len(ambiguous) + max(0, len(target_tables) - len(source_tables))}


def _apply_header_footer_template(document, template_document):
    """Transfer layout properties to existing header/footer paragraphs only."""
    applied = 0
    skipped = 0
    page_fields_added = 0
    variants = ("header", "footer", "first_page_header", "first_page_footer", "even_page_header", "even_page_footer")

    def has_reference(section, variant):
        kind = "header" if "header" in variant else "footer"
        ref_type = "default"
        if "first_page" in variant:
            ref_type = "first"
        elif "even_page" in variant:
            ref_type = "even"
        return any(
            node.get(qn("w:type"), "default") == ref_type
            for node in section._sectPr.findall(qn(f"w:{kind}Reference"))
        )

    def field_nodes(paragraph):
        result = []
        active = False
        for child in paragraph._p:
            if child.tag == qn("w:fldSimple"):
                instruction = child.get(qn("w:instr"), "")
                if re.search(r"\b(?:PAGE|NUMPAGES)\b", instruction, re.I):
                    result.append(deepcopy(child))
                continue
            if child.tag == qn("w:r"):
                instr = child.xpath(".//w:instrText")
                begins = child.xpath(".//w:fldChar[@w:fldCharType='begin']")
                ends = child.xpath(".//w:fldChar[@w:fldCharType='end']")
                is_page_instruction = any(re.search(r"\b(?:PAGE|NUMPAGES)\b", node.text or "", re.I) for node in instr)
                if begins and is_page_instruction:
                    active = True
                if active:
                    result.append(deepcopy(child))
                if ends and active:
                    active = False
        return result

    def contains_page_field(container):
        return any(field_nodes(paragraph) for paragraph in container.paragraphs)

    for index, target_section in enumerate(document.sections):
        source_section = template_document.sections[min(index, len(template_document.sections) - 1)]
        for variant in variants:
            if not has_reference(target_section, variant) and not has_reference(source_section, variant):
                continue
            target_container = getattr(target_section, variant)
            source_container = getattr(source_section, variant)
            source_page_fields = []
            for source_paragraph in source_container.paragraphs:
                source_page_fields.extend(field_nodes(source_paragraph))
            target_has_page_field = contains_page_field(target_container)
            source_paragraphs = [p for p in source_container.paragraphs if p.text.strip() or p._p.pPr is not None]
            target_paragraphs = [p for p in target_container.paragraphs if p.text.strip() or p._p.pPr is not None]
            for target_p, source_p in zip(target_paragraphs, source_paragraphs):
                if source_p._p.pPr is not None:
                    target_p._p.get_or_add_pPr()
                    for tag in ("w:jc", "w:spacing", "w:ind", "w:pBdr", "w:tabs"):
                        applied += int(_copy_xml_child(source_p._p.pPr, target_p._p.pPr, tag))
                if source_p.runs and target_p.runs:
                    source_run = source_p.runs[0]._r.rPr
                    if source_run is not None:
                        for target_run in target_p.runs:
                            for tag in ("w:rFonts", "w:sz", "w:b", "w:i", "w:color", "w:smallCaps"):
                                applied += int(_copy_xml_child(source_run, target_run._r.get_or_add_rPr(), tag))
            skipped += max(0, len(target_paragraphs) - len(source_paragraphs))
            if source_page_fields and not target_has_page_field:
                target_paragraph = target_container.paragraphs[0]
                for field_node in source_page_fields:
                    target_paragraph._p.append(field_node)
                page_fields_added += len(source_page_fields)
    return {"properties_applied": applied, "paragraphs_without_template_match": skipped,
            "preserved_existing_header_footer_content": True,
            "page_number_fields_added": page_fields_added}


def _format_equations(document, template_document):
    from app.services.equation_manager import (
        detect_equation_number,
        get_equation_elements,
        get_equation_text,
    )
    source_alignments = []
    template_numbered = 0
    for paragraph in _document_paragraphs(template_document):
        equations = get_equation_elements(paragraph)
        if equations:
            if paragraph.alignment in ALIGNMENTS.values():
                source_alignments.append(paragraph.alignment)
            if detect_equation_number(" ".join([paragraph.text] + [get_equation_text(eq) for eq in equations])):
                template_numbered += 1
    counts = {alignment: source_alignments.count(alignment) for alignment in set(source_alignments)}
    chosen = max(counts, key=counts.get) if counts else None
    confidence = counts[chosen] / len(source_alignments) if chosen is not None else 0
    formatted = 0
    equation_paragraphs = 0
    manuscript_numbered = 0
    for paragraph in _document_paragraphs(document):
        equations = get_equation_elements(paragraph)
        if equations:
            equation_paragraphs += 1
            if detect_equation_number(" ".join([paragraph.text] + [get_equation_text(eq) for eq in equations])):
                manuscript_numbered += 1
            if chosen is not None and confidence >= 0.6:
                paragraph.alignment = chosen
                paragraph.paragraph_format.keep_together = True
                formatted += 1
    names = {value: key for key, value in ALIGNMENTS.items()}
    math_alignment = names.get(chosen)
    math_properties_updated = 0
    if math_alignment:
        for paragraph in _document_paragraphs(document):
            if not get_equation_elements(paragraph):
                continue
            for math_paragraph in paragraph._p.xpath(".//m:oMathPara"):
                math_properties = math_paragraph.find(qn("m:oMathParaPr"))
                if math_properties is None:
                    math_properties = OxmlElement("m:oMathParaPr")
                    math_paragraph.insert(0, math_properties)
                math_jc = math_properties.find(qn("m:jc"))
                if math_jc is None:
                    math_jc = OxmlElement("m:jc")
                    math_properties.append(math_jc)
                math_jc.set(qn("m:val"), math_alignment)
                math_properties_updated += 1
    return {"manuscript_equation_paragraphs": equation_paragraphs,
            "template_equation_samples": len(source_alignments),
            "template_numbered_equation_paragraphs": template_numbered,
            "manuscript_numbered_equation_paragraphs": manuscript_numbered,
            "alignment_applied": math_alignment, "alignment_confidence": round(confidence, 3),
            "formatted_paragraphs": formatted,
            "unsupported_or_unresolved": max(0, equation_paragraphs - formatted),
            "math_paragraph_alignment_properties_updated": math_properties_updated,
            "equation_content_xml_modified": False}


def get_target_column_layout(page_profile):
    """
    Read the target journal's section column configuration.

    Returns the first section's column count and the main
    content column count.
    """

    sections = page_profile.get("sections", [])

    if not sections:
        return {
            "sections": [],
            "front_columns": 1,
            "main_columns": 1,
        }

    front_columns = sections[0].get("columns", 1)
    main_columns = sections[-1].get("columns", front_columns)

    front_columns = max(1, min(int(front_columns or 1), 3))
    main_columns = max(1, min(int(main_columns or 1), 3))

    return {
        "sections": sections,
        "front_columns": front_columns,
        "main_columns": main_columns,
    }


def apply_role_format(paragraph, rule):
    if not rule:
        return

    font_name = rule.get("font")
    font_size = rule.get("font_size_pt")
    alignment = rule.get("alignment")

    if alignment in ALIGNMENTS:
        paragraph.alignment = ALIGNMENTS[alignment]

    for run in paragraph.runs:
        if font_name:
            run.font.name = font_name

        if font_size:
            run.font.size = Pt(font_size)


def apply_aggregated_paragraph_format(paragraph, rules):
    """Apply only paragraph properties supported by strong evidence."""

    applied = []
    paragraph_format = paragraph.paragraph_format

    alignment_map = {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "both": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }

    def safe_value(name):
        rule = rules.get(name, {})

        if (
            rule.get("status") == "consistent"
            and rule.get("coverage", 0) >= 0.8
            and rule.get("sample_count", 0) >= 2
        ):
            return rule.get("value")

        return None

    alignment = safe_value("alignment")

    if alignment in alignment_map:
        paragraph_format.alignment = alignment_map[alignment]
        applied.append("alignment")

    for name, attribute in (
        ("space_before_pt", "space_before"),
        ("space_after_pt", "space_after"),
        ("left_indent_pt", "left_indent"),
        ("right_indent_pt", "right_indent"),
    ):
        value = safe_value(name)

        if value is not None:
            setattr(paragraph_format, attribute, Pt(value))
            applied.append(name)

    line_spacing = safe_value("line_spacing")
    if isinstance(line_spacing, dict) and isinstance(line_spacing.get("value"), (int, float)):
        if line_spacing.get("unit") == "line_multiple":
            paragraph_format.line_spacing = float(line_spacing["value"])
        else:
            paragraph_format.line_spacing = Pt(line_spacing["value"])
            if line_spacing.get("line_rule") == "atLeast":
                paragraph_format.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
        applied.append("line_spacing")
    elif isinstance(line_spacing, (int, float)):
        paragraph_format.line_spacing = float(line_spacing)
        applied.append("line_spacing")

    first_line = safe_value("first_line_indent_pt")
    hanging = safe_value("hanging_indent_pt")

    # Do not apply contradictory first-line and hanging indents.
    if first_line is not None and hanging is not None:
        if first_line != 0 and hanging != 0:
            first_line = None
            hanging = None

    if hanging is not None and hanging > 0:
        paragraph_format.first_line_indent = Pt(-hanging)
        applied.append("hanging_indent_pt")

    elif first_line is not None:
        paragraph_format.first_line_indent = Pt(first_line)
        applied.append("first_line_indent_pt")

    return applied


def apply_aggregated_run_format(paragraph, rules, evidence_config):
    """Apply consistent run rules only when sample evidence is sufficient."""
    minimum_samples = evidence_config.get("minimum_samples", 2)
    minimum_coverage = evidence_config.get("minimum_coverage", 0.8)
    applied = []

    for property_name in (
        "font_name",
        "font_size_pt",
        "bold",
        "italic",
        "color",
    ):
        rule = rules.get(property_name, {})
        if (
            rule.get("status") != "consistent"
            or rule.get("sample_count", 0) < minimum_samples
            or rule.get("coverage", 0) < minimum_coverage
        ):
            continue

        value = rule.get("value")
        if value is None:
            continue

        if property_name == "color":
            if not isinstance(value, str) or not re.fullmatch(r"[0-9A-Fa-f]{6}", value):
                continue
            color = RGBColor.from_string(value)
            for run in paragraph.runs:
                run.font.color.rgb = color
        elif property_name == "font_name":
            for run in paragraph.runs:
                run.font.name = value
        elif property_name == "font_size_pt":
            for run in paragraph.runs:
                run.font.size = Pt(value)
        elif property_name in {"bold", "italic"} and isinstance(value, bool):
            for run in paragraph.runs:
                setattr(run.font, property_name, value)
        else:
            continue

        applied.append(property_name)

    return applied


def apply_page_format(document, page_profile):
    """
    Apply target journal page dimensions and margins.
    """

    sections = page_profile.get("sections", [])

    if not sections:
        return

    for index, section in enumerate(document.sections):
        template_section = sections[min(index, len(sections) - 1)]

        width = template_section.get("width_inches")
        height = template_section.get("height_inches")
        margins = template_section.get("margins_inches", {})

        if width:
            section.page_width = Inches(width)

        if height:
            section.page_height = Inches(height)

        if margins.get("top") is not None:
            section.top_margin = Inches(margins["top"])

        if margins.get("bottom") is not None:
            section.bottom_margin = Inches(margins["bottom"])

        if margins.get("left") is not None:
            section.left_margin = Inches(margins["left"])

        if margins.get("right") is not None:
            section.right_margin = Inches(margins["right"])


def apply_template_columns(document, template_sections):
    """
    Apply the target journal's column count to each document section.

    If the manuscript has more sections than the template,
    the final template section's layout is reused.
    """

    if not template_sections:
        return

    report = []

    for index, section in enumerate(document.sections):
        template_section = template_sections[
            min(index, len(template_sections) - 1)
        ]

        columns = int(template_section.get("columns", 1) or 1)
        columns = max(1, min(columns, 3))

        set_column_count(section._sectPr, columns)

        report.append({
            "document_section": index + 1,
            "columns_applied": columns,
        })

    return report

def get_object_geometry_resolver(mapping_result, object_type):
    records = (
        mapping_result.get("object_geometry_resolutions", [])
        if mapping_result else []
    )

    def resolve(record):
        matches = [
            item for item in records
            if str(item.get("object_type", "")).upper()
                == object_type.upper()
            and item.get("status") == "RESOLVED"
            and item.get("body_position") == record.get("body_position")
            and item.get("container") == record.get("container")
            and (
                item.get("table_index") is None
                or item.get("table_index") == record.get("table_index")
            )
            and (
                item.get("local_paragraph_index") is None
                or item.get("local_paragraph_index")
                    == record.get("local_paragraph_index")
            )
        ]

        # Ambiguous matches are deliberately not applied.
        if len(matches) != 1:
            return None

        return matches[0].get("geometry")

    return resolve

def format_manuscript_v2(
    manuscript_bytes: bytes,
    formatting_profile: dict,
    output_path: str,
    reference_rules: dict = None,
    mapping_result: dict = None,
    template_bytes: bytes = None
):
    if not formatting_profile:
        raise ValueError("Formatting profile is empty.")

    document = Document(BytesIO(manuscript_bytes))
    template_document = Document(BytesIO(template_bytes)) if template_bytes else None

    page_profile = formatting_profile.get("page", {})

    # 1. Determine the target journal's layout.
    column_layout = get_target_column_layout(page_profile)

    front_columns = column_layout["front_columns"]
    main_columns = column_layout["main_columns"]
    template_sections = column_layout["sections"]

    # 2. Create a front-matter/main-content section split only
    #    when the template actually has this layout.
    if (
        len(template_sections) > 1
        and front_columns == 1
        and main_columns > 1
    ):
        section_report = manage_sections(
            document,
            columns=main_columns,
        )
    else:
        section_report = {
            "status": "skipped",
            "message": (
                "No automatic front-matter split required "
                "by the detected journal layout."
            ),
        }

    # 3. Apply target page dimensions and margins BEFORE
    #    calculating table and figure widths.
    apply_page_format(document, page_profile)

    # 4. Apply the journal's actual column configuration.
    column_report = apply_template_columns(
        document,
        template_sections,
    )

    # 5. Analyse table layout without modifying document sections.
    table_geometry_resolver = get_object_geometry_resolver(
        mapping_result,
        "TABLE",
    )

    table_plans = analyse_table_layout(
        document,
        columns=main_columns,
        spacing_inches=0.2,
        geometry_resolver=table_geometry_resolver,
    )

    table_layout_report = {
        "total_tables": len(table_plans),
        "column_width_inches": (
            table_plans[0]["available_column_width_inches"]
            if table_plans
            else None
        ),
        "single_column_kept": sum(
            plan["action"] == "single_column"
            for plan in table_plans
        ),
        "full_width_applied": sum(
            plan["action"] == "full_width"
            for plan in table_plans
        ),
        "review_required": sum(
            plan["action"] == "review_unknown_width"
            for plan in table_plans
        ),
        "reports": [
            {
                "caption": plan["caption"],
                "width_inches": plan["width_inches"],
                "action": (
                    "full_width_pending"
                    if plan["action"] == "full_width"
                    else "single_column_kept"
                    if plan["action"] == "single_column"
                    else "review_unknown_width"
                ),
            }
            for plan in table_plans
        ],
    }

    print("Table layout analysis:", table_layout_report)

    # 6. Analyse figures before changing document structure.
    figure_mapping_report = map_figures_to_captions(document)

    figure_mappings = figure_mapping_report.get(
        "figure_mappings",
        [],
    )

    figure_geometry_resolver = get_object_geometry_resolver(
        mapping_result,
        "FIGURE",
    )

    image_reports = inspect_images(
        document,
        columns=main_columns,
        spacing_inches=0.2,
        geometry_resolver=figure_geometry_resolver,
    )

    # 7. Resize figures without creating section boundaries.
    figure_layout_report = resize_adaptive_figures(
        document=document,
        figure_mappings=figure_mappings,
        image_reports=image_reports,
    )

    print("Figure resizing:", figure_layout_report)

    # 8. Coordinate all full-width table and figure regions together.
    coordinated_layout_report = coordinate_document_layout(
        document=document,
        table_reports=table_plans,
        figure_mappings=figure_mappings,
        image_reports=image_reports,
        normal_columns=main_columns,
    )

    print(
        "Coordinated document layout:",
        coordinated_layout_report,
    )

    # 9. Adjust table widths after section transitions.
    table_width_report = adjust_table_column_widths(document)

    table_formatting_report = (
        _apply_table_template(document, template_document)
        if template_document is not None
        else {"status": "skipped", "reason": "Template DOCX bytes were not supplied."}
    )
    equation_formatting_report = (
        _format_equations(document, template_document)
        if template_document is not None
        else {"status": "skipped", "reason": "Template DOCX bytes were not supplied."}
    )
    header_footer_formatting_report = (
        _apply_header_footer_template(document, template_document)
        if template_document is not None
        else {"status": "skipped", "reason": "Template DOCX bytes were not supplied."}
    )

    print("Table width adjustment:", table_width_report)



 

    # 9. Apply paragraph formatting.
    # M4 uses the M3 mapping when supplied. The legacy classifier
    # remains available for callers that do not provide a mapping.
    paragraph_formatting_report = {
        "mode": "legacy_classifier",
        "matched": 0,
        "unmatched": 0,
        "skipped": 0,
    }

    if mapping_result is not None:
        if mapping_result.get("status") != "success":
            raise ValueError("M3 mapping result is not successful.")

        paragraph_mappings = mapping_result.get(
            "paragraph_mappings", []
        )

        aggregated_formatting_evidence = (
            aggregate_formatting_evidence(
                paragraph_mappings,
                minimum_samples=2,
                minimum_coverage=0.8,
                template_formatting_evidence=(
                    mapping_result
                    .get("template_analysis", {})
                    .get("formatting_evidence", {})
                ),
            )
        )

        mappings_by_index = {
            item["manuscript_paragraph_index"]: item
            for item in paragraph_mappings
            if isinstance(item, dict)
            and isinstance(
                item.get("manuscript_paragraph_index"), int
            )
        }

        paragraph_formatting_report["mode"] = "m3_mapping"

        for index, paragraph in enumerate(document.paragraphs):
            mapping = mappings_by_index.get(index)

            if mapping is None:
                paragraph_formatting_report["skipped"] += 1
                continue

            if mapping.get("status") != "matched":
                paragraph_formatting_report["unmatched"] += 1
                continue

            rule = mapping.get("formatting_rules")

            if not isinstance(rule, dict) or not rule:
                paragraph_formatting_report["skipped"] += 1
                continue

            apply_role_format(paragraph, rule)
            paragraph_formatting_report["matched"] += 1

            template_role = mapping.get("template_role")

            role_evidence = aggregated_formatting_evidence.get(
                "roles", {}
            ).get(template_role, {})

            paragraph_rules = role_evidence.get(
                "paragraph_rules", {}
            )

            applied_properties = apply_aggregated_paragraph_format(
                paragraph,
                paragraph_rules,
            )
            applied_run_properties = apply_aggregated_run_format(
                paragraph,
                role_evidence.get("run_rules", {}),
                aggregated_formatting_evidence,
            )

            paragraph_formatting_report.setdefault(
                "aggregated_properties_applied", 0
            )

            paragraph_formatting_report[
                "aggregated_properties_applied"
            ] += len(applied_properties)
            paragraph_formatting_report.setdefault(
                "aggregated_run_properties_applied", 0
            )
            paragraph_formatting_report[
                "aggregated_run_properties_applied"
            ] += len(applied_run_properties)

    else:
        role_rules = formatting_profile.get("role_rules", {})

        for paragraph in document.paragraphs:
            if not paragraph.text.strip():
                continue

            runs = extract_run_formatting(paragraph)

            role = classify_paragraph(
                paragraph.text,
                get_alignment(paragraph),
                runs,
            )

            rule = role_rules.get(role)

            if rule:
                apply_role_format(paragraph, rule)

    # 10. Apply reference formatting.
    reference_report = None

    if reference_rules:
        reference_report = format_reference_paragraphs(
            document,
            formatting_rules=reference_rules,
        )

    # 11. Save formatted document.
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)

    document.save(str(output))

    # 12. Analyse rendered page balance (diagnostic only).
    try:
        page_balance_report = analyze_page_balance(output)
    except Exception as exc:
        page_balance_report = {
            "status": "error",
            "message": f"Page balance analysis failed: {type(exc).__name__}",
        }

    return {
        "output_file": str(output),
        "section_management": section_report,
        "column_layout": {
            "front_matter_columns": front_columns,
            "main_content_columns": main_columns,
            "sections": column_report,
        },
        "adaptive_table_layout": table_layout_report,
        "figure_mapping": figure_mapping_report,
        "figure_layout": figure_layout_report,
        "coordinated_document_layout": coordinated_layout_report,
        "reference_formatting": reference_report,
        "paragraph_formatting": paragraph_formatting_report,
        "aggregated_formatting_evidence": (
            aggregated_formatting_evidence
            if mapping_result is not None
            else None
        ),
        "table_width_adjustment": table_width_report,
        "table_formatting": table_formatting_report,
        "equation_formatting": equation_formatting_report,
        "header_footer_formatting": header_footer_formatting_report,
        "page_balance": page_balance_report,
    }
