
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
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
    mapping_result: dict = None
):
    if not formatting_profile:
        raise ValueError("Formatting profile is empty.")

    document = Document(BytesIO(manuscript_bytes))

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

            paragraph_formatting_report.setdefault(
                "aggregated_properties_applied", 0
            )

            paragraph_formatting_report[
                "aggregated_properties_applied"
            ] += len(applied_properties)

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
        "page_balance": page_balance_report,
    }
