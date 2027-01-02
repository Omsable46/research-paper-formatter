"""Independent validation of generated DOCX formatting against template evidence."""

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH


ALIGNMENTS = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    "both": WD_ALIGN_PARAGRAPH.JUSTIFY,
}

GEOMETRY_TOLERANCE_INCHES = 0.02
FONT_SIZE_TOLERANCE_PT = 0.25


def _check(name, expected, actual, tolerance=None):
    if expected is None:
        return {
            "status": "UNKNOWN",
            "expected": None,
            "actual": actual,
            "reason": "Template evidence does not specify this property.",
        }

    if actual is None:
        return {
            "status": "UNKNOWN",
            "expected": expected,
            "actual": None,
            "reason": "The generated document does not expose a direct value.",
        }

    if tolerance is not None:
        passed = abs(float(expected) - float(actual)) <= tolerance
    else:
        passed = expected == actual

    return {
        "status": "PASSED" if passed else "FAILED",
        "expected": expected,
        "actual": actual,
    }


def _section_checks(document, template_sections):
    results = []

    for index, section in enumerate(document.sections):
        template = (
            template_sections[min(index, len(template_sections) - 1)]
            if template_sections else {}
        )

        checks = {
            "page_width_inches": _check(
                "page_width_inches",
                template.get("width_inches"),
                section.page_width.inches if section.page_width else None,
                GEOMETRY_TOLERANCE_INCHES,
            ),
            "page_height_inches": _check(
                "page_height_inches",
                template.get("height_inches"),
                section.page_height.inches if section.page_height else None,
                GEOMETRY_TOLERANCE_INCHES,
            ),
        }

        margins = template.get("margins_inches", {})
        for side in ("top", "bottom", "left", "right"):
            actual = getattr(section, f"{side}_margin")
            checks[f"{side}_margin_inches"] = _check(
                f"{side}_margin_inches",
                margins.get(side),
                actual.inches if actual is not None else None,
                GEOMETRY_TOLERANCE_INCHES,
            )

        cols = section._sectPr.find(
            "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}cols"
        )
        actual_columns = 1
        if cols is not None:
            value = cols.get(
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}num"
            )
            if value:
                actual_columns = int(value)

        checks["columns"] = _check(
            "columns",
            template.get("columns"),
            actual_columns,
        )

        expected_spacing = template.get("column_spacing_inches")
        if expected_spacing is not None:
            checks["column_spacing_inches"] = {
                "status": "NOT_IMPLEMENTED",
                "expected": expected_spacing,
                "actual": None,
                "reason": (
                    "The current formatter sets column count but does not "
                    "apply template column spacing."
                ),
            }

        results.append({
            "document_section": index + 1,
            "template_section": min(index + 1, len(template_sections))
            if template_sections else None,
            "checks": checks,
        })

    return results


def _aggregated_paragraph_checks(
    paragraph,
    paragraph_rules,
    aggregated_evidence,
):
    """Validate paragraph properties supported by reliable aggregated evidence."""

    results = {}
    paragraph_format = paragraph.paragraph_format

    minimum_samples = aggregated_evidence.get("minimum_samples", 2)
    minimum_coverage = aggregated_evidence.get("minimum_coverage", 0.8)

    property_map = {
        "space_before_pt": paragraph_format.space_before,
        "space_after_pt": paragraph_format.space_after,
        "left_indent_pt": paragraph_format.left_indent,
        "right_indent_pt": paragraph_format.right_indent,
    }

    for name, actual_length in property_map.items():
        rule = paragraph_rules.get(name, {})

        if (
            rule.get("status") != "consistent"
            or rule.get("sample_count", 0) < minimum_samples
            or rule.get("coverage", 0) < minimum_coverage
        ):
            continue

        actual = actual_length.pt if actual_length is not None else None

        results[name] = _check(
            name,
            rule.get("value"),
            actual,
            0.25,
        )

    alignment_rule = paragraph_rules.get("alignment", {})
    if (
        alignment_rule.get("status") == "consistent"
        and alignment_rule.get("sample_count", 0) >= minimum_samples
        and alignment_rule.get("coverage", 0) >= minimum_coverage
    ):
        expected_alignment = alignment_rule.get("value")

        if expected_alignment in ALIGNMENTS:
            results["alignment"] = _check(
                "alignment",
                ALIGNMENTS[expected_alignment],
                paragraph.alignment,
            )
        else:
            results["alignment"] = {
                "status": "UNKNOWN",
                "expected": expected_alignment,
                "actual": paragraph.alignment,
                "reason": "Aggregated alignment evidence is not recognised.",
            }

    first_rule = paragraph_rules.get("first_line_indent_pt", {})
    hanging_rule = paragraph_rules.get("hanging_indent_pt", {})

    def eligible(rule):
        return (
            rule.get("status") == "consistent"
            and rule.get("sample_count", 0) >= minimum_samples
            and rule.get("coverage", 0) >= minimum_coverage
        )

    if eligible(first_rule) and eligible(hanging_rule):
        first_value = first_rule.get("value") or 0
        hanging_value = hanging_rule.get("value") or 0

        if first_value != 0 and hanging_value != 0:
            # The formatter suppresses contradictory first-line and hanging
            # indentation evidence, so the validator must do the same.
            pass
        elif first_value != 0:
            actual = (
                paragraph_format.first_line_indent.pt
                if paragraph_format.first_line_indent is not None
                else None
            )
            results["first_line_indent_pt"] = _check(
                "first_line_indent_pt", first_value, actual, 0.25
            )
        elif hanging_value != 0:
            actual = (
                paragraph_format.first_line_indent.pt
                if paragraph_format.first_line_indent is not None
                else None
            )
            results["hanging_indent_pt"] = _check(
                "hanging_indent_pt", hanging_value, -actual if actual is not None else None, 0.25
            )
    elif eligible(first_rule):
        expected = first_rule.get("value")
        actual = (
            paragraph_format.first_line_indent.pt
            if paragraph_format.first_line_indent is not None
            else None
        )
        results["first_line_indent_pt"] = _check(
            "first_line_indent_pt", expected, actual, 0.25
        )
    elif eligible(hanging_rule):
        expected = hanging_rule.get("value")
        actual = (
            paragraph_format.first_line_indent.pt
            if paragraph_format.first_line_indent is not None
            else None
        )
        results["hanging_indent_pt"] = _check(
            "hanging_indent_pt",
            expected,
            -actual if actual is not None else None,
            0.25,
        )

    return results


def _aggregated_run_checks(paragraph, run_rules, aggregated_evidence):
    """Check reliable template run evidence on all nonempty output runs."""
    results = {}
    runs = [run for run in paragraph.runs if run.text.strip()]
    minimum_samples = aggregated_evidence.get("minimum_samples", 2)
    minimum_coverage = aggregated_evidence.get("minimum_coverage", 0.8)

    for property_name in (
        "font_name",
        "font_size_pt",
        "bold",
        "italic",
        "color",
    ):
        rule = run_rules.get(property_name, {})
        if (
            rule.get("status") != "consistent"
            or rule.get("sample_count", 0) < minimum_samples
            or rule.get("coverage", 0) < minimum_coverage
        ):
            continue

        expected = rule.get("value")
        actual_values = []
        for run in runs:
            if property_name == "font_name":
                value = run.font.name
            elif property_name == "font_size_pt":
                value = run.font.size.pt if run.font.size is not None else None
            elif property_name in {"bold", "italic"}:
                value = getattr(run, property_name)
            else:
                color = run.font.color.rgb
                value = str(color) if color is not None else None
            actual_values.append(value)

        if not runs or any(value is None for value in actual_values):
            status = "UNKNOWN"
        elif property_name == "font_size_pt":
            status = (
                "PASSED"
                if all(
                    abs(value - expected) <= FONT_SIZE_TOLERANCE_PT
                    for value in actual_values
                )
                else "FAILED"
            )
        else:
            status = (
                "PASSED"
                if all(str(value).upper() == str(expected).upper() for value in actual_values)
                else "FAILED"
            )

        results[property_name] = {
            "status": status,
            "expected": expected,
            "actual": actual_values,
        }

    return results


def _paragraph_checks(
    document,
    mapping_result,
    aggregated_formatting_evidence=None,
):
    results = []
    mappings = mapping_result.get("paragraph_mappings", [])

    aggregated_evidence = aggregated_formatting_evidence or {}
    roles = aggregated_evidence.get("roles", {})

    for mapping in mappings:
        if not isinstance(mapping, dict):
            continue

        if mapping.get("status") != "matched":
            continue

        index = mapping.get("manuscript_paragraph_index")
        if not isinstance(index, int) or not 0 <= index < len(document.paragraphs):
            results.append({
                "paragraph_index": index,
                "status": "UNKNOWN",
                "reason": "Mapped paragraph index is unavailable in output.",
            })
            continue

        paragraph = document.paragraphs[index]
        rules = mapping.get("formatting_rules") or {}
        checks = {}

        expected_alignment = rules.get("alignment")
        if expected_alignment in ALIGNMENTS:
            checks["alignment"] = _check(
                "alignment",
                ALIGNMENTS[expected_alignment],
                paragraph.alignment,
            )
        elif expected_alignment is not None:
            checks["alignment"] = {
                "status": "UNKNOWN",
                "expected": expected_alignment,
                "actual": paragraph.alignment,
                "reason": "Template alignment evidence is not recognised.",
            }

        expected_font = rules.get("font")
        expected_size = rules.get("font_size_pt")
        nonempty_runs = [run for run in paragraph.runs if run.text.strip()]

        if expected_font is not None:
            if not nonempty_runs:
                checks["font_name"] = _check("font_name", expected_font, None)
            else:
                actual_fonts = [run.font.name for run in nonempty_runs]
                if any(font is None for font in actual_fonts):
                    font_status = "UNKNOWN"
                else:
                    font_status = (
                        "PASSED"
                        if all(font == expected_font for font in actual_fonts)
                        else "FAILED"
                    )

                checks["font_name"] = {
                    "status": font_status,
                    "expected": expected_font,
                    "actual": actual_fonts,
                    "reason": (
                        "One or more runs use inherited font formatting."
                        if font_status == "UNKNOWN"
                        else None
                    ),
                }

        if expected_size is not None:
            if not nonempty_runs:
                checks["font_size_pt"] = _check("font_size_pt", expected_size, None)
            else:
                actual_sizes = [
                    run.font.size.pt if run.font.size is not None else None
                    for run in nonempty_runs
                ]
                if any(size is None for size in actual_sizes):
                    status = "UNKNOWN"
                else:
                    status = (
                        "PASSED"
                        if all(
                            abs(size - expected_size) <= FONT_SIZE_TOLERANCE_PT
                            for size in actual_sizes
                        )
                        else "FAILED"
                    )
                checks["font_size_pt"] = {
                    "status": status,
                    "expected": expected_size,
                    "actual": actual_sizes,
                }

        role = mapping.get("template_role")
        role_evidence = roles.get(role, {})
        paragraph_rules = role_evidence.get("paragraph_rules", {})
        run_rules = role_evidence.get("run_rules", {})

        aggregated_checks = _aggregated_paragraph_checks(
            paragraph,
            paragraph_rules,
            aggregated_evidence,
        )
        aggregated_run_checks = _aggregated_run_checks(
            paragraph,
            run_rules,
            aggregated_evidence,
        )

        results.append({
            "paragraph_index": index,
            "template_role": role,
            "checks": checks,
            "aggregated_checks": aggregated_checks,
            "aggregated_run_checks": aggregated_run_checks,
        })

    return results

def _summarise(checks):
    counts = {
        "PASSED": 0,
        "FAILED": 0,
        "UNKNOWN": 0,
        "NOT_IMPLEMENTED": 0,
    }

    def visit(value):
        if isinstance(value, dict):
            status = value.get("status")
            if status in counts:
                counts[status] += 1
            for key, item in value.items():
                if key != "status":
                    visit(item)
        elif isinstance(value, list):
            for item in value:
                visit(item)

    visit(checks)

    evaluated = sum(counts.values())

    if counts["FAILED"]:
        status = "FAILED"
    elif evaluated == 0:
        status = "UNKNOWN"
    elif counts["NOT_IMPLEMENTED"] or counts["UNKNOWN"]:
        status = "PARTIAL"
    else:
        status = "PASSED"

    return {
        "status": status,
        "counts": counts,
    }


def validate_formatting_compliance(
    formatted_path,
    template_profile,
    mapping_result=None,
    aggregated_formatting_evidence=None,
):
    """Inspect the saved DOCX and compare measurable properties."""

    document = Document(str(formatted_path))
    page_profile = template_profile.get("page", {})
    template_sections = page_profile.get("sections", [])

    section_results = _section_checks(document, template_sections)

    paragraph_results = (
        _paragraph_checks(
            document,
            mapping_result,
            aggregated_formatting_evidence,
        )
        if isinstance(mapping_result, dict)
        else []
    )

    checks = {
        "sections": section_results,
        "paragraphs": paragraph_results,
    }

    summary = _summarise(checks)

    return {
        "status": summary["status"],
        "summary": summary,
        "checks": checks,
        "scope": [
            "Page width and height",
            "Page margins",
            "Column count",
            "Mapped paragraph alignment",
            "Mapped paragraph font name",
            "Mapped paragraph font size",
            "Consistent mapped run font and emphasis properties",
        ],
        "limitations": [
            "Column spacing is not applied by the current formatter.",
            "Rendered visual equivalence is not validated by DOCX structure checks.",
            "Inherited font formatting may be reported as UNKNOWN when no direct value exists.",
            "Tables, figures, headers, footers, numbering and equation styling "
            "are outside this validator's initial scope.",
        ],
    }
