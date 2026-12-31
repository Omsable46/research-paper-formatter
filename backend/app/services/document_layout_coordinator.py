
"""Coordinate table and figure layout transitions in one DOCX pass."""

from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph

from app.services.document_layout_planner import (
    collect_layout_regions,
    plan_layout_transitions,
)
from app.services.adaptive_layout_manager import (
    add_section_boundary_after,
    set_section_columns,
)


def coordinate_document_layout(
    document,
    table_reports,
    figure_mappings,
    image_reports,
    normal_columns=2,
):
    """
    Apply unified full-width layout regions to a DOCX document.

    Existing table and figure analysis reports are reused. Layout
    boundaries are applied from the end of the document backwards.
    """

    body = document._element.body

    # Capture the original body elements before inserting anything.
    original_elements = list(body.iterchildren())

    regions = collect_layout_regions(
        document=document,
        table_reports=table_reports,
        figure_mappings=figure_mappings,
        image_reports=image_reports,
    )

    plan = plan_layout_transitions(
        regions=regions,
        normal_columns=normal_columns,
        document_end_position=len(original_elements),
    )

    applied = []
    skipped = []

    # Process regions backwards so earlier XML anchors remain stable.
    for region in reversed(plan["regions"]):
        start = region["start"]
        end = region["end"]

        if not (0 <= start <= end < len(original_elements)):
            skipped.append({
                "region": region,
                "reason": "Invalid original body positions",
            })
            continue

        start_element = original_elements[start]
        final_element = original_elements[end]

        previous_element = start_element.getprevious()

        if previous_element is None or not previous_element.tag.endswith("}p"):
            skipped.append({
                "region": region,
                "reason": "No preceding paragraph for section boundary",
            })
            continue

        if not final_element.tag.endswith("}p") and not final_element.tag.endswith("}tbl"):
            skipped.append({
                "region": region,
                "reason": "Unsupported final layout element",
            })
            continue

        try:
            # End the preceding normal-column section.
            previous_paragraph = Paragraph(previous_element, document)

            add_section_boundary_after(
                document,
                previous_paragraph,
                columns=normal_columns,
            )

            # A table needs a spacer paragraph after it so the next
            # section boundary can be represented safely.
            requires_spacer = (
                region.get("final_object_type") == "table"
            )

            if requires_spacer:
                spacer_element = OxmlElement("w:p")
                final_element.addnext(spacer_element)
                boundary_element = spacer_element
            else:
                boundary_element = final_element

            boundary_paragraph = Paragraph(
                boundary_element,
                document,
            )

            # End the full-width region.
            add_section_boundary_after(
                document,
                boundary_paragraph,
                columns=1,
            )

            applied.append({
                "start": start,
                "end": end,
                "sources": region.get("sources", []),
                "final_object_type": region.get("final_object_type"),
                "spacer_inserted": requires_spacer,
                "action": "full_width_region_applied",
            })

        except Exception as error:
            skipped.append({
                "region": region,
                "reason": str(error),
            })

    # Restore the document's final section to its normal column count.
    set_section_columns(body.sectPr, normal_columns)

    return {
        "status": "completed" if not skipped else "completed_with_warnings",
        "normal_columns": normal_columns,
        "regions_detected": len(plan["regions"]),
        "regions_applied": len(applied),
        "regions_skipped": len(skipped),
        "applied": list(reversed(applied)),
        "skipped": list(reversed(skipped)),
        "planner": plan,
    }

