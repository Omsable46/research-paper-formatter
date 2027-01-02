
"""Coordinate table and figure layout transitions in one DOCX pass."""
from docx.oxml.ns import qn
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

def _get_original_columns_at_position(
    original_elements,
    position,
    final_section_properties,
):
    """
    Return the column count governing an original body position.

    A paragraph-level sectPr ends the section containing that
    paragraph. Therefore, the first original section boundary at
    or after the requested position determines its column count.
    """
    for element in original_elements[position:]:
        if not element.tag.endswith("}p"):
            continue

        paragraph_properties = element.pPr

        if paragraph_properties is None:
            continue

        section_properties = paragraph_properties.find(qn("w:sectPr"))

        if section_properties is None:
            continue

        columns = section_properties.find(qn("w:cols"))

        if columns is None:
            return 1

        return int(columns.get(qn("w:num"), "1"))

    columns = final_section_properties.find(qn("w:cols"))

    if columns is None:
        return 1

    return int(columns.get(qn("w:num"), "1"))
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

    has_original_section_boundaries = any(
        element.tag.endswith("}p")
        and element.pPr is not None
        and element.pPr.find(qn("w:sectPr")) is not None
        for element in original_elements
    )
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

        previous_position = original_elements.index(previous_element)

        if not final_element.tag.endswith("}p") and not final_element.tag.endswith("}tbl"):
            skipped.append({
                "region": region,
                "reason": "Unsupported final layout element",
            })
            continue

        try:
            # Preserve an existing publisher section boundary.
            # Its column count describes the section ending at this paragraph.
            previous_paragraph = Paragraph(previous_element, document)

            previous_pPr = previous_paragraph._p.pPr
            existing_boundary = (
                previous_pPr.find(qn("w:sectPr"))
                if previous_pPr is not None
                else None
            )

            if existing_boundary is None:
                if has_original_section_boundaries:
                    preceding_columns = _get_original_columns_at_position(
                        original_elements=original_elements,
                        position=previous_position,
                        final_section_properties=body.sectPr,
                    )
                else:
                    preceding_columns = normal_columns

                add_section_boundary_after(
                    document,
                    previous_paragraph,
                    columns=preceding_columns,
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

    # Preserve existing publisher section layouts.
    # Use the original boundary state captured before modifications.
    # Documents without original paragraph-level boundaries retain
    # the requested normal column count.
    if not has_original_section_boundaries:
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

