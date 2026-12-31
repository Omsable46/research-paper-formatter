
"""Analysis-only planner for document column-layout transitions."""

def merge_layout_regions(regions):
    """Merge overlapping or adjacent regions while preserving final-object metadata."""
    normalized = []

    for region in regions:
        start = region.get("start")
        end = region.get("end")

        if not isinstance(start, int) or not isinstance(end, int):
            raise ValueError("Region start and end must be integers.")

        if start < 0 or end < start:
            raise ValueError(f"Invalid layout region: {region}")

        source = region.get("source", "unknown")
        normalized.append({
            **region,
            "start": start,
            "end": end,
            "sources": [source],
            "contains_table": source == "table",
            "contains_figure": source == "figure",
            "final_object_type": source,
            "final_object_position": end,
        })

    normalized.sort(key=lambda item: (item["start"], item["end"]))
    merged = []

    for region in normalized:
        if not merged or region["start"] > merged[-1]["end"] + 1:
            merged.append(region)
            continue

        current = merged[-1]
        current["end"] = max(current["end"], region["end"])
        current["sources"].extend(region["sources"])
        current["contains_table"] |= region["contains_table"]
        current["contains_figure"] |= region["contains_figure"]

        if region["end"] >= current["final_object_position"]:
            current["final_object_type"] = region["final_object_type"]
            current["final_object_position"] = region["final_object_position"]

    return merged


def plan_layout_transitions(
    regions,
    normal_columns=2,
    document_end_position=None,
):
    """Build explicit column-transition anchors without modifying DOCX."""
    if normal_columns not in (1, 2, 3):
        raise ValueError("normal_columns must be 1, 2, or 3.")

    merged_regions = merge_layout_regions(regions)
    transitions = []

    if document_end_position is not None:
        if not isinstance(document_end_position, int) or document_end_position < 0:
            raise ValueError("document_end_position must be a non-negative integer.")

    for region in merged_regions:
        start = region["start"]
        end = region["end"]
        final_type = region["final_object_type"]

        transitions.append({
            "position": start,
            "boundary": "before",
            "columns": 1,
            "action": "enter_full_width",
            "sources": list(region["sources"]),
        })

        reaches_document_end = (
            document_end_position is not None
            and end >= document_end_position - 1
        )

        if reaches_document_end:
            continue

        requires_spacer = final_type == "table"

        transitions.append({
            "position": end,
            "boundary": "after",
            "columns": normal_columns,
            "action": "restore_normal_columns",
            "requires_spacer": requires_spacer,
            "spacer_after_position": end if requires_spacer else None,
            "anchor": "spacer_paragraph" if requires_spacer else "final_element",
            "final_object_type": final_type,
            "sources": list(region["sources"]),
        })

    transitions.sort(
        key=lambda item: (
            item["position"],
            0 if item["boundary"] == "before" else 1,
        )
    )

    return {
        "status": "analysis_only",
        "normal_columns": normal_columns,
        "input_region_count": len(regions),
        "merged_region_count": len(merged_regions),
        "transitions": transitions,
        "regions": merged_regions,
        "document_modified": False,
    }


def collect_layout_regions(
    document,
    table_reports,
    figure_mappings,
    image_reports,
):
    """Convert table and figure reports into unified layout regions."""
    body_elements = list(document._element.body.iterchildren())
    regions = []

    for report in table_reports:
        if report.get("action") != "full_width":
            continue

        table_element = report.get("element")
        caption_element = report.get("caption_element")

        if table_element not in body_elements or caption_element not in body_elements:
            continue

        table_position = body_elements.index(table_element)
        caption_position = body_elements.index(caption_element)

        if caption_position >= table_position:
            continue

        regions.append({
            "start": caption_position,
            "end": table_position,
            "source": "table",
            "caption": report.get("caption"),
        })

    image_offset = 0

    for mapping in figure_mappings:
        count = mapping.get("object_count", 1)

        if not isinstance(count, int) or count < 1:
            raise ValueError("Figure object_count must be a positive integer.")

        group_reports = image_reports[image_offset:image_offset + count]

        if len(group_reports) != count:
            raise ValueError("Figure mappings do not account for all image reports.")

        image_offset += count

        if not any(
            item.get("layout_recommendation") == "FULL_WIDTH"
            for item in group_reports
        ):
            continue

        figure_position = mapping.get("object_position")
        caption_position = mapping.get("caption_position")

        if not isinstance(figure_position, int) or not isinstance(caption_position, int):
            continue

        if not (
            0 <= figure_position < len(body_elements)
            and 0 <= caption_position < len(body_elements)
        ):
            continue

        if caption_position < figure_position:
            continue

        regions.append({
            "start": figure_position,
            "end": caption_position,
            "source": "figure",
            "caption": mapping.get("caption"),
        })

    if image_offset != len(image_reports):
        raise ValueError("Unmapped image reports remain after figure mapping.")

    return sorted(regions, key=lambda item: (item["start"], item["end"]))
