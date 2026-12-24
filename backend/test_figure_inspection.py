
from pathlib import Path
from docx import Document
from app.services.figure_manager import (
    inspect_figure_layout,
    inspect_images
)

INPUT_FILE = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

if not INPUT_FILE.exists():
    raise SystemExit("Manuscript not found.")

document = Document(INPUT_FILE)

print("\n========== PAGE LAYOUT ==========")

layouts = inspect_figure_layout(document, columns=2)

for layout in layouts:
    print(layout)

print("\n========== IMAGE INSPECTION ==========")

images = inspect_images(document, columns=2)

for item in images:
    print("\nImage:", item["image_number"])
    print("Name:", item["name"])
    print(
        "Current size:",
        item["display_width"],
        "x",
        item["display_height"],
        "inches"
    )
    print("Original pixels:", item["pixel_width"], "x", item["pixel_height"])
    print("Format:", item["format"])
    print("Needs resizing:", item["needs_resize"])
    print(
        "Recommended size:",
        item["recommended_width"],
        "x",
        item["recommended_height"],
        "inches"
    )
    print("Layout:", item["layout_recommendation"])
    print("Height warning:", item["height_warning"])

print("\nTotal images inspected:", len(images))


def inspect_images(document, columns=2, spacing_inches=0.2):
    """Inspect inline and floating images without modifying the document."""

    results = []

    for section_index, section in enumerate(document.sections, start=1):

        column_width = get_column_width(
            section,
            columns=columns,
            spacing_inches=spacing_inches
        )

        full_width = (
            section.page_width.inches
            - section.left_margin.inches
            - section.right_margin.inches
        )

        image_elements = (
            document.part.element.xpath(".//wp:inline")
            + document.part.element.xpath(".//wp:anchor")
        )

        for image_number, element in enumerate(image_elements, start=1):

            extent = element.find(
                "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"
            )

            if extent is None:
                continue

            width = int(extent.get("cx", 0)) / EMU_PER_INCH
            height = int(extent.get("cy", 0)) / EMU_PER_INCH

            recommended = calculate_image_size(
                width,
                height,
                column_width
            )

            results.append({
                "image_number": image_number,
                "section": section_index,
                "display_width": round(width, 3),
                "display_height": round(height, 3),
                "needs_resize": width > column_width,
                "recommended_width": recommended["width"],
                "recommended_height": recommended["height"],
                "full_width_limit": round(full_width, 3)
            })

    return results
