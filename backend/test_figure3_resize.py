from docx import Document
from pathlib import Path

input_file = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

output_file = Path(
    "../storage/outputs/figure3_resize_test.docx"
)

doc = Document(str(input_file))
body = doc._element.body

WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

EMU_PER_INCH = 914400

target_height = 8.0
original_width = 6.2
original_height = 8.9

scale = target_height / original_height
target_width = original_width * scale

updated = 0

for element in body.iterchildren():

    has_textbox = any(
        node.tag.endswith("}txbxContent")
        for node in element.iter()
    )

    if not has_textbox:
        continue

    for anchor in element.iter(WP + "anchor"):

        # Update the outer drawing dimensions.
        extent = anchor.find(WP + "extent")

        if extent is not None:
            extent.set(
                "cx",
                str(int(target_width * EMU_PER_INCH))
            )
            extent.set(
                "cy",
                str(int(target_height * EMU_PER_INCH))
            )

        # Update the internal text-box shape dimensions.
        for shape_extent in anchor.iter(A + "ext"):

            shape_extent.set(
                "cx",
                str(int(target_width * EMU_PER_INCH))
            )
            shape_extent.set(
                "cy",
                str(int(target_height * EMU_PER_INCH))
            )

        updated += 1

doc.save(str(output_file))

print("Updated text boxes:", updated)
print("New width:", round(target_width, 2), "inches")
print("New height:", target_height, "inches")
print("Saved:", output_file)