from docx import Document
from pathlib import Path
from lxml import etree


input_file = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

output_file = Path(
    "../storage/outputs/figure3_position_test.docx"
)

doc = Document(str(input_file))
body = doc._element.body

WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"

updated = 0

for element in body.iterchildren():

    text_boxes = [
        node for node in element.iter()
        if node.tag.endswith("}txbxContent")
    ]

    if not text_boxes:
        continue

    for anchor in element.iter(WP + "anchor"):

        position_h = anchor.find(WP + "positionH")

        if position_h is None:
            continue

        position_h.set("relativeFrom", "page")

        for child in list(position_h):
            position_h.remove(child)

        align = etree.SubElement(
            position_h,
            WP + "align"
        )

        align.text = "center"

        updated += 1

doc.save(str(output_file))

print("Updated floating text boxes:", updated)
print("Saved:", output_file)