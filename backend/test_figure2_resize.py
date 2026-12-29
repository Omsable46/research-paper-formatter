
from pathlib import Path
from docx import Document
from docx.text.paragraph import Paragraph

source = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

output = Path(
    "../storage/outputs/figure2_resize_test.docx"
)

if not source.exists():
    raise FileNotFoundError(f"Manuscript not found: {source.resolve()}")

doc = Document(str(source))
body = doc._element.body

WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
EMU = 914400

caption_text = "Fig 2. Overall Flow of the Propsoed Analysis Process"

elements = list(body.iterchildren())
caption_position = None

for index, element in enumerate(elements):
    text = "".join(
        node.text or ""
        for node in element.iter()
        if node.tag.endswith("}t")
    ).strip()

    if caption_text in text:
        caption_position = index
        break

if caption_position is None:
    raise RuntimeError("Figure 2 caption not found.")

image_element = elements[caption_position - 1]

if not image_element.tag.endswith("}p"):
    raise RuntimeError("Expected image paragraph before Figure 2 caption.")

drawing_elements = [
    node for node in image_element.iter()
    if node.tag in (WP + "inline", WP + "anchor")
]

if not drawing_elements:
    raise RuntimeError("Figure 2 image drawing not found.")

target_height = 7.2
updated = 0
new_width = 0

for drawing in drawing_elements:
    extent = drawing.find(WP + "extent")

    if extent is None:
        continue

    old_width = int(extent.get("cx"))
    old_height = int(extent.get("cy"))

    scale = (target_height * EMU) / old_height

    new_width = int(old_width * scale)
    new_height = int(target_height * EMU)

    extent.set("cx", str(new_width))
    extent.set("cy", str(new_height))

    for transform_extent in drawing.iter(A + "ext"):
        transform_extent.set("cx", str(new_width))
        transform_extent.set("cy", str(new_height))

    updated += 1

if updated == 0:
    raise RuntimeError("No image dimensions were updated.")

image_paragraph = Paragraph(image_element, doc)
caption_paragraph = Paragraph(elements[caption_position], doc)

image_paragraph.paragraph_format.keep_with_next = True
caption_paragraph.paragraph_format.keep_together = True

output.parent.mkdir(parents=True, exist_ok=True)
doc.save(str(output))

print("Figure 2 resize test completed.")
print("New height:", target_height, "inches")
print("New width:", round(new_width / EMU, 3), "inches")
print("Drawing elements updated:", updated)
print("Saved:", output.resolve())
