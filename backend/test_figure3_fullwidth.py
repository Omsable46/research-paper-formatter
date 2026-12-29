
from pathlib import Path
from docx import Document

from app.services.adaptive_layout_manager import (
    add_section_boundary_after,
    set_section_columns,
)

WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"

source = Path(
    "../storage/outputs/textbox_compact_test.docx"
)

output = Path(
    "../storage/outputs/figure3_fullwidth_test.docx"
)

doc = Document(str(source))
body = doc._element.body

elements = list(body.iterchildren())

textbox_position = None
caption_position = None

# Locate the floating text box.
for index, element in enumerate(elements):

    if any(
        node.tag.endswith("}txbxContent")
        for node in element.iter()
    ):
        textbox_position = index
        break

# Locate its caption.
for index, element in enumerate(elements):

    text = "".join(
        node.text or ""
        for node in element.iter()
        if node.tag.endswith("}t")
    ).strip()

    if "Fig 3. Pseudo Code" in text:
        caption_position = index
        break

if textbox_position is None or caption_position is None:
    raise RuntimeError("Figure 3 or its caption was not found.")

if caption_position <= textbox_position:
    raise RuntimeError("Invalid Figure 3 element order.")

# The paragraph immediately before the text box.
preceding_element = elements[textbox_position - 1]

if not preceding_element.tag.endswith("}p"):
    raise RuntimeError("No preceding paragraph for section boundary.")

# The caption paragraph.
caption_element = elements[caption_position]

if not caption_element.tag.endswith("}p"):
    raise RuntimeError("Figure 3 caption is not a paragraph.")

# Wrap Figure 3 in a one-column section.
from docx.text.paragraph import Paragraph

preceding_paragraph = Paragraph(preceding_element, doc)
caption_paragraph = Paragraph(caption_element, doc)

# Start one-column section before the text box.
add_section_boundary_after(
    doc,
    preceding_paragraph,
    columns=1,
)

# Restore two columns after the caption.
add_section_boundary_after(
    doc,
    caption_paragraph,
    columns=2,
)

# Ensure the final document section remains two-column.
set_section_columns(body.sectPr, 2)

# Center the floating text box within its one-column section.
updated = 0

for element in body.iterchildren():

    has_textbox = any(
        node.tag.endswith("}txbxContent")
        for node in element.iter()
    )

    if not has_textbox:
        continue

    for anchor in element.iter(WP + "anchor"):

        position_h = anchor.find(WP + "positionH")

        if position_h is None:
            continue

        position_h.set("relativeFrom", "column")

        for child in list(position_h):
            position_h.remove(child)

        align = __import__("docx.oxml", fromlist=["OxmlElement"]).OxmlElement(
            "wp:align"
        )

        align.text = "center"
        position_h.append(align)

        updated += 1

doc.save(str(output))

print("Figure 3 body position:", textbox_position)
print("Caption body position:", caption_position)
print("Text boxes repositioned:", updated)
print("Saved:", output)
print("Temporary one-column section created.")
print("Two-column layout restored after caption.")
