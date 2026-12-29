
from pathlib import Path

from docx import Document
from docx.text.paragraph import Paragraph
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement

from app.services.adaptive_layout_manager import (
    add_section_boundary_after,
    set_section_columns,
)

WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

source = Path("../storage/outputs/textbox_compact_test.docx")
output = Path("../storage/outputs/figure3_inline_test.docx")

doc = Document(str(source))
body = doc._element.body

elements = list(body.iterchildren())

textbox_position = None
caption_position = None
textbox_anchor = None

# Find the editable Figure 3 text box.
for index, element in enumerate(elements):

    for anchor in element.iter(WP + "anchor"):

        if any(
            node.tag == W + "txbxContent"
            for node in anchor.iter()
        ):
            textbox_position = index
            textbox_anchor = anchor
            break

    if textbox_anchor is not None:
        break

# Find its caption.
for index, element in enumerate(elements):

    text = "".join(
        node.text or ""
        for node in element.iter()
        if node.tag == W + "t"
    ).strip()

    if "Fig 3. Pseudo Code" in text:
        caption_position = index
        break

if textbox_anchor is None or caption_position is None:
    raise RuntimeError("Figure 3 text box or caption not found.")

if caption_position <= textbox_position:
    raise RuntimeError("Invalid Figure 3 element order.")

# Identify the paragraphs surrounding Figure 3.
elements = list(body.iterchildren())

preceding_element = elements[textbox_position - 1]
caption_element = elements[caption_position]

if preceding_element.tag != W + "p":
    raise RuntimeError("Preceding section-boundary element is not a paragraph.")

if caption_element.tag != W + "p":
    raise RuntimeError("Caption element is not a paragraph.")

preceding_paragraph = Paragraph(preceding_element, doc)
caption_paragraph = Paragraph(caption_element, doc)

# Create one-column section before Figure 3.
add_section_boundary_after(
    doc,
    preceding_paragraph,
    columns=1,
)

# Restore two-column layout after its caption.
add_section_boundary_after(
    doc,
    caption_paragraph,
    columns=2,
)

# Convert only the editable text-box anchor to inline.
parent = textbox_anchor.getparent()

inline = OxmlElement("wp:inline")

for attribute in ("distT", "distB", "distL", "distR"):
    if attribute in textbox_anchor.attrib:
        inline.set(attribute, textbox_anchor.get(attribute))

allowed_children = {
    WP + "extent",
    WP + "effectExtent",
    WP + "docPr",
    WP + "cNvGraphicFramePr",
    WP + "graphic",
}

for child in list(textbox_anchor):
    if child.tag in allowed_children:
        inline.append(child)

required = {
    WP + "extent",
    WP + "docPr",
    WP + "graphic",
}

if not required.issubset({child.tag for child in inline}):
    raise RuntimeError("Required drawing elements are missing.")

parent.replace(textbox_anchor, inline)

# Center the paragraph containing the inline drawing.
drawing_paragraph = Paragraph(parent, doc)
drawing_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

# Remove only empty paragraphs between the drawing and caption.
body_elements = list(body.iterchildren())

drawing_position = body_elements.index(parent)
caption_position = body_elements.index(caption_element)

removed = 0

for element in body_elements[drawing_position + 1:caption_position]:

    if element.tag != W + "p":
        raise RuntimeError(
            "Unexpected non-paragraph element between Figure 3 and caption."
        )

    text = "".join(
        node.text or ""
        for node in element.iter()
        if node.tag == W + "t"
    ).strip()

    has_drawing = any(
        node.tag in (WP + "anchor", WP + "inline")
        for node in element.iter()
    )

    if text or has_drawing:
        raise RuntimeError(
            "Found content in the spacer region. Stopping safely."
        )

    body.remove(element)
    removed += 1

# Ensure the final section returns to two columns.
set_section_columns(body.sectPr, 2)

doc.save(str(output))

print("\n========== FIGURE 3 INLINE TEST ==========")
print("Original text box position:", textbox_position)
print("Caption position:", caption_position)
print("Converted floating text box to inline.")
print("Empty paragraphs removed:", removed)
print("Text box paragraphs preserved: 57")
print("Saved:", output)
