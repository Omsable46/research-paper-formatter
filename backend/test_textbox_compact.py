
from pathlib import Path

from docx import Document
from docx.text.paragraph import Paragraph
from docx.shared import Pt

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

source = Path("../storage/outputs/adaptive_figure_layout_test.docx")
output = Path("../storage/outputs/textbox_compact_test.docx")

doc = Document(str(source))
body = doc._element.body

modified_paragraphs = 0
modified_runs = 0

for element in body.iterchildren():

    text_boxes = [
        node for node in element.iter()
        if node.tag == W + "txbxContent"
    ]

    for textbox in text_boxes:

        for paragraph_element in textbox.iter():
            if paragraph_element.tag != W + "p":
                continue

            paragraph = Paragraph(paragraph_element, doc)

            if not paragraph.text.strip():
                continue

            # Compact paragraph spacing.
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = 1.0

            # Reduce font size without changing text.
            for run in paragraph.runs:
                run.font.size = Pt(8)
                modified_runs += 1

            modified_paragraphs += 1

doc.save(str(output))

print("Saved:", output)
print("Modified paragraphs:", modified_paragraphs)
print("Modified runs:", modified_runs)
print("Original document was not changed.")
