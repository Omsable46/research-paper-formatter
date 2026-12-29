from docx import Document
from pathlib import Path

from docx.oxml.ns import qn


file_path = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

doc = Document(str(file_path))
body = doc._element.body

elements = list(body.iterchildren())

print("\n========== FIGURE 3 EMPTY PARAGRAPH SPACING ==========")

for position in range(70, 116):

    element = elements[position]

    if element.tag != qn("w:p"):
        continue

    text = "".join(
        node.text or ""
        for node in element.iter()
        if node.tag == qn("w:t")
    ).strip()

    if text:
        continue

    p_pr = element.find(qn("w:pPr"))

    if p_pr is None:
        print(position, "No paragraph formatting")
        continue

    spacing = p_pr.find(qn("w:spacing"))
    ind = p_pr.find(qn("w:ind"))
    page_break = p_pr.find(qn("w:pageBreakBefore"))
    sect = p_pr.find(qn("w:sectPr"))

    print(f"\nParagraph {position}")

    if spacing is not None:
        print("Before:", spacing.get(qn("w:before")))
        print("After:", spacing.get(qn("w:after")))
        print("Line:", spacing.get(qn("w:line")))
        print("Line rule:", spacing.get(qn("w:lineRule")))
    else:
        print("Spacing: inherited")

    print("Indentation:", ind.attrib if ind is not None else None)
    print("Page break before:", page_break is not None)
    print("Section break:", sect is not None)