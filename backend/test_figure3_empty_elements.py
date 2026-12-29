
from docx import Document

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"

source = "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"

doc = Document(source)
elements = list(doc._element.body.iterchildren())

print("\n========== EMPTY PARAGRAPH SAFETY CHECK ==========")

for position in range(71, 115):

    element = elements[position]

    if element.tag != W + "p":
        continue

    text = "".join(
        node.text or ""
        for node in element.iter()
        if node.tag == W + "t"
    ).strip()

    drawings = [
        node for node in element.iter()
        if node.tag in (WP + "anchor", WP + "inline")
    ]

    section_break = element.find(
        W + "pPr/" + W + "sectPr"
    )

    page_breaks = [
        node for node in element.iter()
        if node.tag == W + "br"
        and node.get(W + "type") == "page"
    ]

    bookmarks = [
        node for node in element.iter()
        if node.tag in (
            W + "bookmarkStart",
            W + "bookmarkEnd"
        )
    ]

    fields = [
        node for node in element.iter()
        if node.tag in (
            W + "fldChar",
            W + "instrText"
        )
    ]

    print(
        f"{position}: "
        f"text={bool(text)}, "
        f"drawings={len(drawings)}, "
        f"section_break={section_break is not None}, "
        f"page_breaks={len(page_breaks)}, "
        f"bookmarks={len(bookmarks)}, "
        f"fields={len(fields)}"
    )

print("\n========== CHECK COMPLETE ==========")
