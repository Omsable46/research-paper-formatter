
from docx import Document
from lxml import etree

source = "../storage/outputs/textbox_compact_test.docx"
doc = Document(source)

WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
W14 = "{http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
WPS = "{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}"

for element in doc._element.body.iterchildren():

    for anchor in element.iter(WP + "anchor"):

        if not any(
            node.tag.endswith("}txbxContent")
            for node in anchor.iter()
        ):
            continue

        print("\n========== FIGURE 3 SHAPE PROPERTIES ==========")

        for node in anchor.iter():

            if node.tag in (
                WP + "extent",
                A + "ext",
                W14 + "sizeRelH",
                W14 + "sizeRelV",
            ):
                print(
                    etree.tostring(
                        node,
                        encoding="unicode",
                        pretty_print=True
                    )
                )

            if node.tag == WPS + "spPr":
                print("\nSHAPE PROPERTIES:")
                print(
                    etree.tostring(
                        node,
                        encoding="unicode",
                        pretty_print=True
                    )[:4000]
                )

        print("\n========== END ==========")
        break
PY
