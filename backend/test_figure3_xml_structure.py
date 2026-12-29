
from pathlib import Path
from docx import Document
from lxml import etree

source = Path("../storage/outputs/textbox_compact_test.docx")
doc = Document(str(source))

WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"

for element in doc._element.body.iterchildren():

    for anchor in element.iter(WP + "anchor"):

        if not any(
            node.tag.endswith("}txbxContent")
            for node in anchor.iter()
        ):
            continue

        print("\n========== FLOATING DRAWING XML ==========")

        for index, child in enumerate(anchor):

            print(
                f"\nChild {index}:",
                child.tag.split("}")[-1]
            )

            print(
                etree.tostring(
                    child,
                    encoding="unicode",
                    pretty_print=True
                )[:1500]
            )

        print("\n========== END XML ==========")
        break
PY
