
from pathlib import Path
from docx import Document

WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"

source = Path("../storage/outputs/textbox_compact_test.docx")
doc = Document(str(source))

for element in doc._element.body.iterchildren():
    for anchor in element.iter():
        if anchor.tag != WP + "anchor":
            continue

        print("\n========== TEXT BOX ANCHOR ==========")
        print("Anchor attributes:")

        for key, value in anchor.attrib.items():
            print(key.split("}")[-1], "=", value)

        print("\nWrapping settings:")

        for child in anchor:
            if child.tag.startswith(WP):
                print(
                    child.tag.split("}")[-1],
                    child.attrib
                )

        print("\nPosition settings:")

        for child in anchor:
            if child.tag in (WP + "positionH", WP + "positionV"):
                print(child.tag.split("}")[-1])

                for item in child:
                    print(
                        " ",
                        item.tag.split("}")[-1],
                        item.text
                    )

        print("====================================")
