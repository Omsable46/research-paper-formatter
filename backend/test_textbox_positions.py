
from pathlib import Path
from docx import Document
from docx.text.paragraph import Paragraph

source = Path("../storage/outputs/textbox_compact_test.docx")
doc = Document(str(source))
body = doc._element.body

print("\n========== TEXT BOX POSITION ANALYSIS ==========")

for position, element in enumerate(body.iterchildren()):

    has_textbox = any(
        node.tag == (
            "{http://schemas.openxmlformats.org/wordprocessingml/"
            "2006/main}txbxContent"
        )
        for node in element.iter()
    )

    if not has_textbox:
        continue

    print("\nTEXT BOX BODY POSITION:", position)

    for offset in range(-3, 5):
        target = position + offset

        if target < 0 or target >= len(list(body.iterchildren())):
            continue

        current = list(body.iterchildren())[target]

        if current.tag.endswith("}p"):
            paragraph = Paragraph(current, doc)
            print(
                f"Body position {target}:",
                repr(paragraph.text[:250])
            )
        elif current.tag.endswith("}tbl"):
            print(f"Body position {target}: [TABLE]")
        else:
            print(
                f"Body position {target}:",
                current.tag.split("}")[-1]
            )

print("\n========== FIGURE 3 CAPTION SEARCH ==========")

for position, element in enumerate(body.iterchildren()):
    if not element.tag.endswith("}p"):
        continue

    paragraph = Paragraph(element, doc)
    text = paragraph.text.strip()

    if "Fig 3" in text or "Pseudo Code" in text:
        print("Caption body position:", position)
        print("Caption text:", text)

print("\n========== END ANALYSIS ==========")
