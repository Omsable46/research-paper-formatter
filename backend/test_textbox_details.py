
from docx import Document
from pathlib import Path

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
WPS = "{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

file_path = Path("../storage/outputs/adaptive_figure_layout_test.docx")
doc = Document(str(file_path))

body = doc._element.body

for position, element in enumerate(body.iterchildren()):

    text_boxes = [
        node for node in element.iter()
        if node.tag == W + "txbxContent"
    ]

    if not text_boxes:
        continue

    print("\nTEXT BOX BODY POSITION:", position)

    for drawing in element.iter():
        if drawing.tag not in (WP + "inline", WP + "anchor"):
            continue

        print("DRAWING TYPE:", drawing.tag.split("}")[-1])

        for extent in drawing.iter(WP + "extent"):
            print(
                "Outer dimensions:",
                round(int(extent.get("cx")) / 914400, 3),
                "x",
                round(int(extent.get("cy")) / 914400, 3),
                "inches"
            )

        for extent in drawing.iter(A + "ext"):
            print(
                "Shape dimensions:",
                round(int(extent.get("cx")) / 914400, 3),
                "x",
                round(int(extent.get("cy")) / 914400, 3),
                "inches"
            )

    for textbox in text_boxes:
        paragraphs = [
            node for node in textbox.iter()
            if node.tag == W + "p"
        ]

        print("Paragraph count:", len(paragraphs))

        for paragraph in paragraphs:
            texts = [
                node.text or ""
                for node in paragraph.iter()
                if node.tag == W + "t"
            ]

            text = "".join(texts).strip()

            if not text:
                continue

            sizes = []
            for run in paragraph.iter(W + "r"):
                for size in run.iter(W + "sz"):
                    sizes.append(int(size.get(W + "val")) / 2)

            print(
                "Font sizes:",
                sorted(set(sizes)),
                "|",
                text[:100]
            )
