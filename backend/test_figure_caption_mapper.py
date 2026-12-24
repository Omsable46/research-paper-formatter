
import json
from pathlib import Path
from docx import Document

from app.services.figure_caption_mapper import (
    map_figures_to_captions
)

INPUT_FILE = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

OUTPUT_FILE = Path(
    "../storage/outputs/figure_caption_mapping.json"
)

if not INPUT_FILE.exists():
    raise SystemExit("Manuscript not found.")

document = Document(INPUT_FILE)

report = map_figures_to_captions(
    document,
    search_distance=4
)

OUTPUT_FILE.parent.mkdir(
    parents=True,
    exist_ok=True
)

with open(OUTPUT_FILE, "w", encoding="utf-8") as file:
    json.dump(report, file, indent=4, ensure_ascii=False)

print("\n========== FIGURE-CAPTION MAPPING ==========")

print("Image paragraphs:", report["total_image_paragraphs"])
print("Total images:", report["total_images"])
print("Figure captions:", report["total_figure_captions"])
print("Matched:", report["matched"])
print("Unmatched:", report["unmatched"])

for item in report["mappings"]:

    print("\nImage paragraph:", item["image_paragraph"])
    print("Images in paragraph:", item["image_count"])
    print("Caption:", item["caption"])
    print("Caption paragraph:", item["caption_paragraph"])
    print("Distance:", item["paragraph_distance"])
    print("Status:", item["status"])

print("\nReport saved to:", OUTPUT_FILE)


print("\n========== UNMATCHED IMAGE CONTEXT ==========")

paragraphs = document.paragraphs

for item in report["mappings"]:

    if item["status"] != "CAPTION_NOT_FOUND":
        continue

    index = item["image_paragraph"]

    print(f"\n--- Around paragraph {index} ---")

    start = max(0, index - 4)
    end = min(len(paragraphs), index + 6)

    for i in range(start, end):
        paragraph = paragraphs[i]

        image_count = (
            len(paragraph._p.xpath(".//wp:inline"))
            + len(paragraph._p.xpath(".//wp:anchor"))
        )

        print(
            f"[{i}] Images={image_count} | "
            f"Text={paragraph.text[:250]}"
        )


print("\n========== DETAILED PARAGRAPH INSPECTION ==========")

for i in range(65, min(101, len(paragraphs))):

    paragraph = paragraphs[i]

    inline_count = len(paragraph._p.xpath(".//wp:inline"))
    floating_count = len(paragraph._p.xpath(".//wp:anchor"))

    print(f"\nParagraph: {i}")
    print("Text:", repr(paragraph.text[:500]))
    print("Inline images:", inline_count)
    print("Floating images:", floating_count)

    if paragraph._p.xpath(".//w:txbxContent"):
        print("Contains text box: YES")


print("\n========== FLOATING GRAPHIC INSPECTION ==========")

for index in [9, 70]:

    paragraph = paragraphs[index]

    print(f"\n--- Paragraph {index} ---")

    # Extract text stored inside drawing text boxes.
    text_boxes = paragraph._p.xpath(".//w:txbxContent")

    for box_number, text_box in enumerate(text_boxes, start=1):

        text_nodes = text_box.xpath(".//*[local-name()='t']")

        text = " ".join(
            node.text or ""
            for node in text_nodes
        )

        print(f"Text box {box_number}:", text)

    # Inspect drawing elements.
    drawings = (
        paragraph._p.xpath(".//wp:inline")
        + paragraph._p.xpath(".//wp:anchor")
    )

    for drawing_number, drawing in enumerate(drawings, start=1):

        properties = drawing.find(
            "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"
        )

        if properties is not None:
            print("Drawing name:", properties.get("name"))
            print("Drawing description:", properties.get("descr"))

        image_data = drawing.xpath(".//*[local-name()='blip']")

        print("Contains embedded image:", bool(image_data))
        print("Contains text box:", bool(
            drawing.xpath(".//w:txbxContent")
        ))
