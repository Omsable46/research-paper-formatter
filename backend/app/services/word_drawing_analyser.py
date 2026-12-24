
def analyse_word_drawings(document):
    """
    Detect editable Word drawings, text boxes,
    embedded images and decorative shapes.
    """

    results = []

    paragraphs = document.paragraphs

    for paragraph_index, paragraph in enumerate(paragraphs):

        drawings = (
            paragraph._p.xpath(".//wp:inline")
            + paragraph._p.xpath(".//wp:anchor")
        )

        for drawing_index, drawing in enumerate(drawings, start=1):

            properties = drawing.find(
                "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"
            )

            name = (
                properties.get("name", "Unnamed drawing")
                if properties is not None
                else "Unnamed drawing"
            )

            description = (
                properties.get("descr")
                if properties is not None
                else None
            )

            # Detect embedded images.
            image_elements = drawing.xpath(
                ".//*[local-name()='blip']"
            )

            # Detect editable text boxes.
            text_boxes = drawing.xpath(
                ".//*[local-name()='txbxContent']"
            )

            extracted_text = []

            for text_box in text_boxes:

                text_nodes = text_box.xpath(
                    ".//*[local-name()='t']"
                )

                text = " ".join(
                    node.text or ""
                    for node in text_nodes
                ).strip()

                if text:
                    extracted_text.append(text)

            # Classify the drawing.
            if image_elements:
                object_type = "EMBEDDED_IMAGE"

            elif text_boxes:
                object_type = "EDITABLE_TEXTBOX_DRAWING"

            else:
                object_type = "DECORATIVE_SHAPE"

            results.append({
                "paragraph_index": paragraph_index,
                "drawing_index": drawing_index,
                "name": name,
                "description": description,
                "object_type": object_type,
                "embedded_image_count": len(image_elements),
                "text_box_count": len(text_boxes),
                "text_box_content": extracted_text
            })

    return {
        "total_drawings": len(results),
        "embedded_images": sum(
            item["object_type"] == "EMBEDDED_IMAGE"
            for item in results
        ),
        "editable_drawings": sum(
            item["object_type"] == "EDITABLE_TEXTBOX_DRAWING"
            for item in results
        ),
        "decorative_shapes": sum(
            item["object_type"] == "DECORATIVE_SHAPE"
            for item in results
        ),
        "drawings": results
    }
