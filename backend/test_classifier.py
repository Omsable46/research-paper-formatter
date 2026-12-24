
from pathlib import Path
from docx import Document

from app.services.document_classifier import classify_document

UPLOAD_DIR = Path("../storage/uploads")

files = list(UPLOAD_DIR.glob("*.docx"))

if not files:
    print("No DOCX files found in storage/uploads.")
    raise SystemExit(1)

for file_path in files:
    print(f"\n{'=' * 70}")
    print(f"FILE: {file_path.name}")
    print("=" * 70)

    try:
        document = Document(file_path)
        results = classify_document(document)

        for item in results:
            print(
                f"{item['index']:>3} | "
                f"{item['role']:<24} | "
                f"{item['text'][:90]}"
            )

        print(f"\nTotal classified paragraphs: {len(results)}")

    except Exception as error:
        print(f"Could not analyse file: {error}")
