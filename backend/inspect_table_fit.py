
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn

source = Path(
    "../storage/uploads/563fc7ebb997401393fac1143c5b489b.docx"
)

doc = Document(str(source))

column_width = 3.034

print("\n========== TABLE FIT ANALYSIS ==========")

for index, table in enumerate(doc.tables, start=1):

    grid = table._tbl.tblGrid
    grid_columns = grid.findall(qn("w:gridCol"))

    widths = [
        int(col.get(qn("w:w"), "0")) / 1440
        for col in grid_columns
    ]

    print(f"\nTABLE {index}")
    print("Rows:", len(table.rows))
    print("Columns:", len(grid_columns))
    print("Original width:", round(sum(widths), 3), "inches")
    print("Column widths:", [round(w, 3) for w in widths])

    total_chars = 0
    longest_cell = 0

    for row in table.rows:
        for cell in row.cells:
            text = " ".join(cell.text.split())
            total_chars += len(text)
            longest_cell = max(longest_cell, len(text))

    print("Total text characters:", total_chars)
    print("Longest cell:", longest_cell, "characters")

    scale = column_width / sum(widths) if sum(widths) else 0

    print("Required scale:", round(scale * 100, 1), "%")

    if scale >= 0.85:
        print("Recommendation: SINGLE COLUMN CANDIDATE")
    elif scale >= 0.65:
        print("Recommendation: TEST COMPRESSION")
    else:
        print("Recommendation: FULL WIDTH LIKELY")

print("\n========== ANALYSIS COMPLETE ==========")
