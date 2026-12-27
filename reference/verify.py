"""Check exported documents with independent readers."""
from datetime import datetime
from pathlib import Path
import sys

from docx import Document
from openpyxl import load_workbook
from pypdf import PdfReader

root = Path(sys.argv[1])
book = load_workbook(root / "book.xlsx")
assert book.sheetnames == ["Events", "Total"]
assert list(book.active.values)[1] == ("001", datetime(2025, 1, 1), True, 9.5)
assert book.active.freeze_panes == "A2"
assert book.active.auto_filter.ref == "A1:D2"
assert book["Total"]["A2"].value == "=Events!D2*2"
assert book["Total"]["A2"].number_format == "0.00"
assert load_workbook(root / "book.xlsx", data_only=True)["Total"]["A2"].value == 19
book.save(root / "resaved.xlsx")

sheet = load_workbook(root / "filled.xlsx").active
assert sheet["A3"].value == "R&D <one>"
assert sheet["C4"].value == 6000
assert sheet["C6"].value == "=SUM(C3:C4)"
assert "C1:C2" in sheet.merged_cells
groups = load_workbook(root / "groups.xlsx").active
assert groups["B3"].value == "R&D <one>"
assert groups["B7"].value == "Jack"
assert "A1:C1" in groups.merged_cells

doc = Document(root / "filled.docx")
assert doc.paragraphs[0].text == "A & B Readings Account Data"
assert doc.tables[0].cell(1, 4).text == "Smith has 12 points"
trips = Document(root / "trips.docx")
assert trips.tables[0].cell(1, 3).text == "Short way to the lake\nLong way to the forest"

def pages(name):
    pdf = PdfReader(root / (name + ".pdf"), strict=True)
    return [page.extract_text() for page in pdf.pages]

events, total = pages("book.xlsx")
assert "Events" in events and "001" in events and "2025-01-01" in events
assert "Total" in total and "19.00" in total
assert "Smith has 12 points" in pages("filled.docx")[0]
slide, = pages("font-color.pptx")
assert "text with RGB color" in slide and "40% lighter" in slide
wide = set("\n".join(pages("NotDuplicateSharedStrings_10x100.xlsx")).split())
for col in range(1, 11):
    for row in range(1, 101):
        assert f"Key{col}Value{row}" in wide, (col, row)
