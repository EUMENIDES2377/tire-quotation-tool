"""Create synthetic test workbooks. This module does not read customer files."""
from pathlib import Path
import sys
from PIL import Image, ImageDraw
from engine import excel

def main(folder):
    folder.mkdir(parents=True, exist_ok=True)
    with excel() as app:
        for version in (1, 2):
            image = folder / f"synthetic-{version}.png"
            canvas = Image.new("RGB", (90, 130), "#1d384d" if version == 1 else "#466842")
            draw = ImageDraw.Draw(canvas)
            for offset in range(10, 130, 16):
                draw.line((10, offset, 44, offset+6, 80, offset), fill="#dfe9f0", width=4)
            canvas.save(image)
            book = app.Workbooks.Add(-4167)
            try:
                sheet = book.Worksheets(1)
                sheet.Name = "Demo prices"
                sheet.Range("A1:H3").Value2 = (
                    ("Brand", "Size", "PR", "Pattern", "Weight", "FOB USD", "QTY/40'HQ", "Picture"),
                    ("DEMO", "299/77R23", 18, "TEST-A", 60.5, 90 + version, 200, None),
                    ("DEMO", "299/77R23", 18, "TEST-A", 66.2, 96 + version, 200, None),
                )
                sheet.Range("H2:H3").RowHeight = 80
                sheet.Columns("H").ColumnWidth = 18
                for row in (2, 3):
                    cell = sheet.Cells(row, 8)
                    picture = sheet.Shapes.AddPicture(str(image), False, True, cell.Left+10, cell.Top+4, 40, 68)
                    picture.Name = f"Test image {row}"
                    picture.Placement = 1
                book.SaveAs(str(folder / f"Demo prices V{version}.xlsx"), FileFormat=51)
            finally:
                book.Close(False)
        book = app.Workbooks.Add(-4167)
        try:
            sheet = book.Worksheets(1)
            sheet.Name = "Quotation"
            sheet.Range("A1").Value2 = "SYNTHETIC QUOTATION"
            sheet.Range("A2:H3").Value2 = (
                ("Brand", "Size", "PR", "Pattern", "Weight kg", "FOB USD", "QTY/40'HQ", "Tread Pattern"),
                ("DEMO", "299/77R23", 18, "TEST-A", 59.5, 80, 200, None),
            )
            sheet.Range("A2:H2").Interior.Color = 0x673A1F
            sheet.Range("A2:H2").Font.Color = 0xFFFFFF
            sheet.Columns("A:H").ColumnWidth = 16
            sheet.Rows(3).RowHeight = 78
            sheet.Range("E3:F3").NumberFormat = "0.00"
            sheet.PageSetup.PrintArea = "$A$1:$H$3"
            book.SaveAs(str(folder / "Demo quotation template.xlsx"), FileFormat=51)
        finally:
            book.Close(False)

if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("Usage: python demo.py NEW_OUTPUT_DIRECTORY")
    main(Path(sys.argv[1]).resolve())
