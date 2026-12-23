"""PDF를 실제 생성해 Part List 추출 및 Excel 보존을 검사한다."""
import tempfile
import unittest
from pathlib import Path

import pymupdf
from openpyxl import load_workbook

from parts_collect import COLUMNS, collect, save_excel


def draw_table(page, rows, dx=0, dy=0):
    xs = [x + dx for x in (431.04, 451, 501, 661, 711, 741, 808.21)]
    ys = [506.69 + dy - 9.25 * k for k in range(len(rows) + 2)]
    for x in xs:
        page.draw_line((x, ys[-1]), (x, ys[0]), width=0.5)
    for y in ys:
        page.draw_line((xs[0], y), (xs[-1], y), width=0.5)
    for index, row in enumerate([("No.", "Type", "Specification", "Maker", "Q'ty", "Remark"), *rows]):
        for col, value in enumerate(row):
            if value:
                page.insert_text((xs[col] + 1.5, ys[index] - 2.2), value, fontsize=5.5)


class CollectorTest(unittest.TestCase):
    def test_pdf_batch_and_excel(self):
        with tempfile.TemporaryDirectory() as folder:
            p = Path(folder)
            with pymupdf.open() as doc:
                draw_table(doc.new_page(width=841.89, height=595.28),
                           [("1", "WIRE", "00123", "ILSAN", "2", ""),
                            ("2", "PIN", "=1+1", "TE", "1", "")])
                draw_table(doc.new_page(width=841.89, height=595.28),
                           [("1", "WIRE", "00123", "ILSAN", "1", ""),
                            ("2", "HOOD", "ABC-123", "HARTING", "1", "")],
                           dx=-340, dy=-155)
                doc.save(p / "a.pdf")
            with pymupdf.open() as doc:
                doc.new_page()
                doc.save(p / "blank.PDF")
            (p / "broken.pdf").write_bytes(b"not a PDF")
            expected = [("WIRE", "00123", "ILSAN"), ("PIN", "=1+1", "TE"),
                        ("HOOD", "ABC-123", "HARTING")]
            raw = collect([p, p / "a.pdf"])
            self.assertEqual(raw.files, 3)
            self.assertEqual(raw.successful_files, 1)
            self.assertEqual(len(raw.rows), 4)
            self.assertEqual(len(raw.issues), 2)
            result = collect([p], deduplicate=True)
            self.assertEqual(result.rows, expected)
            self.assertEqual(result.duplicates, 1)
            output = save_excel(result, p / "result.xlsx")
            with_workbook = load_workbook(output)
            try:
                sheet = with_workbook["PART_LIST"]
                self.assertEqual(tuple(c.value for c in sheet[1]), COLUMNS)
                self.assertEqual(list(sheet.values)[1:], expected)
                self.assertEqual(sheet["B2"].data_type, "s")
                self.assertEqual(sheet["B3"].data_type, "s")
                self.assertEqual(with_workbook["ERRORS"].max_row, 3)
            finally:
                with_workbook.close()


if __name__ == "__main__":
    unittest.main()
