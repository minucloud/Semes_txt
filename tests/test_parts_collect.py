"""PDF를 실제 생성해 Part List 추출 및 Excel 보존을 검사한다."""
import tempfile
import unittest
from pathlib import Path

import pymupdf
from openpyxl import load_workbook

from parts_collect import EXCEL_COLUMNS, collect, save_excel, detect_table, make_part_list_reference, reference_rect
from coordio import save_coordinates, load_coordinates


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
            raw = collect([p, p / "a.pdf"], deduplicate=False)
            self.assertEqual(raw.files, 3)
            self.assertEqual(raw.successful_files, 1)
            self.assertEqual(len(raw.rows), 4)
            self.assertEqual(len(raw.issues), 2)
            result = collect([p], deduplicate=True)
            self.assertEqual(result.rows, expected)
            self.assertEqual(result.duplicates, 1)
            self.assertEqual(result.pdf_counts, {row: 1 for row in expected})
            self.assertEqual(raw.pdf_counts, result.pdf_counts)
            output = save_excel(result, p / "result.xlsx")
            with_workbook = load_workbook(output)
            try:
                sheet = with_workbook["PART_LIST"]
                self.assertEqual(tuple(c.value for c in sheet[1]), EXCEL_COLUMNS)
                self.assertEqual(list(sheet.values)[1:], [(*row, 1) for row in expected])
                self.assertEqual(sheet["D2"].data_type, "n")
                self.assertEqual(sheet["B2"].data_type, "s")
                self.assertEqual(sheet["B3"].data_type, "s")
                self.assertEqual(with_workbook["ERRORS"].max_row, 3)
            finally:
                with_workbook.close()

    def test_many_pdfs_and_distinct_file_count(self):
        with tempfile.TemporaryDirectory() as folder:
            p = Path(folder)
            common = ("WIRE", "00123", "ILSAN")
            other = ("WIRE", "00123", "OTHER")
            with pymupdf.open() as doc:
                for _ in range(2):
                    draw_table(doc.new_page(width=841.89, height=595.28),
                               [("1", *common, "1", ""), ("2", *common, "2", "")])
                data = doc.tobytes()
            for index in range(40):
                (p / f"{index:02}.pdf").write_bytes(data)
            with pymupdf.open() as doc:
                draw_table(doc.new_page(width=841.89, height=595.28),
                           [("1", *other, "1", "")])
                doc.save(p / "other.pdf")
            result = collect([p, p / "00.pdf"])
            self.assertEqual(result.files, 41)
            self.assertEqual(result.successful_files, 41)
            self.assertEqual(result.issues, [])
            self.assertEqual(result.rows, [common, other])
            self.assertEqual(result.pdf_counts, {common: 40, other: 1})
            self.assertEqual(result.duplicates, 159)
            output = save_excel(result, p / "count.xlsx")
            book = load_workbook(output)
            try:
                self.assertEqual(list(book["PART_LIST"].values),
                                 [EXCEL_COLUMNS, (*common, 40), (*other, 1)])
            finally:
                book.close()

    def test_reference_preview_and_persistence(self):
        with tempfile.TemporaryDirectory() as folder, pymupdf.open() as doc:
            path = Path(folder) / "coordinates.py"
            page = doc.new_page(width=841.89, height=595.28)
            draw_table(page, [("1", "WIRE", "00123", "ILSAN", "1", "")], dx=-100, dy=-75)
            header = pymupdf.Rect(331.04, 422.44, 708.21, 431.69)
            ref = make_part_list_reference(page, header, "representative.pdf")
            table, rows = detect_table(page, ref, allow_auto=False)
            self.assertEqual(rows, [("WIRE", "00123", "ILSAN")])
            self.assertEqual(len(table.row_rects), 1)
            snapped = make_part_list_reference(page, table.header_rect, "representative.pdf")
            save_coordinates({"part list": snapped}, str(path))
            saved = load_coordinates(str(path))["part list"]
            self.assertEqual(saved, snapped)
            page.set_rotation(90)
            _, again = detect_table(page, saved, allow_auto=False)
            self.assertEqual(again, rows)
            self.assertEqual(tuple(reference_rect(page, saved)), tuple(table.header_rect))


if __name__ == "__main__":
    unittest.main()
