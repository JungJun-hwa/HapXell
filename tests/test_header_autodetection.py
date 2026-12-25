import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from hapxell_core import inspect_base


def make_book(path: Path, rows: list[list[object]]) -> None:
    book = Workbook()
    sheet = book.active
    for row in rows:
        sheet.append(row)
    book.save(path)
    book.close()


class HeaderAutodetectionTests(unittest.TestCase):
    def test_two_cell_title_does_not_replace_full_header(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "title.xlsx"
            make_book(path, [
                ["작성부서:", "영업1팀"],
                ["사번", "이름", "부서", "금액", "비고"],
                [1001, "홍길동", "영업1팀", 50000, None],
            ])
            self.assertEqual(inspect_base(path, recommend_keys=False).detected_header_row, 2)
            self.assertEqual(inspect_base(path, recommend_keys=True).detected_header_row, 2)

    def test_one_blank_middle_header_beats_full_text_data_row(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "sparse_header.xlsx"
            make_book(path, [
                ["보고서"],
                ["사번", None, "상태"],
                ["A001", "홍길동", "정상"],
                ["A002", "김영희", "대기"],
            ])
            self.assertEqual(inspect_base(path, recommend_keys=False).detected_header_row, 2)
            self.assertEqual(inspect_base(path, recommend_keys=True).detected_header_row, 2)


if __name__ == "__main__":
    unittest.main()
