import tempfile
import time
import unittest
from pathlib import Path

from openpyxl import Workbook

from hapxell_core import ValidationWorker, _build_left, _build_union, _same_cell_value


def make_base(path: Path, rows: list[tuple[object, object, object]]) -> None:
    book = Workbook()
    sheet = book.active
    sheet.append(["사번", "이름", "금액"])
    for row in rows:
        sheet.append(row)
    book.save(path)
    book.close()


class NumericFormatMatchingTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.folder = Path(self.temp.name)
        self.base = self.folder / "원본.xlsx"
        self.submitted = self.folder / "제출.csv"

    def tearDown(self):
        self.temp.cleanup()

    def write_submission(self, rows: list[tuple[str, str, str]]) -> None:
        lines = ["사번,이름,금액", *(f"{key},{name},{amount}" for key, name, amount in rows)]
        self.submitted.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")

    def validate(self, mode: str):
        return ValidationWorker(
            mode, self.base, [self.submitted], 1, ("사번",) if mode == "left" else None
        )._validate(time.perf_counter())

    def test_left_numeric_key_matches_with_warning_and_real_change_remains(self):
        make_base(self.base, [(1001, None, 5000), (1002, None, 6000)])
        self.write_submission([("1001.0", "홍길동", "8000")])
        result = self.validate("left")
        self.assertEqual(result.normal_paths, [self.submitted])
        self.assertFalse(result.error_paths)
        self.assertEqual(
            [issue.item for issue in result.issues],
            ["기준항목 표기 차이", "기준값 변경"],
        )
        frame, changes = _build_left(result, result.normal_paths)
        self.assertEqual(frame.iloc[0]["사번"], 1001)
        self.assertEqual(frame.iloc[0]["이름"], "홍길동")
        self.assertEqual(frame.iloc[0]["금액"], "8000")
        self.assertEqual(changes, 1)

    def test_equal_numeric_value_does_not_warn_or_replace_original_type(self):
        make_base(self.base, [(1001, None, 5000)])
        self.write_submission([("1001.0", "홍길동", "5000.0")])
        result = self.validate("left")
        self.assertEqual(result.normal_paths, [self.submitted])
        self.assertFalse(any(issue.item == "기준값 변경" for issue in result.issues))
        frame, changes = _build_left(result, result.normal_paths)
        self.assertEqual(frame.iloc[0]["금액"], 5000)
        self.assertIsInstance(frame.iloc[0]["금액"], int)
        self.assertEqual(changes, 0)
        self.assertTrue(_same_cell_value(5000, "5000.0"))
        self.assertFalse(_same_cell_value(5000, "5000.1"))

    def test_union_warns_about_notation_but_preserves_submitted_text(self):
        make_base(self.base, [(1001, "원본", 5000)])
        self.write_submission([("1001.0", "제출", "8000")])
        result = self.validate("union")
        self.assertEqual(result.normal_paths, [self.submitted])
        self.assertTrue(any(issue.item == "열의 숫자 표기 차이" for issue in result.issues))
        frame = _build_union(result, result.normal_paths)
        self.assertEqual(frame.iloc[1]["사번"], "1001.0")

    def test_numeric_matching_rejects_fraction_and_leading_zero(self):
        make_base(self.base, [(1001, None, None)])
        for key in ("1001.1", "01001.0"):
            with self.subTest(key=key):
                self.write_submission([(key, "제출", "")])
                result = self.validate("left")
                self.assertEqual(result.error_paths, [self.submitted])
                self.assertTrue(any(issue.item.startswith("원본파일에 없는 기준항목") for issue in result.issues))

    def test_text_version_keys_are_not_numericized(self):
        make_base(self.base, [("1.0", None, None)])
        self.write_submission([("1", "제출", "")])
        result = self.validate("left")
        self.assertEqual(result.error_paths, [self.submitted])

    def test_normalized_numeric_duplicates_are_errors(self):
        make_base(self.base, [(1001, None, None)])
        self.write_submission([("1001.0", "첫째", ""), ("1001.00", "둘째", "")])
        result = self.validate("left")
        self.assertEqual(result.error_paths, [self.submitted])
        self.assertTrue(any(issue.item == "파일 내부 중복 작성" for issue in result.issues))

    def test_equivalent_numeric_keys_in_base_are_rejected_as_ambiguous(self):
        make_base(self.base, [(1001, None, None), (1001.0, None, None)])
        self.write_submission([("1001.0", "제출", "")])
        result = self.validate("left")
        self.assertFalse(result.base_ok)
        self.assertTrue(any(issue.item == "중복 식별값" for issue in result.issues))


if __name__ == "__main__":
    unittest.main()
