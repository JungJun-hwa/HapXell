import csv
import os
import tempfile
import threading
import time
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from openpyxl import Workbook, load_workbook
from PySide6.QtCore import QSettings
from PySide6.QtWidgets import QApplication

import hapxell_main
import hapxell_core
from hapxell_core import (
    MergeWorker, ValidationWorker, _build_union, _write_frame_to_csv,
    _write_union_to_csv, load_sheet, result_path_for,
)


def make_book(path: Path, value: str) -> None:
    book = Workbook()
    sheet = book.active
    sheet["A1"] = "보고서"
    sheet["A2"] = "ID"
    sheet["A3"] = value
    book.save(path)
    book.close()


def make_csv(path: Path, value: str, encoding: str = "utf-8-sig") -> None:
    with path.open("w", encoding=encoding, newline="") as stream:
        writer = csv.writer(stream)
        writer.writerows([["보고서"], ["ID"], [value]])


class OutputFormatTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_utf16_bom_csv_and_excel_unicode_text_validate(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            base = root / "base.xlsx"
            submitted = root / "submitted.csv"
            book = Workbook()
            sheet = book.active
            sheet.append(["ID", "이름"])
            sheet.append(["001", "원본"])
            book.save(base)
            book.close()

            for encoding, delimiter, bom in (
                ("utf-16-le", ",", b"\xff\xfe"),
                ("utf-16-be", ",", b"\xfe\xff"),
                ("utf-16-le", "\t", b"\xff\xfe"),
            ):
                with self.subTest(encoding=encoding, delimiter=delimiter):
                    text = f"ID{delimiter}이름\r\n002{delimiter}제출\r\n"
                    submitted.write_bytes(bom + text.encode(encoding))
                    result = ValidationWorker(
                        "union", base, [submitted], 1, None, ".xlsx"
                    )._validate(time.perf_counter())
                    self.assertTrue(result.base_ok, result.issues)
                    self.assertEqual(result.normal_paths, [submitted], result.issues)
                    self.assertFalse(result.error_paths, result.issues)
                    self.assertEqual(result.sheets[str(submitted.resolve())].frame.iloc[0]["이름"], "제출")

    def test_extension_combo_follows_base_and_is_enabled_only_for_new_file(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            settings = QSettings(str(root / "settings.ini"), QSettings.Format.IniFormat)
            with patch.object(hapxell_main, "QSettings", return_value=settings), patch.object(
                hapxell_main.MainWindow, "_restore_settings", lambda self: None
            ), patch.object(hapxell_main.MainWindow, "_start_base_inspection"):
                window = hapxell_main.MainWindow()
                self.assertEqual(
                    [window.output_suffix_combo.itemText(i) for i in range(window.output_suffix_combo.count())],
                    [".xlsx", ".xls", ".xlsm", ".csv"],
                )
                self.assertFalse(window.output_suffix_combo.isEnabled())
                window.base_combo.addItem("base.xlsm", str(root / "base.xlsm"))
                self.assertEqual(window.output_suffix_combo.currentText(), ".xlsm")
                window.radio_new.setChecked(True)
                self.assertTrue(window.output_suffix_combo.isEnabled())
                window.output_suffix_combo.setCurrentText(".csv")
                self.assertEqual(window._selected_output_suffix(), ".csv")
                window.radio_original.setChecked(True)
                self.assertFalse(window.output_suffix_combo.isEnabled())
                self.assertEqual(window._selected_output_suffix(), ".xlsm")
                window.deleteLater()

    def test_validation_uses_selected_limit_and_csv_can_exceed_excel_limit(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            base, submitted = root / "base.xlsx", root / "submitted.xlsx"
            make_book(base, "base")
            make_book(submitted, "new")
            with patch.object(hapxell_core, "EXCEL_MAX_ROWS", 3), patch.object(
                hapxell_core, "XLS_MAX_ROWS", 3
            ):
                for suffix in (".xlsx", ".xls", ".xlsm"):
                    with self.subTest(suffix=suffix):
                        result = ValidationWorker(
                            "union", base, [submitted], 2, None, suffix
                        )._validate(time.perf_counter())
                        self.assertTrue(result.base_ok, result.issues)
                        self.assertTrue(result.output_error)
                result = ValidationWorker(
                    "union", base, [submitted], 2, None, ".csv"
                )._validate(time.perf_counter())
                self.assertTrue(result.base_ok, result.issues)
                self.assertFalse(result.output_error)
                output = result_path_for(base, ".csv")
                failures = []
                worker = MergeWorker(result, result.normal_paths, output)
                worker.failed.connect(failures.append)
                worker.run()
                self.assertEqual(failures, [])

            with output.open(encoding="utf-8-sig", newline="") as stream:
                rows = list(csv.reader(stream))
            self.assertEqual(rows, [
                ["보고서"], ["ID", "출처파일명"],
                ["base", "base.xlsx"], ["new", "submitted.xlsx"],
            ])

    def test_csv_base_and_submission_can_merge_to_csv_or_xlsx(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            base, submitted = root / "base.csv", root / "submitted.csv"
            make_csv(base, "한글,원본")
            make_csv(submitted, "새 행", encoding="cp949")
            original_bytes = base.read_bytes()
            for suffix in (".csv", ".xlsx"):
                with self.subTest(suffix=suffix):
                    result = ValidationWorker(
                        "union", base, [submitted], 2, None, suffix
                    )._validate(time.perf_counter())
                    self.assertTrue(result.base_ok, result.issues)
                    output = result_path_for(base, suffix)
                    failures = []
                    worker = MergeWorker(result, result.normal_paths, output)
                    worker.failed.connect(failures.append)
                    worker.run()
                    self.assertEqual(failures, [])
                    self.assertEqual(base.read_bytes(), original_bytes)
                    if suffix == ".csv":
                        with output.open(encoding="utf-8-sig", newline="") as stream:
                            rows = list(csv.reader(stream))
                        self.assertEqual(rows[2:], [
                            ["한글,원본", "base.csv"], ["새 행", "submitted.csv"],
                        ])
                    else:
                        book = load_workbook(output, read_only=True, data_only=True)
                        try:
                            self.assertEqual(book.active["A3"].value, "한글,원본")
                            self.assertEqual(book.active["A4"].value, "새 행")
                        finally:
                            book.close()

            result = ValidationWorker(
                "union", base, [submitted], 2, None, ".csv"
            )._validate(time.perf_counter())
            failures = []
            worker = MergeWorker(result, result.normal_paths, base)
            worker.failed.connect(failures.append)
            worker.run()
            self.assertEqual(failures, [])
            with base.open(encoding="utf-8-sig", newline="") as stream:
                self.assertEqual(len(list(csv.reader(stream))), 4)

    def test_csv_submission_can_merge_into_xlsx_template(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            base, submitted = root / "base.xlsx", root / "submitted.csv"
            make_book(base, "base")
            make_csv(submitted, "new", encoding="cp949")
            result = ValidationWorker(
                "union", base, [submitted], 2, None, ".xlsx"
            )._validate(time.perf_counter())
            self.assertTrue(result.base_ok, result.issues)
            output = result_path_for(base)
            failures = []
            worker = MergeWorker(result, result.normal_paths, output)
            worker.failed.connect(failures.append)
            worker.run()
            self.assertEqual(failures, [])
            book = load_workbook(output, read_only=True, data_only=True)
            try:
                self.assertEqual(book.active["A4"].value, "new")
                self.assertEqual(book.active["B4"].value, "submitted.csv")
            finally:
                book.close()

    def test_cancelled_csv_in_place_write_keeps_original_bytes(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            base, submitted = root / "base.csv", root / "submitted.csv"
            make_csv(base, "base")
            with submitted.open("w", encoding="utf-8-sig", newline="") as stream:
                writer = csv.writer(stream)
                writer.writerows([["보고서"], ["ID"], *([str(number)] for number in range(300))])
            original_bytes = base.read_bytes()
            result = ValidationWorker(
                "union", base, [submitted], 2, None, ".csv"
            )._validate(time.perf_counter())
            self.assertTrue(result.base_ok, result.issues)
            frame = _build_union(result, result.normal_paths)
            cancel = threading.Event()

            def request_cancel(_value, _message):
                cancel.set()

            with self.assertRaises(InterruptedError):
                _write_frame_to_csv(result, base, frame, cancel, request_cancel)
            self.assertEqual(base.read_bytes(), original_bytes)
            self.assertEqual(list(root.glob(".base_*.csv")), [])

    @unittest.skipUnless(
        Path(r"C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE").exists(),
        "Microsoft Excel 필요",
    )
    def test_new_xls_and_xlsm_files_have_real_excel_formats(self):
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        try:
            try:
                excel = win32com.client.DispatchEx("Excel.Application")
            except Exception as exc:
                self.skipTest(f"Microsoft Excel COM 자동화를 시작할 수 없음: {exc}")
            else:
                excel.Quit()
        finally:
            pythoncom.CoUninitialize()

        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            base, submitted = root / "base.xlsx", root / "submitted.xlsx"
            make_book(base, "base")
            make_book(submitted, "new")
            for suffix in (".xls", ".xlsm"):
                with self.subTest(suffix=suffix):
                    result = ValidationWorker(
                        "union", base, [submitted], 2, None, suffix
                    )._validate(time.perf_counter())
                    self.assertTrue(result.base_ok, result.issues)
                    output = result_path_for(base, suffix)
                    original_bytes = base.read_bytes()
                    failures = []
                    worker = MergeWorker(result, result.normal_paths, output)
                    worker.failed.connect(failures.append)
                    worker.run()
                    self.assertEqual(failures, [])
                    self.assertEqual(base.read_bytes(), original_bytes)
                    if suffix == ".xls":
                        sheet = load_sheet(output, 2)
                        self.assertEqual(sheet.frame["ID"].tolist(), ["base", "new"])
                    else:
                        with zipfile.ZipFile(output) as archive:
                            self.assertIn(
                                b"macroEnabled.main+xml",
                                archive.read("[Content_Types].xml"),
                            )
                        book = load_workbook(output, read_only=True, data_only=True)
                        try:
                            self.assertEqual(book.active["A4"].value, "new")
                        finally:
                            book.close()

            csv_base = root / "csv_base.csv"
            make_csv(csv_base, "한글 원본")
            original_bytes = csv_base.read_bytes()
            for suffix in (".xls", ".xlsm"):
                with self.subTest(csv_base=suffix):
                    result = ValidationWorker(
                        "union", csv_base, [submitted], 2, None, suffix
                    )._validate(time.perf_counter())
                    self.assertTrue(result.base_ok, result.issues)
                    output = result_path_for(csv_base, suffix)
                    failures = []
                    worker = MergeWorker(result, result.normal_paths, output)
                    worker.failed.connect(failures.append)
                    worker.run()
                    self.assertEqual(failures, [])
                    self.assertEqual(csv_base.read_bytes(), original_bytes)
                    if suffix == ".xls":
                        self.assertEqual(load_sheet(output, 2).frame["ID"].tolist(), ["한글 원본", "new"])
                    else:
                        book = load_workbook(output, read_only=True, data_only=True)
                        try:
                            self.assertEqual(book.active["A3"].value, "한글 원본")
                            self.assertEqual(book.active["A4"].value, "new")
                        finally:
                            book.close()

    def test_streaming_union_csv_matches_frame_export_and_cancels(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            base = root / "base.xlsx"
            sub1 = root / "sub1.xlsx"
            sub2 = root / "sub2.xlsx"
            make_book(base, "base")
            make_book(sub1, "row1")
            make_book(sub2, "row2")

            result = ValidationWorker(
                "union", base, [sub1, sub2], 2, None, ".csv"
            )._validate(time.perf_counter())
            self.assertTrue(result.base_ok, result.issues)

            expected_csv = root / "expected.csv"
            frame = _build_union(result, result.normal_paths)
            _write_frame_to_csv(result, expected_csv, frame, threading.Event(), lambda *_: None)

            streamed_csv = root / "streamed.csv"
            row_count = _write_union_to_csv(
                result, result.normal_paths, streamed_csv, threading.Event(), lambda *_: None
            )
            self.assertEqual(row_count, len(frame))
            self.assertEqual(streamed_csv.read_bytes(), expected_csv.read_bytes())

            cancel_event = threading.Event()
            cancel_event.set()
            cancelled_csv = root / "cancelled.csv"
            with self.assertRaises(InterruptedError):
                _write_union_to_csv(
                    result, result.normal_paths, cancelled_csv, cancel_event, lambda *_: None
                )
            self.assertFalse(cancelled_csv.exists())


if __name__ == "__main__":
    unittest.main()
