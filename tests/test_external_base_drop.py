import os
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QMimeData, QPoint, QPointF, Qt, QUrl
from PySide6.QtGui import QDragEnterEvent, QDropEvent
from PySide6.QtWidgets import QApplication
from openpyxl import Workbook, load_workbook

from hapxell_main import MainWindow
from hapxell_core import MergeWorker, ValidationWorker, result_path_for


class ExternalBaseDropTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_refresh_preserves_external_base_and_defers_last_data_row(self):
        with tempfile.TemporaryDirectory() as root:
            root = Path(root)
            input_folder = root / "submissions"
            base_folder = root / "other"
            input_folder.mkdir()
            base_folder.mkdir()
            base = base_folder / "base.xlsx"
            book = Workbook()
            sheet = book.active
            sheet["A1"] = "현황"
            sheet["A2"] = "번호"
            sheet["A3"] = "one"
            book.save(base)

            def run_worker(_window, worker, completed, failed=None):
                worker.completed.connect(completed)
                if failed:
                    worker.failed.connect(failed)
                worker.run()

            def wait_for_preview(window):
                deadline = time.monotonic() + 5
                while (
                    window._pending_inspection is not None or window._row_timer.isActive()
                ) and time.monotonic() < deadline:
                    self.app.processEvents()
                    time.sleep(0.01)
                self.assertIsNone(window._pending_inspection)
                self.assertFalse(window._row_timer.isActive())

            with patch.object(MainWindow, "_restore_settings", lambda self: None), patch.object(
                MainWindow, "_start_worker", run_worker
            ):
                window = MainWindow()
                window.folder_path = input_folder
                window.load_folder()
                window._set_base_from_drop(str(base))
                wait_for_preview(window)
                self.assertEqual(window.progress_label.text(), "원본 분석 완료")
                self.assertEqual(window.last_data_row_value.text(), "3행")
                sheet["A4"] = "two"
                book.save(base)
                window.refresh_folder()
                wait_for_preview(window)
                self.assertIn(
                    window.progress_label.text(),
                    ("원본 분석 완료", "설정 또는 파일이 변경되었습니다. 다시 검증해 주세요."),
                )
                self.assertEqual(window.last_data_row_value.text(), "4행")
                self.assertEqual(window.base_combo.currentText(), str(base.resolve()))
                self.assertEqual(window.folder_path, input_folder)
                window.close()
                window.deleteLater()
            book.close()

    def test_external_file_drop_keeps_submission_folder_and_absolute_path(self):
        with tempfile.TemporaryDirectory() as root:
            root = Path(root)
            input_folder = root / "submissions"
            base_folder = root / "other"
            input_folder.mkdir()
            base_folder.mkdir()
            submission = input_folder / "submitted.xlsx"
            external = base_folder / "base.xlsx"
            submission.touch()
            external.touch()

            with patch.object(MainWindow, "_restore_settings", lambda self: None), patch.object(
                MainWindow, "_start_base_inspection"
            ) as inspect:
                window = MainWindow()
                window.folder_path = input_folder
                window.load_folder()
                mime = QMimeData()
                mime.setUrls([QUrl.fromLocalFile(str(external))])
                enter = QDragEnterEvent(
                    QPoint(5, 5), Qt.DropAction.CopyAction, mime,
                    Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier,
                )
                window.base_combo.dragEnterEvent(enter)
                self.assertTrue(enter.isAccepted())
                drop = QDropEvent(
                    QPointF(5, 5), Qt.DropAction.CopyAction, mime,
                    Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier,
                )
                window.base_combo.dropEvent(drop)
                self.assertTrue(drop.isAccepted())
                self.assertEqual(window.base_file_path, external.resolve())
                self.assertEqual(window.base_combo.currentText(), str(external.resolve()))
                self.assertEqual(window.folder_path, input_folder)
                self.assertEqual([record.path for record in window.file_model.records],
                                 [submission.resolve()])
                self.assertEqual(result_path_for(window.base_file_path).parent, base_folder)

                inspect.reset_mock()
                window.refresh_folder()
                inspect.assert_called_once_with(None, auto_detect=True)
                self.assertEqual(window.base_combo.currentText(), str(external.resolve()))
                self.assertEqual([record.path for record in window.file_model.records],
                                 [submission.resolve()])

                window.header_combo.setCurrentIndex(2)
                inspect.reset_mock()
                window.refresh_folder()
                inspect.assert_called_once_with(3, auto_detect=False)
                self.assertEqual(window.header_combo.currentIndex(), 2)

                window.base_combo.setCurrentIndex(
                    window.base_combo.findData(str(submission.resolve()))
                )
                inspect.reset_mock()
                window.refresh_folder()
                inspect.assert_called_once_with(None, auto_detect=True)
                self.assertEqual(window.base_file_path, submission.resolve())
                window._set_base_from_drop(str(external))

                invalid = QMimeData()
                text_file = base_folder / "base.txt"
                text_file.touch()
                invalid.setUrls([QUrl.fromLocalFile(str(text_file))])
                rejected = QDragEnterEvent(
                    QPoint(5, 5), Qt.DropAction.CopyAction, invalid,
                    Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier,
                )
                window.base_combo.dragEnterEvent(rejected)
                self.assertFalse(rejected.isAccepted())
                self.assertEqual(window.base_file_path, external.resolve())
                window.deleteLater()

    def test_csv_is_listed_in_folder_and_can_be_dropped_as_external_base(self):
        with tempfile.TemporaryDirectory() as root:
            root = Path(root)
            input_folder = root / "submissions"
            base_folder = root / "other"
            input_folder.mkdir()
            base_folder.mkdir()
            submitted_csv = input_folder / "submitted.csv"
            submitted_xlsx = input_folder / "submitted.xlsx"
            external = base_folder / "base.csv"
            for path in (submitted_csv, submitted_xlsx, external):
                path.touch()

            with patch.object(MainWindow, "_restore_settings", lambda self: None), patch.object(
                MainWindow, "_start_base_inspection"
            ):
                window = MainWindow()
                window.folder_path = input_folder
                window.load_folder()
                self.assertEqual(
                    {record.path for record in window.file_model.records},
                    {submitted_csv.resolve(), submitted_xlsx.resolve()},
                )
                self.assertGreater(window.base_combo.findData(str(submitted_csv.resolve())), 0)

                mime = QMimeData()
                mime.setUrls([QUrl.fromLocalFile(str(external))])
                enter = QDragEnterEvent(
                    QPoint(5, 5), Qt.DropAction.CopyAction, mime,
                    Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier,
                )
                window.base_combo.dragEnterEvent(enter)
                self.assertTrue(enter.isAccepted())
                drop = QDropEvent(
                    QPointF(5, 5), Qt.DropAction.CopyAction, mime,
                    Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier,
                )
                window.base_combo.dropEvent(drop)
                self.assertTrue(drop.isAccepted())
                self.assertEqual(window.base_file_path, external.resolve())
                self.assertEqual(window.base_combo.currentText(), str(external.resolve()))
                self.assertEqual(window.output_suffix_combo.currentText(), ".csv")
                self.assertTrue(all(record.checked for record in window.file_model.records))
                window.deleteLater()

    def test_external_base_result_paths_in_both_save_modes(self):
        with tempfile.TemporaryDirectory() as root:
            root = Path(root)
            input_folder = root / "submissions"
            base_folder = root / "other"
            input_folder.mkdir()
            base_folder.mkdir()
            submitted = input_folder / "submitted.xlsx"

            def save_book(path, value):
                book = Workbook()
                sheet = book.active
                sheet["A1"] = "현황"
                sheet["A2"] = "번호"
                sheet["A3"] = value
                book.save(path)
                book.close()

            save_book(submitted, "new")
            for in_place in (True, False):
                base = base_folder / ("original.xlsx" if in_place else "separate.xlsx")
                save_book(base, "old")
                result = ValidationWorker("union", base, [submitted], 2, None)._validate(
                    time.perf_counter()
                )
                self.assertTrue(result.base_ok)
                self.assertFalse(result.error_paths)
                output = base if in_place else result_path_for(base)
                failed = []
                worker = MergeWorker(result, result.normal_paths, output)
                worker.failed.connect(failed.append)
                worker.run()
                self.assertFalse(failed)
                self.assertEqual(output.parent, base_folder)
                book = load_workbook(output, read_only=True, data_only=True)
                try:
                    self.assertEqual([book.active["A3"].value, book.active["A4"].value],
                                     ["old", "new"])
                finally:
                    book.close()
                if not in_place:
                    original = load_workbook(base, read_only=True, data_only=True)
                    try:
                        self.assertEqual(original.active["A3"].value, "old")
                        self.assertIsNone(original.active["A4"].value)
                    finally:
                        original.close()


if __name__ == "__main__":
    unittest.main()
