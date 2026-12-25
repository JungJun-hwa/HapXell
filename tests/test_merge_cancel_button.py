import os
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from openpyxl import Workbook
from PySide6.QtCore import QSettings
from PySide6.QtWidgets import QApplication, QMessageBox

import hapxell_main
import hapxell_core
from hapxell_core import ValidationWorker, result_path_for


def make_book(path: Path, value: str) -> None:
    book = Workbook()
    sheet = book.active
    sheet["A1"] = "보고서"
    sheet["A2"] = "ID"
    sheet["A3"] = value
    book.save(path)
    book.close()


class MergeCancelButtonTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_merge_button_cancels_and_restores_after_worker_stops(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            base, submitted = root / "base.xlsx", root / "submitted.xlsx"
            make_book(base, "base")
            make_book(submitted, "new")
            result = ValidationWorker(
                "union", base, [submitted], 2, None, ".xlsx"
            )._validate(time.perf_counter())
            self.assertTrue(result.base_ok, result.issues)
            output = result_path_for(base)
            settings = QSettings(str(root / "settings.ini"), QSettings.Format.IniFormat)

            def wait_for_cancel(_result, _paths, cancel):
                deadline = time.monotonic() + 5
                while not cancel.is_set() and time.monotonic() < deadline:
                    time.sleep(0.01)
                raise InterruptedError("사용자가 작업을 취소했습니다.")

            with patch.object(hapxell_main, "QSettings", return_value=settings), patch.object(
                hapxell_main.MainWindow, "_restore_settings", lambda self: None
            ), patch.object(hapxell_core, "_build_union", wait_for_cancel), patch.object(
                QMessageBox, "warning"
            ) as warning:
                window = hapxell_main.MainWindow()
                window.base_file_path = base
                window.file_model.set_records([submitted])
                window._loading_ui = True
                window.header_combo.setCurrentIndex(1)
                window._loading_ui = False
                window.radio_new.setChecked(True)
                window.validation_result = result
                window.btn_merge.setEnabled(True)

                window.btn_merge.click()
                self.assertEqual(window.btn_merge.text(), "병합취소")
                self.assertTrue(window.btn_merge.isEnabled())
                self.assertFalse(window.radio_union.isEnabled())

                window.btn_merge.click()
                self.assertEqual(window.btn_merge.text(), "취소 중...")
                self.assertFalse(window.btn_merge.isEnabled())
                self.assertFalse(window.radio_union.isEnabled())

                deadline = time.monotonic() + 5
                while window._thread is not None and time.monotonic() < deadline:
                    self.app.processEvents()
                    time.sleep(0.01)
                self.assertIsNone(window._thread)
                self.assertEqual(window.btn_merge.text(), "병합하기")
                self.assertTrue(window.btn_merge.isEnabled())
                self.assertTrue(window.radio_union.isEnabled())
                self.assertEqual(window.progress_label.text(), "병합이 취소되었습니다.")
                self.assertFalse(output.exists())
                warning.assert_not_called()
                window.deleteLater()


if __name__ == "__main__":
    unittest.main()
