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
from hapxell_core import ValidationWorker, result_path_for


def make_book(path: Path, value: str) -> None:
    book = Workbook()
    sheet = book.active
    sheet["A1"] = "보고서"
    sheet["A2"] = "ID"
    sheet["A3"] = value
    book.save(path)
    book.close()


class CsvOverflowOfferTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_yes_switches_to_csv_and_revalidates(self):
        self._run_case(QMessageBox.StandardButton.Yes)

    def test_no_keeps_original_settings_and_does_not_merge(self):
        self._run_case(QMessageBox.StandardButton.No)

    def test_new_file_mode_shows_same_prompt(self):
        self._run_case(QMessageBox.StandardButton.Yes, in_place=False)

    def _run_case(self, answer, *, in_place=True):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            base, submitted = root / "base.xlsx", root / "submitted.xlsx"
            make_book(base, "base")
            make_book(submitted, "new")
            original_bytes = base.read_bytes()
            settings = QSettings(str(root / "settings.ini"), QSettings.Format.IniFormat)
            original_validate = ValidationWorker._validate
            validated_suffixes = []
            prompts = []

            def simulated_overflow(worker, started):
                validated_suffixes.append(worker.output_suffix)
                result = original_validate(worker, started)
                if worker.output_suffix == ".xlsx":
                    result.output_rows = hapxell_main.EXCEL_MAX_ROWS
                return result

            def answer_question(_parent, _title, message, *_args):
                prompts.append(message)
                return answer

            with patch.object(hapxell_main, "QSettings", return_value=settings), patch.object(
                hapxell_main.MainWindow, "_restore_settings", lambda self: None
            ), patch.object(ValidationWorker, "_validate", simulated_overflow), patch.object(
                QMessageBox, "question", answer_question
            ), patch.object(QMessageBox, "information") as information, patch.object(
                hapxell_main.MainWindow, "_merge_completed"
            ) as completed:
                window = hapxell_main.MainWindow()
                window.base_file_path = base
                window.file_model.set_records([submitted])
                window._loading_ui = True
                window.header_combo.setCurrentIndex(1)
                window._loading_ui = False
                if not in_place:
                    window.radio_new.setChecked(True)
                window.start_validation()

                output = result_path_for(base, ".csv")
                deadline = time.monotonic() + 8
                while time.monotonic() < deadline:
                    self.app.processEvents()
                    if window._thread is None and len(validated_suffixes) == (2 if answer == QMessageBox.StandardButton.Yes else 1):
                        break
                    time.sleep(0.01)

                self.assertIsNone(window._thread)
                information.assert_not_called()
                self.assertEqual(prompts, [
                    "예상 병합 결과가 1,048,578행으로 최대 1,048,576행을\n"
                    "초과하므로 .xlsx 형식으로 저장할 수 없습니다.\n\n"
                    "병합 결과를 새 파일에 생성으로 설정하고 .csv 형식으로\n"
                    "다시 검증한 후 .csv 파일로 자동 병합하시겠습니까?"
                ])
                self.assertEqual(base.read_bytes(), original_bytes)
                if answer == QMessageBox.StandardButton.Yes:
                    self.assertEqual(validated_suffixes, [".xlsx", ".csv"])
                    self.assertTrue(window.radio_new.isChecked())
                    self.assertEqual(window.output_suffix_combo.currentText(), ".csv")
                    self.assertTrue(output.exists())
                    self.assertTrue(window.btn_merge.isEnabled())
                    self.assertTrue(completed.called)
                else:
                    self.assertEqual(validated_suffixes, [".xlsx"])
                    self.assertTrue(window.radio_original.isChecked())
                    self.assertEqual(window.output_suffix_combo.currentText(), ".xlsx")
                    self.assertFalse(output.exists())
                    self.assertFalse(window.btn_merge.isEnabled())
                    self.assertFalse(completed.called)
                window.close()
                window.deleteLater()


if __name__ == "__main__":
    unittest.main()
