import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication, QMessageBox

from hapxell_main import FILE_CHANGED_REVALIDATION_MESSAGE, MainWindow
from hapxell_core import file_stamp


class MergeRevalidationMessageTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_changed_file_after_invalidated_validation_requests_file_validation(self):
        with tempfile.TemporaryDirectory() as folder, patch.object(
            MainWindow, "_restore_settings", lambda self: None
        ):
            root = Path(folder)
            base = root / "base.xlsx"
            submitted = root / "submitted.xlsx"
            base.write_bytes(b"base")
            submitted.write_bytes(b"submitted")
            window = MainWindow()
            window.base_file_path = base
            window.file_model.set_records([submitted])
            window._last_validation_stamps = {
                str(path.resolve()): file_stamp(path) for path in (base, submitted)
            }
            window._invalidate_validation("파일 목록을 새로 고침했습니다.")
            base.write_bytes(b"base changed")
            with patch.object(QMessageBox, "warning") as warning:
                window.start_merge()
            self.assertEqual(warning.call_args.args[2], FILE_CHANGED_REVALIDATION_MESSAGE)
            self.assertIn("파일검증을 다시 실행", warning.call_args.args[2])
            window.deleteLater()

    def test_no_prior_validation_keeps_general_message(self):
        with patch.object(MainWindow, "_restore_settings", lambda self: None):
            window = MainWindow()
            with patch.object(QMessageBox, "warning") as warning:
                window.start_merge()
            self.assertEqual(warning.call_args.args[2],
                             "현재 설정으로 파일검증을 다시 실행하십시오.")
            window.deleteLater()


if __name__ == "__main__":
    unittest.main()
