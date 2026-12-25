import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QSettings, QTimer
from PySide6.QtWidgets import QApplication, QMessageBox

import hapxell_main
from hapxell_core import MergeSummary


class CsvCompletionDialogTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_limit_notice_keeps_wide_layout_after_showing(self):
        with tempfile.TemporaryDirectory() as folder:
            settings = QSettings(str(Path(folder) / "settings.ini"), QSettings.Format.IniFormat)
            with patch.object(hapxell_main, "QSettings", return_value=settings), patch.object(
                hapxell_main.MainWindow, "_restore_settings", lambda self: None
            ):
                window = hapxell_main.MainWindow()
                observed = {}

                def inspect_and_close():
                    notice = self.app.activeModalWidget()
                    observed["physical_width"] = notice.width() * notice.devicePixelRatioF()
                    observed["text"] = notice.text()
                    observed["info"] = notice.informativeText()
                    notice.reject()

                QTimer.singleShot(200, inspect_and_close)
                summary = MergeSummary(
                    Path(folder) / "(취합)pc_001-기준.csv",
                    row_count=1_800_000,
                    file_count=3,
                    warning_count=0,
                    elapsed=36.70,
                    csv_total_rows=1_800_001,
                )
                self.assertFalse(window._open_merge_result(summary, window))
                self.assertGreaterEqual(observed["physical_width"], 620)
                self.assertLessEqual(observed["physical_width"], 680)
                self.assertIn("전체 1,800,001행", observed["text"])
                self.assertIn("Excel에서는 최대 1,048,576행", observed["info"])
                window.deleteLater()


if __name__ == "__main__":
    unittest.main()
