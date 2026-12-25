import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QSettings
from PySide6.QtWidgets import QApplication

import hapxell_main


class StartupModeSettingsTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_saved_merge_mode_is_selected(self):
        with tempfile.TemporaryDirectory() as folder:
            for saved, expected_left in ((False, False), (True, True), (None, False)):
                with self.subTest(saved=saved):
                    settings = QSettings(str(Path(folder) / f"{saved}.ini"), QSettings.Format.IniFormat)
                    if saved is not None:
                        settings.setValue("merge/left_mode", saved)
                    with patch.object(hapxell_main, "QSettings", return_value=settings):
                        window = hapxell_main.MainWindow()
                    self.assertEqual(window.radio_left.isChecked(), expected_left)
                    self.assertEqual(window.radio_union.isChecked(), not expected_left)
                    window.deleteLater()


if __name__ == "__main__":
    unittest.main()
