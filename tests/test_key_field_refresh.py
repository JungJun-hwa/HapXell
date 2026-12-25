import os
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QSettings
from PySide6.QtWidgets import QApplication
from openpyxl import Workbook

import hapxell_main
from hapxell_core import BaseInspection
import hapxell_core


class KeyFieldRefreshTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_keys_wait_for_left_mode_and_columns_follow_text_width(self):
        with tempfile.TemporaryDirectory() as folder:
            settings = QSettings(str(Path(folder) / "settings.ini"), QSettings.Format.IniFormat)
            with patch.object(hapxell_main, "QSettings", return_value=settings), patch.object(
                hapxell_main.MainWindow, "_restore_settings", lambda self: None
            ):
                window = hapxell_main.MainWindow()
            window.base_file_path = Path(folder) / "base.xlsx"
            window._inspection_auto = True
            inspection = BaseInspection(
                2, ["사원ID", "사원명", "긴 항목 이름과 추가 설명"],
                recommended_keys=("사원ID",),
            )

            window._inspection_completed(inspection)
            self.assertEqual(window.key_table.columnCount(), 0)
            self.assertEqual(window.last_data_row_value.text(), "-")

            with patch.object(window, "_start_base_inspection") as inspect_again:
                window.radio_left.setChecked(True)
                inspect_again.assert_called_once_with(None, auto_detect=True)
            window._inspection_completed(inspection)
            self.assertEqual(window.key_table.selected_keys(), ["사원ID"])

            table = window.key_table
            widths = [table.columnWidth(column) for column in range(table.columnCount())]
            spacing = [
                widths[column] - table.fontMetrics().horizontalAdvance(table.item(0, column).text())
                for column in range(table.columnCount())
            ]
            self.assertEqual(len(set(spacing)), 1)
            self.assertGreater(widths[2], widths[1])

            with patch.object(window, "_start_base_inspection") as inspect_new_base:
                window.base_combo.addItem("other.xlsx", str(Path(folder) / "other.xlsx"))
                inspect_new_base.assert_called_once_with(None, auto_detect=True)
            self.assertEqual(table.columnCount(), 0)
            window._inspection_completed(BaseInspection(2, ["새 항목"]))
            self.assertEqual(table.item(0, 0).data(hapxell_main.Qt.ItemDataRole.UserRole), "새 항목")
            window.deleteLater()

    def test_changing_base_updates_only_changed_grid_rows_and_checks_all(self):
        with tempfile.TemporaryDirectory() as folder:
            settings = QSettings(str(Path(folder) / "settings.ini"), QSettings.Format.IniFormat)
            with patch.object(hapxell_main, "QSettings", return_value=settings), patch.object(
                hapxell_main.MainWindow, "_restore_settings", lambda self: None
            ), patch.object(hapxell_main.MainWindow, "_start_base_inspection"):
                window = hapxell_main.MainWindow()
                paths = [Path(folder) / f"{name}.xlsx" for name in ("base_a", "base_b", "submitted")]
                for path in paths:
                    path.touch()
                window.available_files = paths
                window._loading_ui = True
                window.base_combo.addItem("원본 엑셀을 선택하세요.", None)
                for path in paths:
                    window.base_combo.addItem(path.name, str(path))
                window._loading_ui = False
                window.file_model.set_records(paths)
                for row in (1, 2):
                    window.file_model.setData(
                        window.file_model.index(row, 0), hapxell_main.Qt.CheckState.Unchecked,
                        hapxell_main.Qt.ItemDataRole.CheckStateRole,
                    )

                resets, removals, insertions = [], [], []
                window.file_model.modelReset.connect(lambda: resets.append(True))
                window.file_model.rowsRemoved.connect(lambda *_: removals.append(True))
                window.file_model.rowsInserted.connect(lambda *_: insertions.append(True))
                window.base_combo.setCurrentIndex(1)
                self.assertEqual([record.checked for record in window.file_model.records], [True, True])
                self.assertEqual(window.table.horizontalHeader()._count_text, "2 / 2")
                window.base_combo.setCurrentIndex(2)
                self.assertEqual(resets, [])
                self.assertEqual(len(removals), 2)
                self.assertEqual(len(insertions), 1)
                self.assertEqual([record.path for record in window.file_model.records], paths[:1] + paths[2:])
                self.assertEqual([record.checked for record in window.file_model.records], [True, True])
                window.base_combo.setCurrentIndex(3)
                window.base_combo.setCurrentIndex(1)
                self.assertEqual([record.checked for record in window.file_model.records], [True, True])
                self.assertTrue(window.radio_union.isEnabled())
                self.assertTrue(window.table.isEnabled())
                window.deleteLater()

    def test_refresh_keeps_existing_checks_and_selects_new_files(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            paths = {name: root / f"{name}.xlsx" for name in ("a", "b", "base", "new")}
            for name in ("a", "b", "base"):
                paths[name].touch()
            settings = QSettings(str(root / "settings.ini"), QSettings.Format.IniFormat)
            with patch.object(hapxell_main, "QSettings", return_value=settings), patch.object(
                hapxell_main.MainWindow, "_restore_settings", lambda self: None
            ), patch.object(hapxell_main.MainWindow, "_start_base_inspection"):
                window = hapxell_main.MainWindow()
                window.folder_path = root
                window.load_folder()
                window.base_combo.setCurrentIndex(window.base_combo.findData(str(paths["base"])))
                window.file_model.setData(
                    window.file_model.index(0, 0), hapxell_main.Qt.CheckState.Unchecked,
                    hapxell_main.Qt.ItemDataRole.CheckStateRole,
                )
                paths["new"].touch()
                window.refresh_folder()

                checked = {record.path: record.checked for record in window.file_model.records}
                self.assertEqual(checked, {
                    paths["a"]: False, paths["b"]: True, paths["new"]: True,
                })
                self.assertEqual(window.table.horizontalHeader()._count_text, "2 / 3")

                window.base_combo.setCurrentIndex(window.base_combo.findData(str(paths["a"])))
                self.assertEqual(
                    {record.path: record.checked for record in window.file_model.records},
                    {paths["b"]: True, paths["base"]: True, paths["new"]: True},
                )
                window.deleteLater()

    def test_inspection_keeps_settings_enabled(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "base.xlsx"
            book = Workbook()
            sheet = book.active
            sheet["A1"], sheet["A2"], sheet["A3"] = "현황", "번호", 1
            book.save(path)
            book.close()
            settings = QSettings(str(Path(folder) / "settings.ini"), QSettings.Format.IniFormat)
            with patch.object(hapxell_main, "QSettings", return_value=settings), patch.object(
                hapxell_main.MainWindow, "_restore_settings", lambda self: None
            ):
                window = hapxell_main.MainWindow()
                window.base_file_path = path
                window._start_base_inspection(None, auto_detect=True)
                self.assertTrue(window.base_combo.isEnabled())
                self.assertTrue(window.header_combo.isEnabled())
                self.assertTrue(window.radio_union.isEnabled())
                self.assertTrue(window.table.isEnabled())
                self.assertFalse(window.btn_validate.isEnabled())
                deadline = time.monotonic() + 5
                while (window._pending_inspection is not None or window._thread is not None) and time.monotonic() < deadline:
                    self.app.processEvents()
                    time.sleep(0.01)
                self.assertIsNone(window._thread)
                self.assertIsNone(window._pending_inspection)
                self.assertTrue(window.btn_validate.isEnabled())
                self.assertIn(window.last_data_row_value.text(), ("확인 중…", "1행"))
                window.close()
                window.deleteLater()

    def test_quick_base_change_ignores_old_inspection_result(self):
        with tempfile.TemporaryDirectory() as folder:
            settings = QSettings(str(Path(folder) / "settings.ini"), QSettings.Format.IniFormat)
            with patch.object(hapxell_main, "QSettings", return_value=settings), patch.object(
                hapxell_main.MainWindow, "_restore_settings", lambda self: None
            ):
                window = hapxell_main.MainWindow()
                first = Path(folder) / "first.xlsx"
                second = Path(folder) / "second.xlsx"
                for target, label in ((first, "first"), (second, "second")):
                    book = Workbook()
                    book.active.append(["사원ID", label])
                    book.active.append(["E01", "홍길동"])
                    book.save(target)
                    book.close()
                calls = []

                def inspect(path, _forced, *, recommend_keys=True):
                    calls.append(path)
                    time.sleep(0.05)
                    return BaseInspection(2, [path.stem])

                with patch.object(hapxell_core, "inspect_base", side_effect=inspect), patch.object(
                    hapxell_main, "BaseAnalysis"
                ):
                    window.base_file_path = first
                    window._start_base_inspection(None, auto_detect=True)
                    window.base_file_path = second
                    window._start_base_inspection(None, auto_detect=True)
                    deadline = time.monotonic() + 5
                    while (window._pending_inspection is not None or window._thread is not None) and time.monotonic() < deadline:
                        self.app.processEvents()
                        time.sleep(0.01)

                self.assertIsNone(window._thread)
                self.assertIsNone(window._pending_inspection)
                self.assertEqual(calls, [second])
                self.assertIn(window.last_data_row_value.text(), ("확인 중…", "확인 불가"))
                self.assertEqual(window.header_combo.currentIndex() + 1, 2)
                self.assertTrue(window.btn_validate.isEnabled())
                window.close()
                window.deleteLater()


if __name__ == "__main__":
    unittest.main()
