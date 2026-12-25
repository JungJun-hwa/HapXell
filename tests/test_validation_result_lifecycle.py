import os
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from openpyxl import Workbook
from PySide6.QtCore import QSettings, Qt
from PySide6.QtWidgets import QApplication, QDialog, QMessageBox

import hapxell_core as core
import hapxell_main as ui


def make_book(path: Path, value: str) -> None:
    book = Workbook()
    book.active.append(["사번", "이름"])
    book.active.append([value, "홍길동"])
    book.save(path)
    book.close()


class ValidationResultLifecycleTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.folder = Path(self.temp.name)
        self.base = self.folder / "base.xlsx"
        self.submitted = self.folder / "submitted.xlsx"
        make_book(self.base, "001")
        make_book(self.submitted, "002")
        settings = QSettings(str(self.folder / "settings.ini"), QSettings.Format.IniFormat)
        self.settings_patch = patch.object(ui, "QSettings", return_value=settings)
        self.restore_patch = patch.object(ui.MainWindow, "_restore_settings", lambda self: None)
        self.inspect_patch = patch.object(ui.MainWindow, "_start_base_inspection")
        for item in (self.settings_patch, self.restore_patch, self.inspect_patch):
            item.start()
        self.window = ui.MainWindow()
        self.window.folder_path = self.folder
        self.window.load_folder()
        index = self.window.base_combo.findData(str(self.base.resolve()))
        self.window.base_combo.setCurrentIndex(index)
        self.result = core.ValidationWorker(
            "union", self.base, [self.submitted], 1, None, ".xlsx"
        )._validate(time.perf_counter())
        self.assertTrue(self.result.base_ok, self.result.issues)
        with patch.object(QMessageBox, "information"):
            self.window._validation_completed(self.result)
        self.window.table.selectRow(0)
        self.window._update_file_details()

    def tearDown(self):
        self.window.close()
        for item in (self.inspect_patch, self.restore_patch, self.settings_patch):
            item.stop()
        self.temp.cleanup()

    def test_unchanged_refresh_keeps_validation_and_details(self):
        with patch.object(core, "file_stamp", side_effect=AssertionError("UI must not hash files")):
            self.window.refresh_folder()
        self.assertIs(self.window.validation_result, self.result)
        self.assertNotEqual(self.window.file_model.records[0].status, "대기")
        self.assertEqual(self.window.summary_state.text(), "검증 완료")
        self.assertEqual(self.window.progress_label.text(), "파일검증 완료")
        self.assertIn("submitted.xlsx", self.window.selected_file_title.text())
        self.assertIn(str(self.base), self.window._base_watcher.files())

    def test_watcher_signal_without_file_change_keeps_validation(self):
        self.inspect_patch.stop()
        try:
            with patch.object(self.window, "_start_base_inspection") as inspect:
                self.window._base_file_changed(str(self.base))
                inspect.assert_not_called()
        finally:
            self.inspect_patch.start()
        self.assertIs(self.window.validation_result, self.result)

    def test_dropping_same_base_file_does_not_clear_result(self):
        self.window._set_base_from_drop(str(self.base))
        self.assertIs(self.window.validation_result, self.result)
        self.assertNotEqual(self.window.file_model.records[0].status, "대기")

    def test_watcher_detects_changed_base_and_requires_revalidation(self):
        make_book(self.base, "999")
        self.window._base_file_changed(str(self.base))
        self.assertIsNone(self.window.validation_result)
        self.assertEqual(self.window.file_model.records[0].status, "대기")

    def test_check_change_invalidates_but_same_value_does_not(self):
        index = self.window.file_model.index(0, 0)
        self.window.file_model.setData(index, Qt.CheckState.Checked, Qt.ItemDataRole.CheckStateRole)
        self.assertIs(self.window.validation_result, self.result)
        self.window.file_model.setData(index, Qt.CheckState.Unchecked, Qt.ItemDataRole.CheckStateRole)
        self.assertIsNone(self.window.validation_result)
        self.assertEqual(self.window.file_model.records[0].status, "대기")
        self.assertEqual(self.window.summary_state.text(), "")
        self.assertTrue(all(not label.isVisibleTo(self.window) for label in self.window.summary_parts))
        self.assertEqual(self.window.progress_label.text(), ui.REVALIDATION_MESSAGE)
        self.assertFalse(self.window.btn_merge.isEnabled())

    def test_mode_change_shows_single_revalidation_state(self):
        self.window.radio_left.setChecked(True)
        self.assertIsNone(self.window.validation_result)
        self.assertEqual(self.window.summary_state.text(), "")
        self.assertEqual(self.window.progress_label.text(), ui.REVALIDATION_MESSAGE)

    def test_cancelled_revalidation_restores_unchanged_result(self):
        with patch.object(self.window, "_start_worker") as start:
            self.window.start_validation()
        worker = start.call_args.args[0]
        self.assertIsNone(self.window.validation_result)
        self.assertNotEqual(self.window.file_model.records[0].status, "대기")
        worker.was_cancelled = True
        self.window._worker = worker
        self.window._work_failed("사용자가 작업을 취소했습니다.")
        self.window._worker = None
        self.assertIs(self.window.validation_result, self.result)
        self.assertEqual(self.window.summary_state.text(), "검증 완료")
        self.assertTrue(self.window.btn_merge.isEnabled())

    def test_cancelled_csv_retry_does_not_restore_xlsx_result(self):
        with patch.object(self.window, "_start_worker") as start:
            self.window.start_validation()
        worker = start.call_args.args[0]
        self.window.radio_new.setChecked(True)
        self.window.output_suffix_combo.setCurrentText(".csv")
        worker.was_cancelled = True
        self.window._worker = worker
        self.window._work_failed("사용자가 작업을 취소했습니다.")
        self.window._worker = None
        self.assertIsNone(self.window.validation_result)
        self.assertEqual(self.window.file_model.records[0].status, "대기")

    def test_cancelled_revalidation_after_file_change_does_not_restore(self):
        with patch.object(self.window, "_start_worker") as start:
            self.window.start_validation()
        worker = start.call_args.args[0]
        make_book(self.base, "999")
        worker.was_cancelled = True
        self.window._worker = worker
        self.window._work_failed("사용자가 작업을 취소했습니다.")
        self.window._worker = None
        self.assertIsNone(self.window.validation_result)
        self.assertFalse(self.window.btn_merge.isEnabled())

    def test_in_place_merge_keeps_historical_details_but_locks_merge(self):
        summary = core.MergeSummary(self.base, 2, 1, 0, 0.1)
        with patch.object(QDialog, "exec", return_value=0):
            self.window._merge_completed(summary)
        self.assertIsNone(self.window.validation_result)
        self.assertNotEqual(self.window.file_model.records[0].status, "대기")
        self.assertIn("병합 전 검증 결과", self.window.selected_file_title.text())
        self.assertEqual(self.window.summary_state.text(), "병합 완료")
        self.assertFalse(self.window.btn_merge.isEnabled())

    def test_in_place_merge_does_not_watch_own_write_before_completion(self):
        class FinishedThread:
            def deleteLater(self):
                pass

        self.window._watch_base(None)
        self.window._worker = core.MergeWorker(self.result, [self.submitted], self.base)
        self.window._thread = FinishedThread()
        self.window._thread_finished()
        self.assertNotIn(str(self.base), self.window._base_watcher.files())

        make_book(self.base, "999")
        summary = core.MergeSummary(self.base, 2, 1, 0, 0.1)
        with patch.object(QDialog, "exec", return_value=0):
            self.window._merge_completed(summary)
        self.assertIn(str(self.base), self.window._base_watcher.files())
        self.window._base_file_changed(str(self.base))
        self.assertEqual(self.window.summary_state.text(), "병합 완료")
        self.assertEqual(self.window.progress_label.text(), "병합이 완료되었습니다.")
        self.assertNotEqual(self.window.file_model.records[0].status, "대기")

    def test_merge_failure_retains_validation_counts(self):
        worker = core.MergeWorker(self.result, [self.submitted], self.base)
        self.window._worker = worker
        with patch.object(QMessageBox, "warning"):
            self.window._work_failed("저장할 수 없습니다.")
        self.window._worker = None
        self.assertEqual(self.window.summary_state.text(), "검증 완료")
        self.assertEqual(self.window.progress_label.text(), "병합 실패")
        self.assertTrue(any("선택 1개" == label.text() for label in self.window.summary_parts))
        self.assertTrue(any("정상 1개" == label.text() for label in self.window.summary_parts))
        self.assertIs(self.window.validation_result, self.result)

    def test_merge_start_and_cancel_keep_validation_summary(self):
        self.window.radio_new.setChecked(True)
        with patch.object(self.window, "_start_worker") as start, patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Yes):
            self.window.start_merge()
        self.assertEqual(self.window.summary_state.text(), "검증 완료")
        worker = start.call_args.args[0]
        worker.was_cancelled = True
        self.window._worker = worker
        self.window._work_failed("사용자가 작업을 취소했습니다.")
        self.window._worker = None
        self.assertEqual(self.window.summary_state.text(), "검증 완료")
        self.assertEqual(self.window.progress_label.text(), "병합이 취소되었습니다.")

    def test_changed_input_is_still_blocked_without_hashing_on_ui(self):
        make_book(self.base, "999")
        with patch.object(core, "file_stamp", side_effect=AssertionError("UI must not hash files")), patch.object(
            QMessageBox, "warning"
        ) as warning:
            self.window.start_merge()
        warning.assert_called_once()
        self.assertIsNone(self.window.validation_result)
        self.assertFalse(self.window.btn_merge.isEnabled())

    def test_worker_detects_changed_bytes_even_with_unchanged_size_and_mtime(self):
        before = self.base.stat()
        contents = bytearray(self.base.read_bytes())
        contents[-20] ^= 1
        self.base.write_bytes(contents)
        os.utime(self.base, ns=(before.st_atime_ns, before.st_mtime_ns))
        self.assertTrue(self.window._validation_quick_current(self.result))
        failures = []
        worker = core.MergeWorker(self.result, [self.submitted], self.base)
        worker.failed.connect(failures.append)
        worker.run()
        self.assertFalse(worker.was_completed)
        self.assertTrue(any("파일이 변경되었습니다" in text for text in failures))

    def test_initial_summary_bar_is_blank_before_validation(self):
        fresh = ui.MainWindow()
        try:
            self.assertEqual(fresh.summary_state.text(), "")
            self.assertFalse(fresh.summary_state.isVisibleTo(fresh))
            self.assertTrue(all(not label.isVisibleTo(fresh) for label in fresh.summary_parts))
            self.assertFalse(fresh.summary_hint.isVisibleTo(fresh))
        finally:
            fresh.close()

    def test_base_inspection_completion_does_not_overwrite_revalidation_message(self):
        self.window.radio_left.setChecked(True)
        self.window._begin_progress("원본 파일 분석 중…")
        self.window._finish_base_progress("원본 분석 완료")
        self.assertEqual(self.window.progress_label.text(), ui.REVALIDATION_MESSAGE)
        self.assertEqual(self.window.summary_state.text(), "")

    def test_about_dialog_shows_pyside6_lgpl_license_notice(self):
        with patch.object(QDialog, "exec", return_value=0) as mocked_exec:
            self.window.about_action.trigger()
        mocked_exec.assert_called_once()
        dialog = self.window.findChild(QDialog)
        self.assertIsNotNone(dialog)
        text = "\n".join(w.toPlainText() for w in dialog.findChildren(ui.QPlainTextEdit))
        self.assertIn("PySide6", text)
        self.assertIn("LGPL-3.0", text)


if __name__ == "__main__":
    unittest.main()
