import os
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QSettings
from PySide6.QtWidgets import QApplication, QMessageBox
from openpyxl import Workbook

import hapxell_main
import hapxell_core
from hapxell_core import ValidationWorker


class ValidationCancelButtonTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_cancel_during_base_read_does_not_start_submission_reads(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            base = root / "base.xlsx"
            submissions = [root / "first.xlsx", root / "second.xlsx"]
            for path in [base, *submissions]:
                path.touch()
            worker = ValidationWorker("union", base, submissions, 1, None)
            read_paths = []

            def cancel_after_base_read(path, *_args, **_kwargs):
                read_paths.append(path)
                worker.cancel()
                return object()

            with patch.object(hapxell_core, "load_sheet", side_effect=cancel_after_base_read):
                with self.assertRaises(InterruptedError):
                    worker._validate(time.perf_counter())
            self.assertEqual(read_paths, [base])

    def test_cancel_during_base_xml_scan_stops_before_excel_data_read(self):
        with tempfile.TemporaryDirectory() as folder:
            base = Path(folder) / "base.xlsx"
            workbook = Workbook()
            workbook.active.append(["ID", "값"])
            workbook.active.append([1, "데이터"])
            workbook.save(base)
            workbook.close()
            worker = ValidationWorker("union", base, [], 1, None)
            original_scan = hapxell_core._try_fast_scan_worksheet

            def cancel_as_scan_starts(*args):
                worker.cancel()
                return original_scan(*args)

            with patch.object(hapxell_core, "_try_fast_scan_worksheet", side_effect=cancel_as_scan_starts), patch.object(
                hapxell_core, "_read_raw_sheet_with_name"
            ) as read_data:
                with self.assertRaises(InterruptedError):
                    worker._validate(time.perf_counter())
                read_data.assert_not_called()

    def test_validate_button_cancels_and_restores_controls_after_worker_stops(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            base = root / "base.xlsx"
            submitted = root / "submitted.xlsx"
            base.touch()
            submitted.touch()
            settings = QSettings(str(root / "settings.ini"), QSettings.Format.IniFormat)

            def wait_for_cancel(worker, _started):
                deadline = time.monotonic() + 5
                while not worker._cancel.is_set() and time.monotonic() < deadline:
                    time.sleep(0.01)
                raise InterruptedError("사용자가 작업을 취소했습니다.")

            with patch.object(hapxell_main, "QSettings", return_value=settings), patch.object(
                hapxell_main.MainWindow, "_restore_settings", lambda self: None
            ), patch.object(ValidationWorker, "_validate", wait_for_cancel), patch.object(
                QMessageBox, "warning"
            ) as warning:
                window = hapxell_main.MainWindow()
                window.base_file_path = base
                window.file_model.set_records([submitted])
                window.start_validation()
                self.assertEqual(window.btn_validate.text(), "검증취소")
                self.assertTrue(window.btn_validate.isEnabled())
                self.assertFalse(window.radio_union.isEnabled())

                window.btn_validate.click()
                self.assertEqual(window.btn_validate.text(), "취소 중...")
                self.assertFalse(window.btn_validate.isEnabled())
                self.assertFalse(window.radio_union.isEnabled())

                deadline = time.monotonic() + 5
                while window._thread is not None and time.monotonic() < deadline:
                    self.app.processEvents()
                    time.sleep(0.01)
                self.assertIsNone(window._thread)
                self.assertEqual(window.btn_validate.text(), "파일검증")
                self.assertTrue(window.btn_validate.isEnabled())
                self.assertTrue(window.radio_union.isEnabled())
                self.assertFalse(window.btn_merge.isEnabled())
                self.assertIsNone(window.validation_result)
                self.assertEqual(window.progress_label.text(), "파일검증이 취소되었습니다.")
                warning.assert_not_called()
                window.deleteLater()

    def test_cancel_interrupts_chunked_file_stamp(self):
        import threading

        with tempfile.TemporaryDirectory() as folder:
            target = Path(folder) / "large.xlsx"
            target.write_bytes(b"0" * (5 * 1024 * 1024))
            cancel = threading.Event()
            reads = 0
            original_open = Path.open

            def counting_open(path_obj, *args, **kwargs):
                stream = original_open(path_obj, *args, **kwargs)
                if path_obj != target:
                    return stream

                class CountingStream:
                    def __init__(self, inner):
                        self._inner = inner

                    def read(self, size=-1):
                        nonlocal reads
                        reads += 1
                        if reads == 2:
                            cancel.set()
                        return self._inner.read(size)

                    def __enter__(self):
                        return self

                    def __exit__(self, *exc):
                        return self._inner.__exit__(*exc)

                return CountingStream(stream)

            token = hapxell_core._validation_cancel_event.set(cancel)
            try:
                with patch.object(Path, "open", counting_open):
                    with self.assertRaises(InterruptedError):
                        hapxell_core.file_stamp(target)
                self.assertEqual(reads, 2)
            finally:
                hapxell_core._validation_cancel_event.reset(token)


if __name__ == "__main__":
    unittest.main()
