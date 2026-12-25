"""Regression checks for cleanup of HapXell-owned Excel automation instances."""

import unittest
import threading
from contextlib import ExitStack
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch

import win32con
import win32event
import pandas as pd

from hapxell_core import (
    _ExcelComSession, _convert_xls_with_excel, _write_frame_to_original_excel,
)


class ExcelComSessionTests(unittest.TestCase):
    def setUp(self):
        self.stack = ExitStack()
        self.addCleanup(self.stack.close)
        self.excel = Mock()
        self.excel.Hwnd = 123
        self.book = Mock()
        self.excel.Workbooks.Open.return_value = self.book
        self.handle = Mock()
        self.dispatch = self.stack.enter_context(
            patch("win32com.client.DispatchEx", return_value=self.excel)
        )
        self.initialize = self.stack.enter_context(patch("pythoncom.CoInitialize"))
        self.uninitialize = self.stack.enter_context(patch("pythoncom.CoUninitialize"))
        self.window_pid = self.stack.enter_context(
            patch("win32process.GetWindowThreadProcessId", return_value=(1, 4242))
        )
        self.existing_pids = self.stack.enter_context(
            patch("win32process.EnumProcesses", return_value=())
        )
        self.open_process = self.stack.enter_context(
            patch("win32api.OpenProcess", return_value=self.handle)
        )
        self.wait = self.stack.enter_context(
            patch("win32event.WaitForSingleObject", return_value=win32event.WAIT_OBJECT_0)
        )
        self.terminate = self.stack.enter_context(patch("win32process.TerminateProcess"))

    def test_normal_exit_closes_workbook_without_terminating_process(self):
        with _ExcelComSession() as session:
            book = session.open_workbook(Path("input.xls"), ReadOnly=True)
            session.close_workbook(book)
            book = None

        self.dispatch.assert_called_once_with("Excel.Application")
        self.open_process.assert_called_once_with(
            win32con.SYNCHRONIZE | win32con.PROCESS_TERMINATE, False, 4242
        )
        self.book.Close.assert_called_once_with(SaveChanges=False)
        self.excel.Quit.assert_called_once_with()
        self.terminate.assert_not_called()
        self.handle.Close.assert_called_once_with()
        self.uninitialize.assert_called_once_with()

    def test_only_owned_process_handle_is_terminated_after_timeout(self):
        self.wait.side_effect = [win32event.WAIT_TIMEOUT, win32event.WAIT_OBJECT_0]
        with _ExcelComSession():
            pass

        self.terminate.assert_called_once_with(self.handle, 1)
        self.assertEqual(self.wait.call_count, 2)
        self.handle.Close.assert_called_once_with()

    def test_failed_quit_still_reaps_only_owned_process(self):
        self.excel.Quit.side_effect = RuntimeError("Excel did not quit")
        self.wait.side_effect = [win32event.WAIT_TIMEOUT, win32event.WAIT_OBJECT_0]
        with self.assertLogs("hapxell_core", level="WARNING"):
            with _ExcelComSession():
                pass

        self.terminate.assert_called_once_with(self.handle, 1)
        self.uninitialize.assert_called_once_with()

    def test_missing_pid_never_forces_any_process_to_exit(self):
        self.window_pid.side_effect = RuntimeError("no hwnd")
        with self.assertLogs("hapxell_core", level="WARNING"):
            with _ExcelComSession():
                pass

        self.open_process.assert_not_called()
        self.terminate.assert_not_called()
        self.excel.Quit.assert_called_once_with()
        self.uninitialize.assert_called_once_with()

    def test_existing_excel_pid_is_never_quit_or_terminated(self):
        self.existing_pids.return_value = (4242,)
        with self.assertRaisesRegex(RuntimeError, "기존 Excel"):
            with _ExcelComSession():
                pass

        self.open_process.assert_not_called()
        self.excel.Quit.assert_not_called()
        self.terminate.assert_not_called()
        self.uninitialize.assert_called_once_with()

    def test_process_inventory_failure_disables_forced_termination(self):
        self.existing_pids.side_effect = RuntimeError("enumeration failed")
        with self.assertLogs("hapxell_core", level="WARNING"):
            with _ExcelComSession():
                pass

        self.open_process.assert_not_called()
        self.excel.Quit.assert_called_once_with()
        self.terminate.assert_not_called()

    def test_process_handle_failure_disables_forced_termination(self):
        self.open_process.side_effect = RuntimeError("access denied")
        with self.assertLogs("hapxell_core", level="WARNING"):
            with _ExcelComSession():
                pass

        self.excel.Quit.assert_called_once_with()
        self.terminate.assert_not_called()

    def test_operation_error_closes_open_book_and_quits(self):
        with self.assertRaisesRegex(ValueError, "failure"):
            with _ExcelComSession() as session:
                session.open_workbook(Path("input.xls"))
                raise ValueError("failure")

        self.book.Close.assert_called_once_with(SaveChanges=False)
        self.excel.Quit.assert_called_once_with()
        self.terminate.assert_not_called()
        self.uninitialize.assert_called_once_with()

    def test_dispatch_failure_balances_com_initialization(self):
        self.dispatch.side_effect = RuntimeError("dispatch failed")
        with self.assertRaisesRegex(RuntimeError, "dispatch failed"):
            with _ExcelComSession():
                pass

        self.open_process.assert_not_called()
        self.terminate.assert_not_called()
        self.uninitialize.assert_called_once_with()

    def test_xls_conversion_uses_session_and_closes_workbook(self):
        with TemporaryDirectory() as folder:
            source = Path(folder) / "input.xls"
            destination = Path(folder) / "output.xlsx"
            _convert_xls_with_excel(source, destination)

            self.excel.Workbooks.Open.assert_called_once_with(
                str(source.resolve()), UpdateLinks=0, ReadOnly=True,
                IgnoreReadOnlyRecommended=True,
            )
            self.book.SaveAs.assert_called_once_with(str(destination.resolve()), FileFormat=51)
            self.book.Close.assert_called_once_with(SaveChanges=False)
            self.excel.Quit.assert_called_once_with()
            self.terminate.assert_not_called()

    def test_xls_output_closes_all_owned_workbooks_before_quit(self):
        original, generated, checked = Mock(), Mock(), Mock()
        checked.FileFormat = 56
        self.excel.Workbooks.Open.side_effect = [original, generated, checked]
        result = Mock()
        result.mode = "union"
        result.header_row = 2
        result.normal_paths = []
        result.base_sheet.active_rows.return_value = pd.Series([False])
        frame = pd.DataFrame({"ID": ["001"]})

        with TemporaryDirectory() as folder:
            result.base_path = Path(folder) / "base.xls"
            with patch("hapxell_core._write_frame_to_template"), patch(
                "hapxell_core.validation_files_current", return_value=True
            ), patch("hapxell_core._commit_output") as commit:
                _write_frame_to_original_excel(
                    result, frame, threading.Event(), lambda *_: None, {},
                    output_path=result.base_path, expected_output=None,
                )

        self.assertEqual(self.excel.Workbooks.Open.call_count, 3)
        for book in (original, generated, checked):
            book.Close.assert_called_once_with(SaveChanges=False)
        self.excel.Quit.assert_called_once_with()
        self.terminate.assert_not_called()
        commit.assert_called_once()


if __name__ == "__main__":
    unittest.main()
