import os
import tempfile
import time
import unittest
from unittest.mock import patch
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from openpyxl import Workbook
from PySide6.QtWidgets import QApplication, QLabel, QVBoxLayout, QWidget

import hapxell_core as core
import hapxell_main as main_ui


def _make_union_book(
    path: Path,
    rows: list[tuple[object, ...]],
    *,
    headers: tuple[str, ...] = ("IP", "담당자", "비고"),
    header_row: int = 2,
) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "데이터"
    ws["A1"] = "테스트 제목"
    for col_idx, header in enumerate(headers, start=1):
        ws.cell(header_row, col_idx, header)
    for row_offset, row_values in enumerate(rows, start=1):
        for col_idx, val in enumerate(row_values, start=1):
            ws.cell(header_row + row_offset, col_idx, val)
    wb.save(path)
    wb.close()


class AlreadyMergedGridTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls._app = QApplication.instance() or QApplication([])

    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.folder = Path(self._tmp.name)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_already_merged_warning_builds_row_preview_grid_with_header_and_rows(self) -> None:
        base = self.folder / "base.xlsx"
        submitted = self.folder / "submitted.xlsx"
        _make_union_book(
            base,
            [
                ("10.0.0.1", "홍길동", "기존", "base.xlsx"),
                ("10.0.0.2", "김철수", "신규", "submitted.xlsx"),
                ("10.0.0.3", "이영희", "추가", "  SUBMITTED.XLSX "),
            ],
            headers=("IP", "담당자", "비고", core.SOURCE_COLUMN),
            header_row=2,
        )
        _make_union_book(
            submitted,
            [("10.0.0.4", "박민수", "제출")],
            headers=("IP", "담당자", "비고"),
            header_row=2,
        )

        result = core.ValidationWorker("union", base, [submitted], 2, None)._validate(time.perf_counter())
        self.assertTrue(result.base_ok)
        self.assertFalse(result.error_paths)
        self.assertEqual(result.warning_paths, [submitted])

        issue = next(i for i in result.issues if i.item == "이미 병합한 파일")
        self.assertEqual(issue.view_type, "row_preview")
        self.assertEqual(issue.sheet_name, "데이터")
        self.assertEqual(issue.cell_address, "D2")

        payload = issue.diff_payload
        self.assertIsInstance(payload, dict)
        self.assertEqual(payload["problem_summary"], "원본 D2(출처파일명) 열에 'submitted.xlsx' 이미 있음")
        self.assertEqual(payload["total_count"], 2)
        self.assertEqual(payload["shown_count"], 2)
        self.assertEqual(payload["unit"], "행")
        self.assertEqual(payload["columns"][0], "원본 행")
        self.assertEqual(payload["columns"][-1], "출처파일명\n(D2)")
        self.assertEqual(payload["rows"][0][0], "4행")
        self.assertEqual(payload["rows"][0][-1], "submitted.xlsx")
        self.assertEqual(payload["rows"][1][0], "5행")
        self.assertEqual(payload["rows"][1][-1], "SUBMITTED.XLSX")

        source_col_idx = len(payload["columns"]) - 1
        self.assertEqual(payload["first_problem_col"], source_col_idx)
        self.assertEqual(
            payload["highlights"],
            [(0, source_col_idx, "warning"), (1, source_col_idx, "warning")],
        )

        table = main_ui.IssueGridTable(payload)
        self.assertEqual(table.rowCount(), 2)
        self.assertEqual(table.columnCount(), len(payload["columns"]))
        self.assertFalse(table.can_collapse())
        self.assertEqual(
            main_ui.MainWindow._issue_action_text(issue),
            "다시 추가하지 않으려면 이 제출 파일의 체크를 해제하세요. 그대로 병합하면 데이터가 중복됩니다.",
        )

    def test_already_merged_grid_caps_preview_at_five_rows_without_toggle(self) -> None:
        base = self.folder / "base_many.xlsx"
        submitted = self.folder / "pc_001.xlsx"
        base_rows = [
            (f"10.0.1.{i}", f"사용자{i}", "메모", "pc_001.xlsx")
            for i in range(1, 13)
        ]
        _make_union_book(
            base,
            base_rows,
            headers=("IP", "담당자", "비고", core.SOURCE_COLUMN),
            header_row=3,
        )
        _make_union_book(
            submitted,
            [("10.0.2.1", "신규", "제출")],
            headers=("IP", "담당자", "비고"),
            header_row=3,
        )

        result = core.ValidationWorker("union", base, [submitted], 3, None)._validate(time.perf_counter())
        issue = next(i for i in result.issues if i.item == "이미 병합한 파일")
        payload = issue.diff_payload
        self.assertEqual(payload["total_count"], 12)
        self.assertEqual(core._MAX_ISSUE_PREVIEW_ROWS, 5)
        self.assertEqual(payload["shown_count"], 5)
        self.assertEqual(payload["columns"][-1], "출처파일명\n(D3)")
        self.assertEqual(payload["rows"][0][0], "4행")

        table = main_ui.IssueGridTable(payload)
        self.assertFalse(table.can_collapse())
        self.assertEqual(table.rowCount(), 5)
        self.assertEqual(table.visible_row_count(), 5)

    def test_format_elapsed_matches_progress_bar_format(self) -> None:
        self.assertEqual(main_ui._format_elapsed(0.4), "0초")
        self.assertEqual(main_ui._format_elapsed(45.9), "45초")
        self.assertEqual(main_ui._format_elapsed(90.86), "1분 30초")
        self.assertEqual(main_ui._format_elapsed(125.08), "2분 05초")

    def test_union_validation_does_not_rehash_base_file_per_submitted_file(self) -> None:
        base = self.folder / "base_fmt.xlsx"
        subs = [self.folder / f"sub_{i}.xlsx" for i in range(1, 4)]
        _make_union_book(base, [("10.0.0.1", "홍길동", "기존")], header_row=2)
        for idx, sub in enumerate(subs, start=1):
            _make_union_book(sub, [(f"10.0.0.{idx + 1}", f"담당{idx}", "제출")], header_row=2)

        base_resolved = base.resolve()
        base_stamp_calls = 0
        orig_file_stamp = core.file_stamp

        def _counting_stamp(path: Path):
            nonlocal base_stamp_calls
            if Path(path).resolve() == base_resolved:
                base_stamp_calls += 1
            return orig_file_stamp(path)

        base_format_calls = 0
        orig_special = core._special_cell_format_categories

        def _counting_special(path: Path, stamp=None):
            nonlocal base_format_calls
            if Path(path).resolve() == base_resolved:
                base_format_calls += 1
            return orig_special(path, stamp)

        with patch.object(core, "file_stamp", side_effect=_counting_stamp):
            result_one = core.ValidationWorker("union", base, subs[:1], 2, None)._validate(time.perf_counter())
        calls_for_one = base_stamp_calls

        base_stamp_calls = 0
        with patch.object(core, "file_stamp", side_effect=_counting_stamp), patch.object(
            core, "_special_cell_format_categories", side_effect=_counting_special
        ):
            result_three = core.ValidationWorker("union", base, subs, 2, None)._validate(time.perf_counter())
        calls_for_three = base_stamp_calls

        self.assertTrue(result_one.base_ok)
        self.assertTrue(result_three.base_ok)
        self.assertLessEqual(calls_for_three, calls_for_one)
        self.assertEqual(base_format_calls, 1)

    def test_uncached_formula_issue_reports_full_count_beyond_20_cells(self) -> None:
        base = self.folder / "base_ok.xlsx"
        submitted = self.folder / "sub_formula.xlsx"
        _make_union_book(base, [("10.0.0.1", "홍길동", "기존")], header_row=2)

        wb = Workbook()
        ws = wb.active
        ws.title = "데이터"
        ws["A1"] = "테스트 제목"
        for col_idx, header in enumerate(("IP", "담당자", "비고"), start=1):
            ws.cell(2, col_idx, header)
        for row_idx in range(3, 28):  # 25 uncached formula cells
            ws.cell(row_idx, 1, f"10.0.0.{row_idx}")
            ws.cell(row_idx, 2, "=A1")
            ws.cell(row_idx, 3, "메모")
        wb.save(submitted)
        wb.close()

        result = core.ValidationWorker("union", base, [submitted], 2, None)._validate(time.perf_counter())
        issue = next(i for i in result.issues if i.item == "수식 계산 결과 없음")
        self.assertEqual(issue.diff_payload["total_count"], 25)
        self.assertEqual(issue.diff_payload["shown_count"], 5)
        self.assertIn("외 5셀", issue.detail)

    def test_title_diff_shows_badge_when_more_than_5_title_rows_differ(self) -> None:
        base = self.folder / "base_title.xlsx"
        submitted = self.folder / "sub_title.xlsx"

        def _make_multi_title_book(path: Path, prefix: str) -> None:
            wb = Workbook()
            ws = wb.active
            ws.title = "데이터"
            for r in range(1, 7):
                ws.cell(r, 1, f"{prefix}-제목{r}")
            for col_idx, header in enumerate(("IP", "담당자", "비고"), start=1):
                ws.cell(7, col_idx, header)
            ws.cell(8, 1, "10.0.0.1")
            ws.cell(8, 2, "홍길동")
            ws.cell(8, 3, "메모")
            wb.save(path)
            wb.close()

        _make_multi_title_book(base, "원본")
        _make_multi_title_book(submitted, "제출")

        result = core.ValidationWorker("union", base, [submitted], 7, None)._validate(time.perf_counter())
        issue = next(i for i in result.issues if i.item == "제목 영역 차이")
        self.assertEqual(issue.view_type, "title_diff")
        self.assertEqual(issue.diff_payload["total_count"], 6)
        self.assertEqual(issue.diff_payload["shown_count"], 5)

        host = QWidget()
        layout = QVBoxLayout(host)

        class _DummyHost:
            issue_layout = layout

            @staticmethod
            def _issue_action_text(item: core.ValidationIssue) -> str:
                return main_ui.MainWindow._issue_action_text(item)

        main_ui.MainWindow._add_issue_card(_DummyHost(), issue)
        labels = [lbl.text() for lbl in host.findChildren(QLabel)]
        self.assertTrue(any("제목 차이 총 6행 중 상위 5행 미리보기" in text for text in labels))

    def test_decimal_number_format_with_integer_values_does_not_false_warn(self) -> None:
        base = self.folder / "base_decimal_fmt.xlsx"
        submitted = self.folder / "sub_decimal_fmt.xlsx"

        def _make_amount_book(path: Path, amounts: list[object]) -> None:
            wb = Workbook()
            ws = wb.active
            ws.title = "데이터"
            ws.append(["사번", "이름", "금액"])
            for idx, amt in enumerate(amounts, start=1):
                row_num = idx + 1
                ws.cell(row_num, 1, f"00{idx}")
                ws.cell(row_num, 2, f"사용자{idx}")
                cell = ws.cell(row_num, 3, amt)
                cell.number_format = "#,##0.00"
            wb.save(path)
            wb.close()

        _make_amount_book(base, [1000, 0])
        _make_amount_book(submitted, [1250.5])

        result = core.ValidationWorker("union", base, [submitted], 1, None)._validate(time.perf_counter())
        self.assertFalse(any(i.item == "열의 숫자 표기 차이" for i in result.issues))

    def test_special_cell_format_categories_supports_xls_via_compatible_path(self) -> None:
        from contextlib import contextmanager

        fake_xls = self.folder / "sample.xls"
        fake_xls.write_bytes(b"xls-placeholder")
        converted_xlsx = self.folder / "converted.xlsx"

        wb = Workbook()
        ws = wb.active
        ws.append(["사번", "금액"])
        ws.cell(2, 1, "001")
        amt = ws.cell(2, 2, 1000)
        amt.number_format = "#,##0.00"
        wb.save(converted_xlsx)
        wb.close()

        @contextmanager
        def _fake_compatible(path: Path):
            yield converted_xlsx if Path(path) == fake_xls else path

        with patch.object(core, "xlsx_compatible_path", side_effect=_fake_compatible):
            cats = core._special_cell_format_categories(fake_xls)

        self.assertEqual(cats.get((2, 2)), "소수 숫자")

    def test_merge_failure_stops_progress_animation_and_shows_error_card(self) -> None:
        win = main_ui.MainWindow()
        try:
            win.base_file_path = self.folder / "원본.xls"
            win._begin_progress("결과 파일 교체 중…")
            win._progress_updated(99, "결과 파일 교체 중…")
            win._progress_updated(-1, "결과 파일 교체 중…")
            win._worker = core.MergeWorker(
                core.ValidationResult("union", win.base_file_path, 1, (), [], None, {}, {}, [], {}, 0.1, True),
                [],
                win.base_file_path,
            )
            with patch.object(main_ui.QMessageBox, "warning") as mock_warn:
                win._work_failed("원본.xls 파일이 다른 프로그램에서 열려 있어 저장할 수 없습니다.")
            mock_warn.assert_called_once()

            self.assertEqual(win.progress.maximum(), 100)
            self.assertEqual(win.progress.value(), 99)
            self.assertIn("#dc2626", win.progress.styleSheet())
            self.assertIsNotNone(win._merge_error_issue)
            labels = [lbl.text() for lbl in win.issue_container.findChildren(QLabel)]
            self.assertTrue(any("병합 실패" in text for text in labels))
            self.assertTrue(any("열려 있어 저장할 수 없습니다" in text for text in labels))

            win._begin_progress("다시 시작")
            self.assertEqual(win.progress.styleSheet(), "")
            self.assertIsNone(win._merge_error_issue)
            win._stop_progress(cancelled=True)
        finally:
            win.close()


if __name__ == "__main__":
    unittest.main()
