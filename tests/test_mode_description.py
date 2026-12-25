import os
import unittest
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QPoint, Qt
from PySide6.QtWidgets import QApplication, QMessageBox, QScrollBar, QStyle, QStyleOptionSlider

from hapxell_core import FileValidation, ValidationIssue, ValidationResult
from hapxell_main import KeyScrollBar, MainWindow


class ModeDescriptionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_validation_summary_hint_follows_warning_and_error_results(self):
        with patch.object(MainWindow, "_restore_settings", lambda self: None), patch.object(
            QMessageBox, "information"
        ), patch.object(QMessageBox, "warning"):
            window = MainWindow()
            window.resize(1500, 780)
            window.show()
            self.app.processEvents()
            self.assertFalse(window.summary_hint.isVisible())
            self.assertEqual(window.summary_hint.full_text, "검증결과를 확인하시려면 해당 행을 클릭하세요!")

            submitted = Path("submitted.xlsx").resolve()
            for severity, expected_visible in ((None, False), ("경고", True), ("오류", True)):
                issues = ([ValidationIssue(severity, submitted.name, "검증 항목", "내용")]
                          if severity else [])
                result = ValidationResult(
                    "union", Path("base.xlsx"), 1, (), [submitted], None, {},
                    {str(submitted): FileValidation(submitted, issues=issues)},
                    issues, {}, 0.02, True, output_rows=1, output_columns=1,
                )
                window._validation_completed(result)
                self.app.processEvents()
                self.assertEqual(window.summary_hint.isVisible(), expected_visible)
                if expected_visible:
                    self.assertEqual(window.summary_hint.text(), window.summary_hint.full_text)
                    gap = window.summary_hint.x() - (
                        window.summary_parts[-1].x() + window.summary_parts[-1].width()
                    )
                    self.assertGreaterEqual(gap, 0)
                    self.assertLess(gap, window.fontMetrics().horizontalAdvance("가나다라마바"))

            window._set_summary("검증 전", ["선택 1개"])
            self.assertFalse(window.summary_hint.isVisible())
            window.close()

    def test_result_path_menu_replaces_grid_footer_and_keeps_detail_buttons(self):
        with patch.object(MainWindow, "_restore_settings", lambda self: None):
            window = MainWindow()
            window.resize(1200, 780)
            window.show()
            self.app.processEvents()
            self.assertFalse(hasattr(window, "output_path_row"))
            self.assertFalse(window.btn_output_path.isEnabled())
            self.assertTrue(window.btn_full_record.isVisible())
            self.assertTrue(window.btn_save_log.isVisible())
            output_button_pos = window.btn_output_path.mapTo(window, QPoint(0, 0))
            save_button_pos = window.btn_save_log.mapTo(window, QPoint(0, 0))
            self.assertEqual(output_button_pos.y(), save_button_pos.y())
            self.assertGreaterEqual(
                output_button_pos.x() - (save_button_pos.x() + window.btn_save_log.width()), 12
            )
            self.assertLess(
                output_button_pos.y() - window.btn_output_path.parentWidget().parentWidget().mapTo(window, QPoint(0, 0)).y(),
                window.fontMetrics().height() + 12,
            )
            self.assertEqual(
                [action.text() for action in window.output_path_menu.actions()[2:]],
                ["경로 복사", "폴더 열기"],
            )

            path = Path("result.xlsx")
            window._set_output_path(path)
            self.assertTrue(window.btn_output_path.isEnabled())
            self.assertEqual(window.output_path_field.text(), str(path))
            window._show_output_path_menu()
            self.app.processEvents()
            self.assertTrue(window.output_path_menu.isVisible())
            button_bottom = window.btn_save_log.mapToGlobal(QPoint(0, window.btn_save_log.height())).y()
            self.assertGreater(window.output_path_menu.pos().y(), button_bottom)
            window.copy_output_path_action.trigger()
            self.assertEqual(self.app.clipboard().text(), str(path))
            window._set_output_path(None)
            self.assertFalse(window.btn_output_path.isEnabled())
            self.assertFalse(window.output_path_menu.isVisible())
            window.close()

    def test_description_follows_merge_mode_and_keeps_option_alignment(self):
        with patch.object(MainWindow, "_restore_settings", lambda self: None):
            window = MainWindow()
        window.resize(880, 780)
        window.show()
        self.app.processEvents()

        union_text = "원본파일 또는 새 파일에 제출파일의 행을 상하로 합칩니다."
        left_text = "원본파일의 왼쪽 기준항목과 일치하는 제출파일의 데이터를 찾아, 기준항목 오른쪽에 채웁니다."
        self.assertEqual(window.mode_description.text(), union_text)
        self.assertEqual(window.mode_description.toolTip(), "")
        self.assertIn("background: transparent", window.mode_description.styleSheet())
        self.assertIn("border: 1px solid #8f8f8f", window.mode_description.styleSheet())

        window.radio_left.setChecked(True)
        self.app.processEvents()
        self.assertTrue(window.mode_description.text().endswith("..."))
        self.assertTrue(left_text.startswith(window.mode_description.text()[:-3]))
        self.assertEqual(window.mode_description.toolTip(), left_text)
        self.assertEqual(
            window.radio_left.mapTo(window, QPoint(0, 0)).x(),
            window.radio_new.mapTo(window, QPoint(0, 0)).x(),
        )
        self.assertGreater(
            window.mode_description.mapTo(window, QPoint(0, 0)).x(),
            window.radio_left.mapTo(window, QPoint(0, 0)).x() + window.radio_left.width(),
        )
        window.resize(1600, 780)
        self.app.processEvents()
        self.assertEqual(window.mode_description.text(), left_text)
        window.radio_union.setChecked(True)
        self.assertEqual(window.mode_description.text(), union_text)
        window.close()

    def test_compact_summary_bar_and_key_scrollbar_sits_above_bottom_border(self):
        with patch.object(MainWindow, "_restore_settings", lambda self: None), patch.object(
            MainWindow, "_start_base_inspection"
        ):
            window = MainWindow()
            window.resize(1200, 780)
            window.show()
            window.radio_left.setChecked(True)
            window.key_table.set_headers([f"항목 {number}" for number in range(20)])
            self.app.processEvents()

            self.assertFalse(hasattr(window, "merge_description_label"))
            self.assertIs(window.centralWidget().layout().itemAt(2).widget(), window.summary_bar)
            self.assertEqual(window.summary_bar.height(), max(28, window.fontMetrics().height() + 6))
            table_bottom = window.key_table.mapTo(window, QPoint(0, 0)).y() + window.key_table.height()
            scrollbar_bottom = window.key_scrollbar.mapTo(window, QPoint(0, 0)).y() + window.key_scrollbar.height()
            self.assertGreaterEqual(table_bottom - scrollbar_bottom, 4)
            self.assertEqual(window.key_scrollbar.width(), 210)
            self.assertEqual(
                window.key_scrollbar.mapTo(window, QPoint(0, 0)).y()
                - window.key_scrollbar.parentWidget().mapTo(window, QPoint(0, 0)).y(),
                2,
            )
            window.close()

    def test_key_scrollbar_darkens_only_the_native_handle(self):
        bars = []
        for bar_type in (QScrollBar, KeyScrollBar):
            bar = bar_type(Qt.Orientation.Horizontal)
            bar.setFixedSize(210, 18)
            bar.setRange(0, 100)
            bar.setPageStep(80)
            bar.show()
            bars.append(bar)
        self.app.processEvents()

        images = []
        handle_rects = []
        for bar in bars:
            option = QStyleOptionSlider()
            bar.initStyleOption(option)
            handle_rects.append(bar.style().subControlRect(
                QStyle.ComplexControl.CC_ScrollBar, option,
                QStyle.SubControl.SC_ScrollBarSlider, bar,
            ))
            images.append(bar.grab().toImage())
        self.assertEqual(handle_rects[0], handle_rects[1])
        center = handle_rects[0].center()
        self.assertLess(images[1].pixelColor(center).lightness(), images[0].pixelColor(center).lightness())
        self.assertEqual(images[1].pixelColor(2, 9), images[0].pixelColor(2, 9))
        for bar in bars:
            bar.close()

    def test_checkbox_header_border_aligns_with_data_grid(self):
        with patch.object(MainWindow, "_restore_settings", lambda self: None):
            window = MainWindow()
        window.file_model.set_records([Path("first.xlsx"), Path("second.xlsx")])
        window.resize(880, 780)
        window.show()
        self.app.processEvents()

        header = window.table.horizontalHeader()
        viewport = window.table.viewport()
        boundary_x = viewport.mapTo(window, QPoint(0, 0)).x() + header.sectionSize(0) - 1
        header_y = header.viewport().mapTo(window, QPoint(0, 0)).y() + header.height() // 2
        data_y = viewport.mapTo(window, QPoint(0, 0)).y() + window.table.verticalHeader().defaultSectionSize() // 2
        image = window.grab().toImage()
        self.assertEqual(image.pixelColor(boundary_x, header_y).name(), "#c8c8c8")
        self.assertEqual(image.pixelColor(boundary_x, data_y).name(), "#c8c8c8")
        window.close()


if __name__ == "__main__":
    unittest.main()
