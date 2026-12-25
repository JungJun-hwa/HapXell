"""ExcelMerge UI. 실행: python HapXell_main.py

변경 이력: Excel 행 한도를 넘는 CSV는 병합 결과와 표시 한도를 한 창에 안내함.
진행률과 소요시간 사이를 12px로 고정함. 진행률을 계산할 수 없을 때는 직전 수치(시작 시 0%)를 표시한다.
사용 안내: 움직이는 막대는 처리 중임을 나타내고, 백분율은 현재 단계에서 처리한 파일 또는 행의 비율이다.
원본 선택 후 300ms 동안 변경이 없으면 헤더와 필요한 기준 항목만 미리 확인함.
사용 안내: 마지막 데이터 행은 파일검증 후 표시된다. 기준 항목은 표본으로 추천하고 전체 데이터에서 검증한다.
Excel 행 한도를 넘는 CSV의 결과 열기에 메모장과 저장 폴더 선택을 추가함.
저장 위치와 확장자를 바꿔도 파일검증 결과를 유지함.
사용 안내: .xlsx 행 한도 초과 시 ‘예’를 누르면 ‘새 파일에 생성’과 .csv를 선택하고 다시 검증한다.
CSV 검증이 끝나면 결과를 확인한 뒤 ‘병합하기’를 눌러 저장한다.
원본에 병합한 뒤에도 진행 표시줄의 완료 문구를 유지함.
폴더 새로 고침 시 원본 목록 갱신, 종료 대기, 명시적 취소 분류,
병합 직전 재검증, 로그 크기 조절 및 작업 스레드 연결 공통화,
제출 파일 그리드 헤더에 선택 수 / 전체 수 표시, 그리드 위 안내 라벨 및 그리드 툴팁 제거,
병합 설정에서 원본 파일을 첫 번째 행으로 배치, 기준 항목 스크롤바를 오른쪽 한 줄에 배치,
옵션 버튼 시작점을 맞추고 기준 항목 행과 열 간격을 줄여 스크롤바 너비를 정리,
기준 항목 셀과 바깥 테두리의 아래 경계선을 맞춤,
병합 설정 네 행의 세로 간격과 오른쪽 끝을 정렬,
좌우 병합 선택 시 기준 항목 갱신 및 항목 길이에 따른 열 너비 적용,
원본 선택 변경 시 제출 파일 목록의 변경 행만 갱신하고 분석 중 설정 컨트롤의 깜박임을 줄임,
병합 방식 오른쪽에 선택한 방식의 설명을 화면 배경과 회색 테두리로 표시하고 좁은 창에서는 말줄임.
기준 항목 스크롤바는 기본 화살표와 이동 범위를 유지하면서 손잡이 대비를 높임.
폴더 새로고침은 기존 제출 파일의 체크 상태를 유지하고 새 파일만 기본 선택함.
원본 파일 선택을 변경하면 제출 파일 목록의 모든 행을 기본 선택함.
새 파일 확장자 선택과 형식별 검증을 지원하고, 원본 형식 선택 시 확장자 콤보를 비활성화함.
CSV를 취합 폴더와 원본 파일 드롭에서 받아들이고, 병합 중 병합하기 버튼을 취소 버튼으로 전환함.
사용 안내: 로그 경계선을 끌어 높이를 조절하고, 기준 항목에 마우스를 올려
전체 이름을 확인한다. 제출 파일 헤더에서 선택 수 / 전체 수를 확인할 수 있다.
원본 파일을 빠르게 바꿔 선택해도 마지막으로 선택한 파일의 분석 결과가 표시된다.
취소 버튼은 원본과 같이 숨겨 두며 레이아웃에 넣지 않는다.
"""
from __future__ import annotations

import os
import subprocess
import sys
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from PySide6.QtCore import QAbstractTableModel, QEvent, QModelIndex, QPoint, QRect, QSize, QSettings, QThread, QTimer, Qt, QUrl, Signal, Slot
from PySide6.QtGui import QColor, QDesktopServices, QIcon, QMouseEvent, QPainter, QPen
from PySide6.QtWidgets import (
    QAbstractItemView, QApplication, QButtonGroup, QComboBox, QDialog, QFileDialog, QFrame, QGroupBox,
    QGridLayout, QHBoxLayout, QHeaderView, QLabel, QLineEdit, QMainWindow, QMenu, QMessageBox, QScrollBar,
    QPlainTextEdit, QProgressBar, QPushButton, QRadioButton, QSizePolicy, QStyle, QSplitter,
    QStyledItemDelegate, QStyleOptionButton, QStyleOptionSlider, QStyleOptionViewItem, QTableView, QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget,
)

from app_version import APP_VERSION
from HapXell_Core import (
    BaseInspection, BaseInspectionWorker, FileStamp, FileValidation, MergeSummary,
    MergeWorker, ValidationIssue, ValidationResult, ValidationWorker,
    EXCEL_MAX_ROWS, OUTPUT_SUFFIXES, SUPPORTED_SUFFIXES, discover_excel_files, destination_stamp, file_stamp, result_path_for, validation_files_current,
)


APP_NAME = "HapXell"
ORGANIZATION_NAME = "JungJun-hwa"
FILE_CHANGED_REVALIDATION_MESSAGE = (
    "검증 후 원본 파일 또는 제출 파일이 변경되었습니다. 파일검증을 다시 실행하십시오."
)


@dataclass
class FileRecord:
    path: Path
    checked: bool = True
    size: int = 0
    modified: str = "-"
    stamp: FileStamp | None = None
    row_count: int | str = "-"
    status: str = "대기"


class BaseFileComboBox(QComboBox):
    fileDropped = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)

    @staticmethod
    def _excel_path(event) -> Path | None:
        urls = event.mimeData().urls()
        if len(urls) != 1 or not urls[0].isLocalFile():
            return None
        path = Path(urls[0].toLocalFile()).resolve()
        return path if path.suffix.lower() in SUPPORTED_SUFFIXES and path.is_file() else None

    def dragEnterEvent(self, event) -> None:
        if self._excel_path(event):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event) -> None:
        if self._excel_path(event):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event) -> None:
        path = self._excel_path(event)
        if path is None:
            event.ignore()
            return
        event.acceptProposedAction()
        self.fileDropped.emit(str(path))


class FileTableModel(QAbstractTableModel):
    checkedChanged = Signal()
    FILE_NAME_COLUMN = 1
    HEADERS = ("", "제출 파일", "수정일시", "크기", "행 수", "검증결과")

    def __init__(self, parent=None):
        super().__init__(parent)
        self.records: list[FileRecord] = []

    def rowCount(self, parent=QModelIndex()) -> int:
        return 0 if parent.isValid() else len(self.records)

    def columnCount(self, parent=QModelIndex()) -> int:
        return 0 if parent.isValid() else len(self.HEADERS)

    def data(self, index: QModelIndex, role=Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None
        record = self.records[index.row()]
        column = index.column()
        if role == Qt.ItemDataRole.CheckStateRole and column == 0:
            return Qt.CheckState.Checked if record.checked else Qt.CheckState.Unchecked
        if role == Qt.ItemDataRole.DisplayRole:
            row_count = record.row_count
            values = (
                "", record.path.name, record.modified, self.format_size(record.size),
                f"{row_count:,}" if isinstance(row_count, int) else row_count, record.status,
            )
            return values[column]
        if role == Qt.ItemDataRole.UserRole:
            return str(record.path)
        if role == Qt.ItemDataRole.ForegroundRole and column == 5:
            if record.status.startswith("오류"):
                return QColor("#b42318")
            if "경고" in record.status:
                return QColor("#b35c00")
            if record.status == "정상":
                return QColor("#067647")
        if role == Qt.ItemDataRole.TextAlignmentRole and column in (0, 2, 3, 4):
            return Qt.AlignmentFlag.AlignCenter
        return None

    def headerData(self, section, orientation, role=Qt.ItemDataRole.DisplayRole):
        if orientation == Qt.Orientation.Horizontal and role == Qt.ItemDataRole.DisplayRole:
            return self.HEADERS[section]
        if orientation == Qt.Orientation.Vertical and role == Qt.ItemDataRole.DisplayRole:
            return str(section + 1)
        return None

    def flags(self, index: QModelIndex):
        flags = Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable
        if index.isValid() and index.column() == 0:
            flags |= Qt.ItemFlag.ItemIsUserCheckable
        return flags

    def setData(self, index: QModelIndex, value, role=Qt.ItemDataRole.EditRole) -> bool:
        if not index.isValid() or index.column() != 0 or role != Qt.ItemDataRole.CheckStateRole:
            return False
        self.records[index.row()].checked = value in (Qt.CheckState.Checked, Qt.CheckState.Checked.value)
        self.dataChanged.emit(index, index, [Qt.ItemDataRole.CheckStateRole])
        self.headerDataChanged.emit(Qt.Orientation.Horizontal, 0, 0)
        self.checkedChanged.emit()
        return True

    @staticmethod
    def _new_record(path: Path) -> FileRecord:
        try:
            stat = path.stat()
            stamp = FileStamp(stat.st_size, stat.st_mtime_ns)
            modified = datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M")
            return FileRecord(path, True, stamp.size, modified, stamp)
        except OSError:
            return FileRecord(path, True, 0, "-", None, "-", "오류: 파일 정보")

    def set_records(
        self, paths: list[Path], *, base_change: bool = False, preserve_checks: bool = False
    ) -> None:
        old_paths = [record.path for record in self.records]
        old_set, new_set = set(old_paths), set(paths)
        shared_order = [path for path in old_paths if path in new_set] == [
            path for path in paths if path in old_set
        ]
        if base_change and shared_order and len(old_set ^ new_set) <= 2:
            for row in range(len(self.records) - 1, -1, -1):
                if self.records[row].path not in new_set:
                    self.beginRemoveRows(QModelIndex(), row, row)
                    self.records.pop(row)
                    self.endRemoveRows()
            for row, path in enumerate(paths):
                if row >= len(self.records) or self.records[row].path != path:
                    self.beginInsertRows(QModelIndex(), row, row)
                    self.records.insert(row, self._new_record(path))
                    self.endInsertRows()
            changed_checks = [row for row, record in enumerate(self.records) if not record.checked]
            for row in changed_checks:
                self.records[row].checked = True
            if changed_checks:
                self.dataChanged.emit(
                    self.index(min(changed_checks), 0), self.index(max(changed_checks), 0),
                    [Qt.ItemDataRole.CheckStateRole],
                )
        else:
            previous_checks = (
                {record.path: record.checked for record in self.records}
                if preserve_checks and not base_change else {}
            )
            self.beginResetModel()
            self.records = [self._new_record(path) for path in paths]
            for record in self.records:
                record.checked = previous_checks.get(record.path, True)
            self.endResetModel()
        self.headerDataChanged.emit(Qt.Orientation.Horizontal, 0, 0)
        self.checkedChanged.emit()

    def checked_paths(self) -> list[Path]:
        return [record.path for record in self.records if record.checked]

    def set_all_checked(self, checked: bool) -> None:
        if not self.records:
            return
        for record in self.records:
            record.checked = checked
        self.dataChanged.emit(self.index(0, 0), self.index(len(self.records) - 1, 0), [Qt.ItemDataRole.CheckStateRole])
        self.headerDataChanged.emit(Qt.Orientation.Horizontal, 0, 0)
        self.checkedChanged.emit()

    def aggregate_check_state(self) -> Qt.CheckState:
        if not self.records or not any(record.checked for record in self.records):
            return Qt.CheckState.Unchecked
        if all(record.checked for record in self.records):
            return Qt.CheckState.Checked
        return Qt.CheckState.PartiallyChecked

    def apply_validation(self, results: dict[str, FileValidation]) -> None:
        for record in self.records:
            result = results.get(str(record.path.resolve()))
            if result:
                record.row_count = result.row_count
                record.status = result.status
        if self.records:
            self.dataChanged.emit(self.index(0, 4), self.index(len(self.records) - 1, 5), [Qt.ItemDataRole.DisplayRole, Qt.ItemDataRole.ForegroundRole])

    def reset_validation(self) -> None:
        changed_rows = []
        for row, record in enumerate(self.records):
            if record.row_count != "-" or record.status != "대기":
                record.row_count = "-"
                record.status = "대기"
                changed_rows.append(row)
        if changed_rows:
            self.dataChanged.emit(self.index(min(changed_rows), 4), self.index(max(changed_rows), 5))

    @staticmethod
    def format_size(size: int) -> str:
        if size < 1024:
            return f"{size} B"
        if size < 1024 * 1024:
            return f"{size / 1024:.1f} KB"
        return f"{size / (1024 * 1024):.1f} MB"


class CheckBoxHeader(QHeaderView):
    toggleRequested = Signal(bool)

    def __init__(self, model: FileTableModel, parent=None):
        super().__init__(Qt.Orientation.Horizontal, parent)
        self.file_model = model
        self.setSectionsClickable(True)
        model.headerDataChanged.connect(self.viewport().update)
        self.count_label = QLabel(self.viewport())
        self.count_label.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
        self.count_label.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        self.count_label.setStyleSheet("color: #202020; background: transparent;")
        model.checkedChanged.connect(self._update_count_label)
        self.sectionResized.connect(self._position_count_label)
        parent.horizontalScrollBar().valueChanged.connect(self._position_count_label)
        self._update_count_label()

    def _update_count_label(self) -> None:
        selected = sum(record.checked for record in self.file_model.records)
        total = len(self.file_model.records)
        self._count_text = f"{selected:,} / {total:,}"
        self._position_count_label()

    def _position_count_label(self, *_args) -> None:
        metrics = self.count_label.fontMetrics()
        title_width = metrics.horizontalAdvance(self.file_model.HEADERS[1])
        available = max(0, (self.sectionSize(1) - title_width) // 2 - 16)
        self.count_label.setText(metrics.elidedText(self._count_text, Qt.TextElideMode.ElideRight, available))
        self.count_label.setGeometry(self.sectionViewportPosition(1) + 8, 0, available, self.height())

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        if hasattr(self, "count_label"):
            self._position_count_label()

    def _check_rect(self, section_rect: QRect) -> QRect:
        width = self.style().pixelMetric(QStyle.PixelMetric.PM_IndicatorWidth)
        height = self.style().pixelMetric(QStyle.PixelMetric.PM_IndicatorHeight)
        return QRect(
            section_rect.left() + (section_rect.width() - width) // 2,
            section_rect.top() + (section_rect.height() - height) // 2,
            width, height,
        )

    def paintSection(self, painter: QPainter, rect: QRect, logical_index: int) -> None:
        # The base header painter can change the clip and other painter state.
        painter.save()
        super().paintSection(painter, rect, logical_index)
        painter.restore()
        painter.save()
        if logical_index == 0:
            option = QStyleOptionButton()
            option.initFrom(self)
            option.rect = self._check_rect(rect)
            option.state = QStyle.StateFlag.State_Enabled if self.isEnabled() else QStyle.StateFlag.State_None
            state = self.file_model.aggregate_check_state()
            if state == Qt.CheckState.Checked:
                option.state |= QStyle.StateFlag.State_On
            elif state == Qt.CheckState.PartiallyChecked:
                option.state |= QStyle.StateFlag.State_NoChange
            else:
                option.state |= QStyle.StateFlag.State_Off
            self.style().drawControl(QStyle.ControlElement.CE_CheckBox, option, painter, self)

        painter.setPen(QPen(QColor("#c8c8c8"), 1))
        right = rect.right()
        bottom = rect.bottom() - 1
        painter.drawLine(rect.left(), rect.top(), right, rect.top())
        painter.drawLine(rect.left(), bottom, right, bottom)
        painter.drawLine(right, rect.top(), right, bottom)
        painter.restore()

    def mousePressEvent(self, event: QMouseEvent) -> None:
        section = self.logicalIndexAt(event.position().toPoint())
        if section == 0:
            rect = QRect(self.sectionViewportPosition(0), 0, self.sectionSize(0), self.height())
            if self._check_rect(rect).contains(event.position().toPoint()):
                self.toggleRequested.emit(self.file_model.aggregate_check_state() != Qt.CheckState.Checked)
                event.accept()
                return
        super().mousePressEvent(event)


class CenteredCheckBoxDelegate(QStyledItemDelegate):
    def paint(self, painter, option, index) -> None:
        item_option = QStyleOptionViewItem(option)
        self.initStyleOption(item_option, index)
        item_option.features &= ~QStyleOptionViewItem.ViewItemFeature.HasCheckIndicator
        widget = option.widget
        style = widget.style()
        painter.save()
        style.drawControl(QStyle.ControlElement.CE_ItemViewItem, item_option, painter, widget)
        check_option = QStyleOptionButton()
        check_option.initFrom(widget)
        check_option.rect = widget.horizontalHeader()._check_rect(option.rect)
        check_option.state = QStyle.StateFlag.State_Enabled if widget.isEnabled() else QStyle.StateFlag.State_None
        check_option.state |= (
            QStyle.StateFlag.State_On
            if index.data(Qt.ItemDataRole.CheckStateRole) == Qt.CheckState.Checked
            else QStyle.StateFlag.State_Off
        )
        style.drawControl(QStyle.ControlElement.CE_CheckBox, check_option, painter, widget)
        painter.restore()

    def editorEvent(self, event, model, option, index) -> bool:
        if not (index.flags() & Qt.ItemFlag.ItemIsEnabled
                and index.flags() & Qt.ItemFlag.ItemIsUserCheckable):
            return False
        if event.type() in (QEvent.Type.MouseButtonPress, QEvent.Type.MouseButtonRelease,
                            QEvent.Type.MouseButtonDblClick):
            rect = option.widget.horizontalHeader()._check_rect(option.rect)
            if event.button() != Qt.MouseButton.LeftButton or not rect.contains(event.position().toPoint()):
                return False
            if event.type() != QEvent.Type.MouseButtonRelease:
                option.widget.setCurrentIndex(index)
                return True
        elif event.type() == QEvent.Type.KeyPress:
            if event.key() not in (Qt.Key.Key_Space, Qt.Key.Key_Select):
                return False
        else:
            return False
        state = index.data(Qt.ItemDataRole.CheckStateRole)
        return model.setData(
            index, Qt.CheckState.Unchecked if state == Qt.CheckState.Checked else Qt.CheckState.Checked,
            Qt.ItemDataRole.CheckStateRole,
        )


class ElidedLabel(QLabel):
    """한 줄 설명을 사용 가능한 너비에 맞춰 표시한다."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.full_text = ""

    def set_full_text(self, value: str) -> None:
        self.full_text = value
        self.setToolTip(value)
        self._update_text()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._update_text()

    def _update_text(self) -> None:
        available = self.width() - 16  # 좌우 여백과 테두리
        if available <= 0 or self.fontMetrics().horizontalAdvance(self.full_text) <= available:
            shown = self.full_text
        else:
            suffix = "..."
            metrics = self.fontMetrics()
            text_width = max(0, available - metrics.horizontalAdvance(suffix))
            low, high = 0, len(self.full_text)
            while low < high:
                middle = (low + high + 1) // 2
                if metrics.horizontalAdvance(self.full_text[:middle]) <= text_width:
                    low = middle
                else:
                    high = middle - 1
            shown = self.full_text[:low].rstrip() + suffix
        if self.text() != shown:
            self.setText(shown)


class KeyScrollBar(QScrollBar):
    """기본 스크롤바 모양을 유지하며 손잡이 안쪽만 조금 진하게 그린다."""

    def paintEvent(self, event) -> None:
        super().paintEvent(event)
        if not self.isEnabled() or self.maximum() <= self.minimum():
            return
        option = QStyleOptionSlider()
        self.initStyleOption(option)
        handle = self.style().subControlRect(
            QStyle.ComplexControl.CC_ScrollBar, option,
            QStyle.SubControl.SC_ScrollBarSlider, self,
        ).adjusted(2, 2, -2, -2)
        if handle.isEmpty():
            return
        painter = QPainter(self)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(0, 0, 0, 36))
        painter.drawRoundedRect(handle, 2, 2)


class KeyFieldTable(QTableWidget):
    """엑셀 헤더를 가로 한 줄로 보여주는 복수 선택 목록."""

    checkedKeyChanged = Signal()

    def __init__(self, parent=None):
        super().__init__(0, 0, parent)
        self._updating = False
        self._external_scrollbar: QScrollBar | None = None
        self._scrollbar_holder: QWidget | None = None
        self.setObjectName("keyFieldTable")
        font = self.font()
        if font.pointSize() > 0:
            font.setPointSize(max(8, font.pointSize() - 1))
            self.setFont(font)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.horizontalHeader().hide()
        self.verticalHeader().hide()
        self.verticalHeader().setDefaultSectionSize(24)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setWordWrap(False)
        self.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.setFixedHeight(self.verticalHeader().defaultSectionSize())
        self.itemChanged.connect(self._item_changed)

    def attach_scrollbar(self, scrollbar: QScrollBar, holder: QWidget) -> None:
        self._external_scrollbar = scrollbar
        self._scrollbar_holder = holder
        native_scrollbar = self.horizontalScrollBar()
        native_scrollbar.rangeChanged.connect(self._sync_external_scrollbar)
        native_scrollbar.valueChanged.connect(scrollbar.setValue)
        scrollbar.valueChanged.connect(native_scrollbar.setValue)
        holder.setVisible(self.columnCount() > 0)
        self._sync_external_scrollbar()

    def _sync_external_scrollbar(self, *_args) -> None:
        if self._external_scrollbar is None:
            return
        native_scrollbar = self.horizontalScrollBar()
        self._external_scrollbar.setRange(native_scrollbar.minimum(), native_scrollbar.maximum())
        self._external_scrollbar.setPageStep(native_scrollbar.pageStep())
        self._external_scrollbar.setSingleStep(native_scrollbar.singleStep())
        self._external_scrollbar.setValue(native_scrollbar.value())
        self._external_scrollbar.setEnabled(self.isEnabled() and native_scrollbar.maximum() > native_scrollbar.minimum())

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._sync_external_scrollbar()

    def set_headers(self, headers: list[str], preferred: str | list[str] = "") -> None:
        self._updating = True
        try:
            self.clearContents()
            self.setRowCount(1 if headers else 0)
            self.setColumnCount(len(headers))
            preferred_values = [preferred] if isinstance(preferred, str) else preferred
            selected = {value for value in preferred_values if value in headers}
            for column, header in enumerate(headers):
                item = QTableWidgetItem(f"{column + 1}  {header}")
                item.setData(Qt.ItemDataRole.UserRole, header)
                item.setToolTip(f"{header}\n선택한 항목의 조합으로 행을 식별합니다. 값 열을 하나 이상 남기십시오.")
                item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsUserCheckable)
                item.setCheckState(
                    Qt.CheckState.Checked if header in selected else Qt.CheckState.Unchecked
                )
                self.setItem(0, column, item)
            if headers:
                reference_column = 1 if len(headers) > 1 else 0
                reference = self.item(0, reference_column)
                self.resizeColumnToContents(reference_column)
                item_spacing = (
                    self.columnWidth(reference_column)
                    - self.fontMetrics().horizontalAdvance(reference.text())
                    + 14
                )
                for column in range(self.columnCount()):
                    item = self.item(0, column)
                    self.setColumnWidth(
                        column, max(56, self.fontMetrics().horizontalAdvance(item.text()) + item_spacing)
                    )
            if self._scrollbar_holder is not None:
                self._scrollbar_holder.setVisible(bool(headers))
        finally:
            self._updating = False
        self._sync_external_scrollbar()

    def selected_keys(self) -> list[str]:
        selected: list[str] = []
        for column in range(self.columnCount()):
            item = self.item(0, column)
            if item and item.checkState() == Qt.CheckState.Checked:
                selected.append(item.data(Qt.ItemDataRole.UserRole))
        return selected

    def _item_changed(self, changed: QTableWidgetItem) -> None:
        if self._updating or changed.row() != 0:
            return
        self.checkedKeyChanged.emit()


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"{APP_NAME} {APP_VERSION}")
        self.resize(880, 780)
        self.settings = QSettings()
        self.folder_path: Path | None = None
        self.available_files: list[Path] = []
        self.base_file_path: Path | None = None
        self.external_base_path: Path | None = None
        self.validation_result: ValidationResult | None = None
        self._last_validation_stamps: dict[str, FileStamp] = {}
        self._thread: QThread | None = None
        self._worker: BaseInspectionWorker | ValidationWorker | MergeWorker | None = None
        self._close_pending = False
        self._inspection_auto = False
        self._inspection_serial = 0
        self._active_inspection_serial = 0
        self._active_inspection_path: Path | None = None
        self._pending_inspection: tuple[Path, int | None, bool, int] | None = None
        self._inspection_worker_active = False
        self._preview_timer = QTimer(self)
        self._preview_timer.setSingleShot(True)
        self._preview_timer.timeout.connect(self._launch_pending_preview)
        self._validation_cancel_requested = False
        self._csv_retry_pending = False
        self._csv_retry_in_progress = False
        self._header_manually_selected = False
        self._loading_ui = False
        self._build_ui()
        self._restore_settings()
        self._update_mode_ui()
        self._update_output_suffix_ui()

    def _build_ui(self) -> None:
        central = QWidget(self)
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(16, 16, 16, 16)
        root.setSpacing(10)

        folder_row = QHBoxLayout()
        folder_row.setSpacing(5)
        folder_row.addWidget(QLabel("취합 폴더"))
        folder_row.addSpacing(6)
        self.folder_edit = QLineEdit()
        self.folder_edit.setReadOnly(True)
        self.folder_edit.setPlaceholderText("원본 파일과 제출 파일이 들어 있는 폴더를 선택하십시오.")
        folder_row.addWidget(self.folder_edit, 1)
        self.btn_folder = QPushButton("폴더 선택...")
        self.btn_folder.clicked.connect(self.select_folder)
        folder_row.addWidget(self.btn_folder)
        self.btn_refresh = QPushButton()
        self.btn_refresh.setIcon(QIcon(str(Path(__file__).resolve().parent / "refresh_icon.png")))
        self.btn_refresh.setIconSize(QSize(16, 16))
        self.btn_refresh.setFixedWidth(32)
        self.btn_refresh.setFixedHeight(self.btn_folder.sizeHint().height())
        self.btn_refresh.setToolTip("새로고침")
        self.btn_refresh.setAccessibleName("새로고침")
        self.btn_refresh.clicked.connect(self.refresh_folder)
        folder_row.addWidget(self.btn_refresh)
        folder_row.addSpacing(4)
        self.btn_open_folder = QPushButton("폴더 열기")
        self.btn_open_folder.setToolTip("현재 취합 폴더를 Windows 탐색기에서 엽니다.")
        self.btn_open_folder.setEnabled(False)
        self.btn_open_folder.clicked.connect(self.open_folder)
        folder_row.addWidget(self.btn_open_folder)
        root.addLayout(folder_row)

        setup_box = QGroupBox("병합 설정")
        setup_grid = QGridLayout(setup_box)
        setup_grid.setContentsMargins(8, 4, 8, 10)
        setup_grid.setHorizontalSpacing(10)
        setup_grid.setVerticalSpacing(6)
        source_label = QLabel("원본 파일")
        self.base_combo = BaseFileComboBox()
        self.base_combo.setMinimumWidth(240)
        self.base_combo.setMinimumContentsLength(20)
        self.base_combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.base_combo.fileDropped.connect(self._set_base_from_drop)
        setup_grid.addWidget(source_label, 0, 0, Qt.AlignmentFlag.AlignVCenter)
        setup_grid.addWidget(self.base_combo, 0, 1, 1, 2, Qt.AlignmentFlag.AlignVCenter)

        mode_label = QLabel("병합 방식")
        self.radio_union = QRadioButton("상하로 합치기")
        self.radio_left = QRadioButton("좌우로 합치기")
        self.radio_union.setChecked(True)
        self.mode_group = QButtonGroup(self)
        self.mode_group.addButton(self.radio_union)
        self.mode_group.addButton(self.radio_left)
        setup_grid.addWidget(mode_label, 1, 0, Qt.AlignmentFlag.AlignVCenter)
        setup_grid.addWidget(self.radio_union, 1, 1, Qt.AlignmentFlag.AlignVCenter)
        mode_right = QWidget()
        mode_right_layout = QHBoxLayout(mode_right)
        mode_right_layout.setContentsMargins(0, 0, 0, 0)
        mode_right_layout.setSpacing(0)
        mode_right_layout.addWidget(self.radio_left)
        mode_right_layout.addSpacing(20)
        self.mode_description = ElidedLabel()
        self.mode_description.setMinimumWidth(0)
        self.mode_description.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.mode_description.setWordWrap(False)
        self.mode_description.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        self.mode_description.setStyleSheet(
            "background: transparent; border: 1px solid #8f8f8f; padding: 2px 6px;"
        )
        mode_right_layout.addWidget(self.mode_description, 1)
        setup_grid.addWidget(mode_right, 1, 2, 1, 2, Qt.AlignmentFlag.AlignVCenter)

        result_label = QLabel("병합 결과")
        self.radio_original = QRadioButton("원본파일에 추가")
        self.radio_new = QRadioButton("새 파일에 생성")
        self.radio_original.setChecked(True)
        self.result_group = QButtonGroup(self)
        self.result_group.addButton(self.radio_original)
        self.result_group.addButton(self.radio_new)
        setup_grid.addWidget(result_label, 2, 0, Qt.AlignmentFlag.AlignVCenter)
        setup_grid.addWidget(self.radio_original, 2, 1, Qt.AlignmentFlag.AlignVCenter)
        result_right = QWidget()
        result_right_layout = QHBoxLayout(result_right)
        result_right_layout.setContentsMargins(0, 0, 0, 0)
        result_right_layout.setSpacing(16)
        result_right_layout.addWidget(self.radio_new)
        self.output_suffix_combo = QComboBox()
        self.output_suffix_combo.addItems(OUTPUT_SUFFIXES)
        self.output_suffix_combo.setFixedWidth(100)
        result_right_layout.addWidget(self.output_suffix_combo)
        result_right_layout.addStretch()
        setup_grid.addWidget(result_right, 2, 2, 1, 2, Qt.AlignmentFlag.AlignVCenter)

        key_controls = QWidget()
        key_controls_layout = QHBoxLayout(key_controls)
        key_controls_layout.setContentsMargins(0, 0, 0, 0)
        key_controls_layout.setSpacing(6)
        key_controls_layout.addWidget(QLabel("헤더 행"))
        self.header_combo = QComboBox()
        self.header_combo.addItems([f"{number}행" for number in range(1, 6)])
        key_controls_layout.addWidget(self.header_combo)
        key_controls_layout.addSpacing(8)
        key_controls_layout.addWidget(QLabel("마지막 데이터 행"))
        self.last_data_row_value = QLabel("-")
        self.last_data_row_value.setMinimumWidth(112)
        self.last_data_row_value.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        self.last_data_row_value.setStyleSheet(
            "background: white; border: 1px solid #8f8f8f; padding: 2px 6px;"
        )
        key_controls_layout.addWidget(self.last_data_row_value)
        setup_grid.addWidget(key_controls, 0, 3, Qt.AlignmentFlag.AlignVCenter)

        self.key_label = QLabel("기준 항목")
        label_width = max(
            source_label.sizeHint().width(), mode_label.sizeHint().width(),
            result_label.sizeHint().width(), self.key_label.sizeHint().width(),
        )
        source_label.setFixedWidth(label_width)
        mode_label.setFixedWidth(label_width)
        result_label.setFixedWidth(label_width)
        self.key_label.setFixedWidth(label_width)
        setup_grid.addWidget(self.key_label, 3, 0, Qt.AlignmentFlag.AlignVCenter)
        key_strip = QFrame()
        key_strip.setObjectName("keyFieldStrip")
        key_strip.setStyleSheet(
            "QFrame#keyFieldStrip { background: #f8f8f8; border: 1px solid #b8b8b8; }"
        )
        key_strip_layout = QHBoxLayout(key_strip)
        key_strip_layout.setContentsMargins(0, 0, 6, 0)
        key_strip_layout.setSpacing(4)
        self.key_table = KeyFieldTable()
        key_strip_layout.addWidget(self.key_table, 1)
        self.key_scrollbar = KeyScrollBar(Qt.Orientation.Horizontal)
        self.key_scrollbar.setAccessibleName("기준 항목 가로 이동")
        self.key_scrollbar.setFixedWidth(210)
        self.key_scrollbar.setFixedHeight(18)
        scrollbar_holder = QWidget()
        scrollbar_holder.setFixedSize(self.key_scrollbar.width(), self.key_scrollbar.height() + 2)
        scrollbar_layout = QVBoxLayout(scrollbar_holder)
        scrollbar_layout.setContentsMargins(0, 2, 0, 0)
        scrollbar_layout.setSpacing(0)
        scrollbar_layout.addWidget(self.key_scrollbar, 0, Qt.AlignmentFlag.AlignTop)
        key_strip_layout.addWidget(scrollbar_holder, 0, Qt.AlignmentFlag.AlignTop)
        self.key_table.attach_scrollbar(self.key_scrollbar, scrollbar_holder)
        setup_grid.addWidget(key_strip, 3, 1, 1, 3, Qt.AlignmentFlag.AlignVCenter)
        setup_grid.setColumnStretch(2, 1)
        row_height = max(26, self.base_combo.sizeHint().height(), key_strip.sizeHint().height())
        for row in range(4):
            setup_grid.setRowMinimumHeight(row, row_height)
        root.addWidget(setup_box)

        root.addSpacing(self.fontMetrics().height())

        self.file_model = FileTableModel(self)
        self.file_model.checkedChanged.connect(self._selection_changed)
        self.table = QTableView()
        self.table.setStyleSheet(
            "QTableView { background-color: #ffffff; color: #202020;"
            " gridline-color: #c8c8c8; border: 1px solid #b8b8b8;"
            " selection-background-color: #dcecff; selection-color: #202020; }"
            "QTableView::item { padding: 4px; }"
            "QHeaderView::section { background-color: #f0f0f0; color: #202020;"
            " border: none; padding: 5px 8px; }"
        )
        self.table.setModel(self.file_model)
        self.table.setItemDelegateForColumn(0, CenteredCheckBoxDelegate(self.table))
        self.table.setAlternatingRowColors(False)
        self.table.setShowGrid(True)
        self.table.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOn)
        self.table.verticalHeader().show()
        self.table.verticalHeader().setMinimumWidth(32)
        self.table.verticalHeader().setDefaultAlignment(Qt.AlignmentFlag.AlignCenter)
        self.table.verticalHeader().setDefaultSectionSize(30)
        self.table.setSelectionBehavior(QTableView.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QTableView.EditTrigger.NoEditTriggers)
        self.table.doubleClicked.connect(self._open_file_from_name)
        self.table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self._show_file_menu)
        header = CheckBoxHeader(self.file_model, self.table)
        header.toggleRequested.connect(self.file_model.set_all_checked)
        self.table.setHorizontalHeader(header)
        header.setFixedHeight(30)
        header.setMinimumSectionSize(40)
        header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Fixed)
        header.resizeSection(0, 40)
        # Keep the filename width from the previous 1080px layout.
        row_count_width = max(80, self.table.fontMetrics().horizontalAdvance("1,048,575") + 16)
        for section, width in ((1, 380), (2, 117), (3, 68), (4, row_count_width)):
            header.resizeSection(section, width)
        header.setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)
        self.result_splitter = QSplitter(Qt.Orientation.Vertical)
        file_pane = QWidget()
        file_layout = QVBoxLayout(file_pane)
        file_layout.setContentsMargins(0, 0, 0, 0)
        file_layout.addWidget(self.table, 1)
        self.result_splitter.addWidget(file_pane)
        root.addWidget(self.result_splitter, 1)

        progress_row = QHBoxLayout()
        self.progress_label = QLabel("대기")
        progress_row.addWidget(self.progress_label)
        self.progress = QProgressBar()
        self.progress.setTextVisible(False)
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        progress_row.addWidget(self.progress, 1)
        self.percent_label = QLabel("0%")
        self.elapsed_label = QLabel("0초")
        self._last_percent = 0
        readings = QHBoxLayout()
        readings.setSpacing(12)
        self.percent_label.setFixedWidth(self.percent_label.fontMetrics().horizontalAdvance("100%"))
        self.percent_label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        self.elapsed_label.setFixedWidth(self.elapsed_label.fontMetrics().horizontalAdvance("999분 59초"))
        self.elapsed_label.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        readings.addWidget(self.percent_label)
        readings.addWidget(self.elapsed_label)
        readings.addSpacing(6)
        progress_row.addLayout(readings)
        self._elapsed_timer = QTimer(self)
        self._elapsed_timer.setTimerType(Qt.TimerType.PreciseTimer)
        self._elapsed_timer.timeout.connect(self._update_elapsed)
        self._cancel_pending = False

        self.btn_cancel = QPushButton("취소")
        self.btn_cancel.setEnabled(False)
        self.btn_cancel.setHidden(True)
        self.btn_cancel.clicked.connect(self.cancel_work)

        progress_row.addSpacing(8)
        self.btn_validate = QPushButton("파일검증")
        self.btn_validate.clicked.connect(self._validate_button_clicked)
        progress_row.addWidget(self.btn_validate)
        self.btn_merge = QPushButton("병합하기")
        self.btn_merge.setEnabled(False)
        self.btn_merge.clicked.connect(self._merge_button_clicked)
        progress_row.addWidget(self.btn_merge)
        file_layout.addLayout(progress_row)

        log_box = QGroupBox("파일검증 및 병합 결과")
        log_layout = QVBoxLayout(log_box)
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        log_layout.addWidget(self.log)
        log_action_row = QHBoxLayout()
        log_action_row.addStretch()
        self.btn_save_log = QPushButton("로그 저장...")
        self.btn_save_log.clicked.connect(self.save_log)
        log_action_row.addWidget(self.btn_save_log)
        log_layout.addLayout(log_action_row)
        log_box.setMinimumHeight(120)
        self.result_splitter.addWidget(log_box)
        self.result_splitter.setChildrenCollapsible(False)
        self.result_splitter.setSizes([360, 220])

        self.radio_union.toggled.connect(self._configuration_changed)
        self.radio_left.toggled.connect(self._configuration_changed)
        self.radio_original.toggled.connect(self._result_choice_changed)
        self.output_suffix_combo.currentIndexChanged.connect(self._output_suffix_changed)
        self.base_combo.currentIndexChanged.connect(self._base_changed)
        self.header_combo.currentIndexChanged.connect(self._header_changed)
        self.key_table.checkedKeyChanged.connect(self._configuration_changed)

    def _restore_settings(self) -> None:
        geometry = self.settings.value("window/geometry")
        if geometry:
            self.restoreGeometry(geometry)
        if not self.settings.value("window/narrow_width_applied", False, type=bool):
            self.resize(min(self.width(), 880), self.height())
            self.settings.setValue("window/narrow_width_applied", True)
        if not self.settings.value("window/log_height_780_applied", False, type=bool):
            self.resize(self.width(), 780)
            self.settings.setValue("window/log_height_780_applied", True)
        self._loading_ui = True
        left_mode = self.settings.value("merge/left_mode", False, type=bool)
        (self.radio_left if left_mode else self.radio_union).setChecked(True)
        if self.settings.value("merge/in_place", True, type=bool):
            self.radio_original.setChecked(True)
        else:
            self.radio_new.setChecked(True)
        self._loading_ui = False
        folder = self.settings.value("paths/input_folder", "", type=str)
        if folder and Path(folder).is_dir():
            self.folder_path = Path(folder)
            self.folder_edit.setText(folder)
            self.load_folder()

    def closeEvent(self, event) -> None:
        if self._thread and self._thread.isRunning():
            if self._close_pending:
                event.ignore()
                return
            answer = QMessageBox.question(self, "작업 중", "현재 작업을 취소하고 프로그램을 종료하시겠습니까?", QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.No)
            if answer != QMessageBox.StandardButton.Yes:
                event.ignore()
                return
            self._close_pending = True
            self.cancel_work()
            event.ignore()
            if not self._thread or not self._thread.isRunning():
                self._thread_finished()
            return
        self._preview_timer.stop()
        self.settings.setValue("window/geometry", self.saveGeometry())
        event.accept()

    def select_folder(self) -> None:
        folder = QFileDialog.getExistingDirectory(self, "취합 폴더 선택", str(self.folder_path or Path.home()))
        if not folder:
            return
        self.log.clear()
        self.folder_path = Path(folder)
        self.folder_edit.setText(folder)
        self.settings.setValue("paths/input_folder", folder)
        self.load_folder()

    def refresh_folder(self) -> None:
        if not self.folder_path or not self.folder_path.is_dir():
            QMessageBox.warning(self, "확인", "먼저 취합 폴더를 선택하십시오.")
            return
        self.log.clear()
        self.load_folder(preserve_base_selection=True)
        if self.base_file_path:
            self.last_data_row_value.setText("-")
            self.key_table.set_headers([])
            manual_header = self._header_manually_selected
            self._start_base_inspection(
                self.header_combo.currentIndex() + 1 if manual_header else None,
                auto_detect=not manual_header,
            )

    def open_folder(self) -> None:
        if self.folder_path is not None:
            self._open_local_path(self.folder_path, self, folder=True)

    def _open_file_from_name(self, index: QModelIndex) -> None:
        if index.column() == self.file_model.FILE_NAME_COLUMN:
            path = index.data(Qt.ItemDataRole.UserRole)
            if path:
                self._open_local_path(Path(path), self)

    def _show_file_menu(self, position: QPoint) -> None:
        path = self.table.indexAt(position).data(Qt.ItemDataRole.UserRole)
        if not path:
            return
        menu = QMenu(self.table)
        open_action = menu.addAction("파일 열기")
        if menu.exec(self.table.viewport().mapToGlobal(position)) == open_action:
            self._open_local_path(Path(path), self)

    def _open_local_path(self, path: Path, parent: QWidget, *, folder: bool = False) -> bool:
        kind = "폴더" if folder else "파일"
        try:
            exists = path.is_dir() if folder else path.is_file()
        except OSError:
            exists = False
        if not exists:
            QMessageBox.warning(parent, f"{kind} 열기", f"경로를 확인할 수 없습니다.\n{path}")
            return False
        if not QDesktopServices.openUrl(QUrl.fromLocalFile(str(path))):
            message = "폴더를 열 수 없습니다." if folder else "파일을 열 수 없습니다."
            QMessageBox.warning(parent, f"{kind} 열기", f"{message}\n{path}")
            return False
        return True

    def load_folder(self, preserve_base_selection: bool = False) -> None:
        if not self.folder_path:
            return
        self._clear_pending_preview()
        self.btn_open_folder.setEnabled(True)
        try:
            self.available_files = discover_excel_files(self.folder_path)
        except OSError as exc:
            QMessageBox.critical(self, "폴더 오류", str(exc))
            return
        previous = self.base_file_path if preserve_base_selection or self.external_base_path else None
        self.base_file_path = previous if previous in self.available_files or (
            previous == self.external_base_path and previous is not None and previous.is_file()
        ) else None
        if self.base_file_path is None:
            self.external_base_path = None
            self._header_manually_selected = False
        self._loading_ui = True
        try:
            self.base_combo.clear()
            self.base_combo.addItem("원본 엑셀을 선택하세요.", None)
            for path in self.available_files:
                self.base_combo.addItem(path.name, str(path))
            if self.base_file_path and self.base_file_path not in self.available_files:
                self.base_combo.addItem(str(self.base_file_path), str(self.base_file_path))
            selected = self.base_combo.findData(str(self.base_file_path)) if self.base_file_path else 0
            self.base_combo.setCurrentIndex(max(0, selected))
            self.base_combo.setToolTip(str(self.base_file_path) if self.base_file_path else "")
            if self.base_file_path is None:
                self.last_data_row_value.setText("-")
                self.key_table.set_headers([])
        finally:
            self._loading_ui = False
        self._refresh_file_records(preserve_checks=preserve_base_selection)
        message = "취합 폴더를 새로 고침했습니다." if preserve_base_selection else "취합 폴더를 불러왔습니다."
        self._invalidate_validation(message)
        self._log(f"Excel 파일 {len(self.available_files):,}개를 찾았습니다.")
        if preserve_base_selection and self.base_file_path:
            self._log(f"원본 파일 선택 유지: {self.base_file_path.name}")

    def _refresh_file_records(
        self, *, base_change: bool = False, preserve_checks: bool = False
    ) -> None:
        paths = [path for path in self.available_files if not self.base_file_path or path.resolve() != self.base_file_path.resolve()]
        loading_ui = self._loading_ui
        self._loading_ui = True
        try:
            self.file_model.set_records(
                paths, base_change=base_change, preserve_checks=preserve_checks
            )
        finally:
            self._loading_ui = loading_ui

    @Slot(str)
    def _set_base_from_drop(self, file_path: str) -> None:
        path = Path(file_path).resolve()
        self._loading_ui = True
        try:
            if self.external_base_path and self.external_base_path != path:
                previous_index = self.base_combo.findData(str(self.external_base_path))
                if previous_index > 0:
                    self.base_combo.removeItem(previous_index)
            index = self.base_combo.findData(str(path))
            if index < 0:
                self.base_combo.addItem(str(path), str(path))
                index = self.base_combo.count() - 1
            self.base_combo.setCurrentIndex(index)
        finally:
            self._loading_ui = False
        self._base_changed(index)

    def _base_changed(self, _index: int) -> None:
        if self._loading_ui:
            return
        self._header_manually_selected = False
        data = self.base_combo.currentData()
        self.base_file_path = Path(data).resolve() if data else None
        if self.base_file_path:
            self.output_suffix_combo.blockSignals(True)
            try:
                self.output_suffix_combo.setCurrentText(self.base_file_path.suffix.lower())
            finally:
                self.output_suffix_combo.blockSignals(False)
        self.external_base_path = (
            self.base_file_path if self.base_file_path and self.base_file_path not in self.available_files
            else None
        )
        self.base_combo.setToolTip(str(self.base_file_path) if self.base_file_path else "")
        self.last_data_row_value.setText("-")
        self.key_table.set_headers([])
        if not self.base_file_path:
            self._clear_pending_preview()
            self._refresh_file_records(base_change=True)
            self._invalidate_validation("원본 파일을 선택하십시오.")
            return
        self._refresh_file_records(base_change=True)
        self._invalidate_validation("원본 파일이 선택되었습니다.")
        self._start_base_inspection(None, auto_detect=True)

    def _header_changed(self, _index: int) -> None:
        if self._loading_ui or not self.base_file_path:
            return
        self._header_manually_selected = True
        self._invalidate_validation("헤더 행이 변경되었습니다.")
        self.last_data_row_value.setText("-")
        self.key_table.set_headers([])
        self._start_base_inspection(
            self.header_combo.currentIndex() + 1, auto_detect=False
        )

    def _clear_pending_preview(self) -> None:
        self._preview_timer.stop()
        self._stop_progress()
        self._show_percent(0)
        self.elapsed_label.setText("0초")
        self._inspection_serial += 1
        self._pending_inspection = None
        if self._thread is None:
            self.btn_validate.setEnabled(True)

    def _start_base_inspection(
        self, forced_header_row: int | None, auto_detect: bool
    ) -> None:
        if not self.base_file_path:
            return
        self._inspection_serial += 1
        self._pending_inspection = (self.base_file_path, forced_header_row, auto_detect, self._inspection_serial)
        self.last_data_row_value.setText("검증 전")
        self._begin_progress("원본 파일 분석 중…")
        self.btn_validate.setEnabled(False)
        self._preview_timer.start(300)

    def _launch_pending_preview(self) -> None:
        if self._thread is not None or self._close_pending or self._preview_timer.isActive():
            return
        request = self._pending_inspection
        self._pending_inspection = None
        if request and request[0] == self.base_file_path:
            self._launch_base_inspection(request)
        else:
            self.btn_validate.setEnabled(True)

    def _launch_base_inspection(
        self, request: tuple[Path, int | None, bool, int]
    ) -> None:
        path, forced_header_row, auto_detect, serial = request
        self._inspection_auto = auto_detect
        self._active_inspection_path = path
        self._active_inspection_serial = serial
        self._start_worker(
            BaseInspectionWorker(path, forced_header_row, recommend_keys=self.radio_left.isChecked()),
            self._inspection_completed, self._inspection_failed,
        )

    def _start_worker(self, worker, completed, failed=None) -> None:
        inspection_only = isinstance(worker, BaseInspectionWorker)
        self._inspection_worker_active = inspection_only
        if inspection_only:
            self.btn_validate.setEnabled(False)
        else:
            self._set_busy(True)
            self._begin_progress("원본 파일 읽는 중…" if isinstance(worker, ValidationWorker) else "데이터 병합 중…")
            if isinstance(worker, ValidationWorker):
                self._validation_cancel_requested = False
                self.btn_validate.setText("검증취소")
                self.btn_validate.setEnabled(True)
            elif isinstance(worker, MergeWorker):
                self.btn_merge.setText("병합취소")
                self.btn_merge.setEnabled(True)
        self._thread = QThread(self)
        self._worker = worker
        worker.moveToThread(self._thread)
        self._thread.started.connect(worker.run)
        worker.progress.connect(self._progress_updated)
        worker.completed.connect(completed)
        worker.failed.connect(failed or self._work_failed)
        worker.finished.connect(self._thread.quit)
        self._thread.finished.connect(worker.deleteLater)
        self._thread.finished.connect(self._thread_finished)
        self._thread.start()

    @Slot(object)
    def _inspection_completed(self, inspection: BaseInspection) -> None:
        if self._close_pending:
            return
        if self._active_inspection_path is not None and (
            self._active_inspection_serial != self._inspection_serial
            or self._active_inspection_path != self.base_file_path
        ):
            return
        self._stop_progress(completed=True)
        self.progress_label.setText("원본 분석 완료")
        self._loading_ui = True
        try:
            if self._inspection_auto:
                self.header_combo.setCurrentIndex(inspection.detected_header_row - 1)
                self._log(
                    f"원본 파일: {self.base_file_path.name} / "
                    f"자동판별 헤더: {inspection.detected_header_row}행"
                )
            if self.radio_left.isChecked():
                self.key_table.set_headers(
                    inspection.headers, list(inspection.recommended_keys)
                )
        finally:
            self._loading_ui = False
        if self.radio_left.isChecked():
            keys = " + ".join(inspection.recommended_keys) or "기준 항목을 직접 선택하십시오."
            self._log("표본 기준 추천 항목: " + keys)
        if inspection.warning:
            self._log(f"[경고] {inspection.warning}")

    @Slot(str)
    def _inspection_failed(self, message: str) -> None:
        if self._close_pending:
            return
        if self._active_inspection_path is not None and (
            self._active_inspection_serial != self._inspection_serial
            or self._active_inspection_path != self.base_file_path
        ):
            return
        self._stop_progress()
        self.progress_label.setText("원본 분석 실패")
        if self._worker and self._worker.was_cancelled:
            self._work_failed(message)
            return
        if self._inspection_auto:
            self._loading_ui = True
            try:
                self.base_file_path = None
                self.base_combo.setCurrentIndex(0)
            finally:
                self._loading_ui = False
            self._refresh_file_records(preserve_checks=True)
            self.last_data_row_value.setText("-")
            QMessageBox.critical(self, "원본 파일 오류", message)
        else:
            QMessageBox.warning(self, "헤더 행 오류", message)

    def _configuration_changed(self, _checked=False) -> None:
        if self._loading_ui:
            return
        self._update_mode_ui()
        self.settings.setValue("merge/left_mode", self.radio_left.isChecked())
        self._invalidate_validation("병합 설정이 변경되었습니다.")
        if _checked and self.radio_left.isChecked() and self.base_file_path:
            self.key_table.set_headers([])
            self._start_base_inspection(
                self.header_combo.currentIndex() + 1 if self._header_manually_selected else None,
                auto_detect=not self._header_manually_selected,
            )

    def _result_choice_changed(self, _checked=False) -> None:
        if self._loading_ui:
            return
        self.settings.setValue("merge/in_place", self.radio_original.isChecked())
        self._update_output_suffix_ui()
        self._refresh_output_status()

    def _output_suffix_changed(self, _index: int) -> None:
        if not self._loading_ui and self.radio_new.isChecked():
            self._refresh_output_status()

    def _refresh_output_status(self) -> None:
        result = self.validation_result
        if result is None:
            return
        previous_error = result.output_error
        result.output_suffix = self._selected_output_suffix()
        self.btn_merge.setEnabled(self._can_merge(result))
        if result.base_ok and not result.error_paths and result.normal_paths:
            if result.output_error:
                self.progress_label.setText(result.output_error)
            elif previous_error:
                self.progress_label.setText("파일검증 완료")

    def _update_output_suffix_ui(self) -> None:
        self.output_suffix_combo.setEnabled(self.radio_new.isChecked())

    def _selected_output_suffix(self) -> str:
        return (self.base_file_path.suffix.lower() if self.radio_original.isChecked() and self.base_file_path
                else self.output_suffix_combo.currentText())

    def _selection_changed(self) -> None:
        if not self._loading_ui:
            self._invalidate_validation("선택 파일이 변경되었습니다.")

    def _update_mode_ui(self) -> None:
        left = self.radio_left.isChecked()
        description = (
            "원본파일의 왼쪽 기준항목과 일치하는 제출파일의 데이터를 찾아, 기준항목 오른쪽에 채웁니다."
            if left else
            "원본파일 또는 새 파일에 제출파일의 행을 상하로 합칩니다."
        )
        self.mode_description.set_full_text(description)
        self.key_label.setEnabled(left)
        self.key_table.setEnabled(left)
        self.key_scrollbar.setEnabled(left and self.key_scrollbar.maximum() > self.key_scrollbar.minimum())

    def _invalidate_validation(self, reason: str = "") -> None:
        self.validation_result = None
        self.btn_merge.setEnabled(False)
        self.file_model.reset_validation()
        if reason and hasattr(self, "log"):
            self.progress_label.setText(reason)

    def _validate_button_clicked(self) -> None:
        if isinstance(self._worker, ValidationWorker):
            self.cancel_work()
        else:
            self.start_validation()

    def _merge_button_clicked(self) -> None:
        if isinstance(self._worker, MergeWorker):
            if self._worker.was_completed:
                self.btn_merge.setEnabled(False)
                return
            self.cancel_work()
        else:
            self.start_merge()

    def start_validation(self) -> None:
        if self._pending_inspection or self._thread is not None:
            return
        if not self.base_file_path:
            QMessageBox.warning(self, "확인", "원본 파일을 선택하십시오.")
            return
        files = self.file_model.checked_paths()
        if not files:
            QMessageBox.warning(self, "확인", "검증할 제출 파일을 하나 이상 선택하십시오.")
            return
        if self.radio_left.isChecked() and not self.key_table.selected_keys():
            QMessageBox.warning(self, "확인", "기준 항목을 하나 이상 선택하십시오.")
            return
        if self.radio_left.isChecked() and len(self.key_table.selected_keys()) == self.key_table.columnCount():
            QMessageBox.warning(self, "값 열 없음", "전체 열이 기준 항목입니다. 값을 입력할 열을 하나 이상 남기십시오.")
            return
        self.validation_result = None
        self.btn_merge.setEnabled(False)
        self.file_model.reset_validation()
        self.log.clear()
        self.last_data_row_value.setText("검증 중")
        self._log("===== 파일검증 시작 =====")
        self._start_worker(
            ValidationWorker("left" if self.radio_left.isChecked() else "union",
                             self.base_file_path, files, self.header_combo.currentIndex() + 1,
                             self.key_table.selected_keys() if self.radio_left.isChecked() else None,
                             self._selected_output_suffix()),
            self._validation_completed,
        )

    @Slot(object)
    def _validation_completed(self, result: ValidationResult) -> None:
        self._stop_progress(completed=not self._validation_cancel_requested)
        if self._close_pending:
            self._csv_retry_in_progress = False
            return
        if self._validation_cancel_requested:
            self._csv_retry_in_progress = False
            self.progress_label.setText("파일검증이 취소되었습니다.")
            self._log("파일검증 취소 요청으로 검증 결과를 적용하지 않았습니다.")
            return
        self.progress_label.setText("파일검증 완료" if result.base_ok and result.normal_paths and not result.error_paths else "검증 오류 발견")
        self.btn_validate.setEnabled(False)
        self.validation_result = result
        if result.base_sheet is not None and result.base_ok:
            self.last_data_row_value.setText(
                f"{result.last_data_row:,}행" if result.last_data_row is not None else "없음"
            )
        else:
            self.last_data_row_value.setText("확인 불가")
        self._last_validation_stamps = dict(result.stamps)
        self.file_model.apply_validation(result.file_results)
        self._log_issues(result.issues)
        self._log(f"선택 파일: {len(result.files):,}개")
        self._log(f"정상 파일: {len(result.normal_paths):,}개")
        self._log(f"경고 파일: {len(result.warning_paths):,}개")
        self._log(f"오류 파일: {len(result.error_paths):,}개")
        self._log(f"검증 시간: {result.elapsed:.2f}초")
        self._log("===== 파일검증 종료 =====")
        self.btn_merge.setEnabled(self._can_merge(result))
        csv_retry = self._csv_retry_in_progress
        self._csv_retry_in_progress = False
        if not result.base_ok:
            QMessageBox.critical(self, "원본 파일 오류", "원본 파일 검증에 실패했습니다. 로그를 확인하십시오.")
        elif result.error_paths:
            QMessageBox.warning(self, "오류 파일 발견", "체크된 파일에 오류가 있어 병합할 수 없습니다.\n오류를 수정하거나 해당 파일의 체크를 해제한 뒤 다시 검증하십시오.")
        elif not result.normal_paths:
            QMessageBox.warning(self, "검증 실패", "정상으로 병합할 제출 파일이 없습니다.")
        elif result.output_error:
            self.progress_label.setText(result.output_error)
            if not self._offer_csv_for_xlsx_overflow(result):
                QMessageBox.warning(self, "저장 형식 변경 필요", result.output_error + "\n다른 형식을 선택하십시오. 파일검증 결과는 유지됩니다.")
        elif not csv_retry:
            QMessageBox.information(self, "검증 완료", "파일검증이 완료되었습니다.")

    def _can_merge(self, result: ValidationResult) -> bool:
        return bool(result.base_ok and not result.output_error and result.normal_paths and not result.error_paths)

    def _offer_csv_for_xlsx_overflow(self, result: ValidationResult) -> bool:
        if not (result.output_suffix == ".xlsx" and result.header_row + result.output_rows > EXCEL_MAX_ROWS):
            return False
        message = (
            f"예상 병합 결과가 {result.header_row + result.output_rows:,}행으로 XLSX의 최대 {EXCEL_MAX_ROWS:,}행을 초과합니다.\n"
            "‘새 파일에 생성’으로 설정하고 CSV 형식으로 다시 검증하시겠습니까?\n"
            "다시 검증 후 병합하면 CSV 형식으로 저장됩니다."
        )
        answer = QMessageBox.question(
            self, "CSV 형식으로 재검증", message,
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer == QMessageBox.StandardButton.Yes:
            self.radio_new.setChecked(True)
            self.output_suffix_combo.setCurrentText(".csv")
            self._invalidate_validation("CSV 형식으로 다시 검증합니다.")
            self._csv_retry_in_progress = True
            if self._thread is None:
                self.start_validation()
            else:
                self._csv_retry_pending = True
        return True

    def _validated_files_changed(self) -> bool:
        tracked = [
            path for path in [self.base_file_path, *self.file_model.checked_paths()]
            if path is not None and str(path.resolve()) in self._last_validation_stamps
        ]
        try:
            return any(
                file_stamp(path) != self._last_validation_stamps[str(path.resolve())]
                for path in tracked
            )
        except OSError:
            return True

    def start_merge(self) -> None:
        result = self.validation_result
        if result is None:
            message = (FILE_CHANGED_REVALIDATION_MESSAGE if self._validated_files_changed()
                       else "현재 설정으로 파일검증을 다시 실행하십시오.")
            QMessageBox.warning(self, "재검증 필요", message)
            return
        if result.output_error:
            if not self._offer_csv_for_xlsx_overflow(result):
                QMessageBox.warning(self, "저장 형식 변경 필요", result.output_error)
            return
        if not self._can_merge(result):
            QMessageBox.warning(self, "재검증 필요", "현재 설정으로 파일검증을 다시 실행하십시오.")
            return
        if not self._validation_still_current(result):
            self._invalidate_validation("검증 후 파일이 변경되었습니다.")
            QMessageBox.warning(self, "재검증 필요", FILE_CHANGED_REVALIDATION_MESSAGE)
            return
        if not self._header_manually_selected:
            prompt = result.base_sheet.header_confirmation(result.header_row)
            if prompt and QMessageBox.question(
                self, "자동 선택한 헤더 확인", prompt,
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            ) != QMessageBox.StandardButton.Yes:
                return
        paths = result.normal_paths
        output = result.base_path if self.radio_original.isChecked() else result_path_for(
            result.base_path, self.output_suffix_combo.currentText()
        )
        already_merged = [
            path.name for path in paths
            if any(issue.item == "이미 병합한 파일" for issue in result.file_results[str(path.resolve())].issues)
        ] if result.mode == "union" else []
        if already_merged:
            dialog = QMessageBox(self)
            dialog.setIcon(QMessageBox.Icon.Warning)
            dialog.setWindowTitle("이미 병합한 파일")
            dialog.setText("원본 파일에 이미 병합한 파일이 포함되어 있습니다.")
            names = "\n".join(f"• {name}" for name in already_merged[:10])
            if len(already_merged) > 10:
                names += f"\n• 외 {len(already_merged) - 10}개 파일"
            dialog.setInformativeText(
                f"{names}\n\n계속하면 기존 행을 갱신하거나 삭제하지 않고, "
                "선택한 파일의 현재 행을 다시 추가합니다. 중복 행이 생길 수 있습니다."
            )
            proceed = dialog.addButton("그래도 병합", QMessageBox.ButtonRole.AcceptRole)
            cancel = dialog.addButton("취소", QMessageBox.ButtonRole.RejectRole)
            dialog.setDefaultButton(cancel)
            dialog.setEscapeButton(cancel)
            dialog.exec()
            if dialog.clickedButton() != proceed:
                self._log("이미 병합한 파일의 재병합을 취소했습니다.")
                return
            self._log(f"이미 병합한 파일 {len(already_merged):,}개의 재병합을 선택했습니다.")
        # 덮어쓰기 승인 이후 바뀐 결과 파일은 저장 단계에서 보호한다.
        try:
            expected = result.stamps[str(output.resolve())] if output == result.base_path else destination_stamp(output)
        except OSError as exc:
            QMessageBox.warning(self, "저장 대상 확인 실패", str(exc))
            return
        if expected is not None and (output != result.base_path or not already_merged):
            title = "원본 파일 갱신" if output == result.base_path else "결과 파일 덮어쓰기"
            message = (f"병합 결과로 아래 경로의 원본 파일을 갱신하시겠습니까?\n\n{output}"
                       if output == result.base_path else f"기존 결과 파일을 덮어쓰시겠습니까?\n\n{output}")
            answer = QMessageBox.question(self, title, message, QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.No)
            if answer != QMessageBox.StandardButton.Yes:
                return
        if not self._validation_still_current(result):
            self._invalidate_validation("확인 중 파일이 변경되었습니다.")
            QMessageBox.warning(self, "재검증 필요", "확인 중 파일이 변경되었습니다. 다시 검증하십시오.")
            return
        self._log("===== 병합 시작 =====")
        self._start_worker(MergeWorker(result, paths, output, expected), self._merge_completed)

    def _validation_still_current(self, result: ValidationResult) -> bool:
        if self.base_file_path != result.base_path or self.file_model.checked_paths() != result.files:
            return False
        if ("left" if self.radio_left.isChecked() else "union") != result.mode:
            return False
        if self.header_combo.currentIndex() + 1 != result.header_row:
            return False
        if self._selected_output_suffix() != result.output_suffix:
            return False
        if result.mode == "left" and tuple(self.key_table.selected_keys()) != result.key:
            return False
        return validation_files_current(result)

    def _open_merge_result(self, summary: MergeSummary, parent: QWidget) -> bool:
        path = summary.output_path
        total = summary.csv_total_rows
        if total is None or total <= EXCEL_MAX_ROWS:
            return self._open_local_path(path, parent)

        notice = QMessageBox(parent)
        notice.setWindowTitle("병합 완료 - Excel 표시 한도 안내")
        notice.setIcon(QMessageBox.Icon.Warning)
        notice.setText(
            f"결과 파일  {path.name}\n"
            f"전체 {total:,}행(제목·헤더 포함)"
        )
        notice.setInformativeText(
            f"Excel에서는 최대 {EXCEL_MAX_ROWS:,}행까지만 표시됩니다.\n"
            "전체 내용을 보려면 ‘메모장으로 열기’를 선택하세요."
        )
        info_label = notice.findChild(QLabel, "qt_msgbox_informativelabel")
        if info_label is not None:
            target_width = round(640 / notice.devicePixelRatioF())
            info_label.setMinimumWidth(max(0, target_width - 90))
        editor = notice.addButton("메모장으로 열기", QMessageBox.ButtonRole.AcceptRole)
        folder = notice.addButton("저장 폴더 열기", QMessageBox.ButtonRole.ActionRole)
        close = notice.addButton("닫기", QMessageBox.ButtonRole.RejectRole)
        notice.setDefaultButton(close)
        notice.setEscapeButton(close)
        notice.exec()
        if notice.clickedButton() == folder:
            return self._open_local_path(path.parent, parent, folder=True)
        if notice.clickedButton() != editor:
            return False
        try:
            if not path.is_file():
                raise FileNotFoundError(f"결과 파일을 찾을 수 없습니다.\n{path}")
            notepad = Path(os.environ["SystemRoot"]) / "System32" / "notepad.exe"
            subprocess.Popen([str(notepad), str(path.resolve())])
        except (OSError, KeyError) as exc:
            QMessageBox.warning(parent, "메모장 열기", f"메모장으로 열 수 없습니다.\n{exc}")
            return False
        return True

    @Slot(object)
    def _merge_completed(self, summary: MergeSummary) -> None:
        self._stop_progress(completed=True)
        if self._close_pending:
            return
        self.btn_merge.setEnabled(False)
        self._log(f"결과 파일: {summary.output_path}")
        self._log(f"병합 파일: {summary.file_count:,}개")
        self._log(f"결과 행: {summary.row_count:,}행")
        if summary.warning_count:
            self._log(f"기준값 변경: {summary.warning_count:,}셀")
        self._log(f"처리 시간: {summary.elapsed:.2f}초")
        self._log("===== 병합 종료 =====")
        if summary.output_path == self.base_file_path:
            if self.radio_union.isChecked():
                self.last_data_row_value.setText(f"{self.header_combo.currentIndex() + 1 + summary.row_count:,}행")
            self._invalidate_validation()
        self.progress_label.setText("병합이 완료되었습니다.")
        if summary.csv_total_rows is not None and summary.csv_total_rows > EXCEL_MAX_ROWS:
            self._open_merge_result(summary, self)
            return
        dialog = QDialog(self)
        dialog.setWindowTitle("병합 완료")
        dialog.setMinimumWidth(440)
        layout = QVBoxLayout(dialog)
        layout.setContentsMargins(20, 16, 20, 16)
        layout.setSpacing(10)

        heading = QLabel("Excel 병합이 완료되었습니다.")
        heading_font = heading.font()
        heading_font.setBold(True)
        heading.setFont(heading_font)
        layout.addWidget(heading)

        details = QLabel(
            f"결과: {summary.output_path}\n"
            f"파일 {summary.file_count:,}개 · 결과 {summary.row_count:,}행 · "
            f"처리 시간 {summary.elapsed:.2f}초"
        )
        details.setTextFormat(Qt.TextFormat.PlainText)
        details.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        details.setWordWrap(True)
        layout.addWidget(details)

        buttons = QHBoxLayout()
        buttons.addStretch()
        open_result = QPushButton("결과 열기")
        open_result.setDefault(True)
        open_result.setStyleSheet(
            "QPushButton { background: #0968b8; color: white; border: 1px solid #0968b8;"
            " border-radius: 4px; padding: 5px 14px; font-weight: bold; }"
            "QPushButton:hover { background: #07599d; }"
            "QPushButton:pressed { background: #064981; }"
            "QPushButton:focus { border: 2px solid #00345c; padding: 4px 13px; }"
        )
        close = QPushButton("닫기")
        close.setAutoDefault(False)

        def open_output() -> None:
            if self._open_merge_result(summary, dialog):
                dialog.accept()

        open_result.clicked.connect(open_output)
        close.clicked.connect(dialog.reject)
        buttons.addWidget(open_result)
        buttons.addWidget(close)
        layout.addLayout(buttons)
        dialog.exec()

    @Slot(str)
    def _work_failed(self, message: str) -> None:
        self._stop_progress()
        self.progress_label.setText("작업 오류")
        cancelled = bool(self._worker and self._worker.was_cancelled)
        if isinstance(self._worker, ValidationWorker):
            self._csv_retry_in_progress = False
            self._csv_retry_pending = False
        if isinstance(self._worker, ValidationWorker) and cancelled:
            self._log("===== 파일검증 취소 =====")
            self.progress_label.setText("파일검증이 취소되었습니다.")
            return
        if isinstance(self._worker, MergeWorker) and cancelled:
            self._log("===== 병합 취소 =====")
            self.progress_label.setText("병합이 취소되었습니다.")
            return
        self._log(f"[오류] {message}")
        if self._close_pending:
            return
        QMessageBox.warning(self, "작업 취소" if cancelled else "작업 오류", message)

    def _begin_progress(self, message: str) -> None:
        self._cancel_pending = False
        self._last_percent = 0
        self._started_at = time.monotonic()
        self._update_elapsed()
        self._elapsed_timer.start(1000)
        self._progress_updated(-1, message)

    def _update_elapsed(self) -> None:
        seconds = int(time.monotonic() - self._started_at)
        minutes, seconds = divmod(seconds, 60)
        self.elapsed_label.setText(f"{minutes}분 {seconds:02d}초" if minutes else f"{seconds}초")

    def _stop_progress(self, *, completed: bool = False) -> None:
        if self._elapsed_timer.isActive():
            self._update_elapsed()
            self._elapsed_timer.stop()
        if completed:
            self._show_percent(100)
        elif not self.progress.maximum():
            self._show_percent(self._last_percent)
        self._cancel_pending = False

    def _show_percent(self, value: int) -> None:
        self.progress.setRange(0, 0 if value < 0 else 100)
        if value >= 0:
            self._last_percent = value
            self.progress.setValue(value)
        self.percent_label.setText(f"{self._last_percent}%")

    @Slot(int, str)
    def _progress_updated(self, value: int, message: str) -> None:
        if self._cancel_pending:
            return
        # Negative values mean this stage has no measurable total.
        self._show_percent(value)
        self.progress_label.setText(message)

    @Slot()
    def _thread_finished(self) -> None:
        inspection_only = self._inspection_worker_active
        validation_worker = isinstance(self._worker, ValidationWorker)
        merge_worker = isinstance(self._worker, MergeWorker)
        if not inspection_only:
            if validation_worker:
                self.btn_validate.setText("파일검증")
            elif merge_worker:
                self.btn_merge.setText("병합하기")
            self._set_busy(False)
        if self._thread:
            self._thread.deleteLater()
        self._thread = None
        self._worker = None
        self._inspection_worker_active = False
        if validation_worker:
            self._validation_cancel_requested = False
            if self.validation_result is None:
                self.last_data_row_value.setText("검증 전")
        if self._close_pending:
            self.close()
        elif inspection_only:
            self._launch_pending_preview()
        elif self._csv_retry_pending:
            self._csv_retry_pending = False
            self.start_validation()

    def cancel_work(self) -> None:
        if self._worker:
            self._cancel_pending = True
            self._show_percent(-1)
            if isinstance(self._worker, ValidationWorker):
                self._validation_cancel_requested = True
                self.progress_label.setText("파일검증 취소 중...")
                self.btn_validate.setText("취소 중...")
                self.btn_validate.setEnabled(False)
            elif isinstance(self._worker, MergeWorker):
                self.progress_label.setText("병합 취소 중...")
                self.btn_merge.setText("취소 중...")
                self.btn_merge.setEnabled(False)
            else:
                self.progress_label.setText("취소 요청 중...")
            self._worker.cancel()
            self.btn_cancel.setEnabled(False)

    def _set_busy(self, busy: bool) -> None:
        widgets = (self.btn_folder, self.btn_refresh, self.base_combo, self.header_combo, self.key_table, self.radio_union, self.radio_left, self.radio_original, self.radio_new, self.output_suffix_combo, self.table, self.btn_validate, self.btn_merge, self.btn_save_log)
        for widget in widgets:
            widget.setEnabled(not busy)
        self.btn_open_folder.setEnabled(not busy and self.folder_path is not None)
        self.btn_cancel.setEnabled(busy)
        if busy:
            self.progress.setValue(0)
        else:
            self.btn_merge.setEnabled(
                self._can_merge(self.validation_result)
                if self.validation_result else False
            )
            self.btn_validate.setEnabled(True)
            self._update_mode_ui()
            self._update_output_suffix_ui()

    def _log_issues(self, issues: list[ValidationIssue]) -> None:
        if not issues:
            self._log("검증 오류나 경고가 없습니다.")
            return
        for issue in issues:
            if issue.item.startswith((
                "제출 파일 간 기준 항목 중복",
                "원본파일에 없는 기준항목",
            )):
                self._log(f"[{issue.severity}] {issue.item}")
                self._log(issue.detail)
                if issue.action:
                    self._log(f"조치: {issue.action}")
                continue
            line = f"[{issue.severity}] {issue.file_name} | {issue.item} | {issue.detail}"
            if issue.sheet_name:
                line += f" | 시트: {issue.sheet_name}"
            if issue.cell_address:
                line += f" | 위치: {issue.cell_address}"
            if issue.expected_value:
                line += f" | 기준값: {issue.expected_value}"
            if issue.actual_value:
                line += f" | 제출값: {issue.actual_value}"
            if issue.action:
                line += f" | 조치: {issue.action}"
            self._log(line)

    def save_log(self) -> None:
        if not self.log.toPlainText().strip():
            QMessageBox.information(self, "로그", "저장할 로그가 없습니다.")
            return
        default_folder = self.folder_path or Path.home()
        default_name = default_folder / f"ExcelMerge_로그_{datetime.now():%Y%m%d_%H%M%S}.txt"
        filename, _ = QFileDialog.getSaveFileName(self, "로그 저장", str(default_name), "텍스트 파일 (*.txt)")
        if not filename:
            return
        try:
            Path(filename).write_text(self.log.toPlainText(), encoding="utf-8-sig")
        except OSError as exc:
            QMessageBox.critical(self, "로그 저장 오류", str(exc))

    def _log(self, text: str) -> None:
        lines = [line for line in text.splitlines() if line.strip()]
        if lines:
            self.log.appendPlainText("\n".join(lines))



def main() -> None:
    app = QApplication(sys.argv)
    default_font = app.font()
    default_font.setPointSize(10)
    app.setFont(default_font)
    app.setOrganizationName(ORGANIZATION_NAME)
    app.setApplicationName(APP_NAME)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
