"""ExcelMerge UI. 실행: python hapxell_main.py

변경 이력: 하단 「파일검증 및 병합 결과」를 25종 이슈별 맞춤 그리드/표(패턴 A~D)로 고도화함.
검증 입력이 그대로인 새로고침·파일 감시 알림에는 결과를 유지하고, 재검증 취소 시 직전 결과를 복원한다.
원본에 병합한 뒤에는 병합 전 검증 내역만 표시하며 재병합은 잠근다. 병합 실패 시 검증 통계를 유지한다.
화면에서의 변경 확인은 파일 메타데이터로 빠르게 하고, 병합 작업자가 전체 내용 지문을 다시 검증한다.
컴팩트 행 높이·이중 스크롤 방지(휠 위임)·문제 열 위치 요약·2줄 헤더/최대 열 폭 제한+툴팁·선택 파일 이슈 건수 배지·하단 초기 높이 비율 조정([320, 260])을 적용하고, 검증 상세 팝업과 기록 저장 원문을 유지한다.
Excel 행 한도를 넘는 CSV는 병합 결과와 표시 한도를 한 창에 안내함.
제출 파일 그리드 위에 검증·병합 요약을 가로로 표시하고, 하단에는 선택한 파일의 원인·조치를 표시한다.
가로 요약은 흰 배경과 각진 테두리로 표시하고 위아래 간격을 줄인다.
선택 파일 상세 영역은 흰 배경과 얇은 테두리로 표시한다.
결과 파일 경로 버튼은 병합 전에는 비활성화한다.
결과 파일 경로는 하단 선택 파일 줄의 버튼을 눌러 확인하며 메뉴에서 복사하거나 폴더를 연다.
메뉴는 경로 표시줄과 두 동작만 표시한다.
결과 파일 경로 버튼은 선택한 파일 줄 오른쪽에 두고 기록 저장 버튼과 간격을 둔다.
검증 상세와 기록 저장은 선택한 파일 줄의 버튼으로 제공한다.
검증 완료 후 경고 또는 오류가 있으면 요약 오른쪽에 제출 파일 행 선택 안내를 표시한다.
검증 안내는 검증 시간 뒤에 약 두 글자 간격을 두고 왼쪽부터 표시한다.
선택 파일 제목과 정상 검증 결과는 콜론 앞뒤에 공백을 한 칸씩 둔다.
선택 파일의 경고·오류 제목과 원인·조치 항목도 콜론 앞뒤에 공백을 둔다.
병합 완료 후 결과 파일 경로를 표시하며, 경로 복사와 저장 폴더 열기를 제공한다.
진행률과 소요시간 사이를 12px로 고정함. 진행률을 계산할 수 없을 때는 직전 수치(시작 시 0%)를 표시한다.
사용 안내: 움직이는 막대는 처리 중임을 나타내고, 백분율은 현재 단계에서 처리한 파일 또는 행의 비율이다.
원본 선택 후 300ms 동안 변경이 없으면 헤더와 기준 항목을 먼저 확인하고 마지막 데이터 행은 비동기로 표시함.
사용 안내: 대용량 원본은 독립 프로세스에서 마지막 행을 확인한다. 파일검증을 누르면 사전 분석을 중단하고 정식 검증 결과를 표시한다.
제출 파일 이동 중에는 마지막 선택 이후 20ms가 지나면 하단 상세 내용을 갱신한다.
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
사용 안내: 검증 후 제출 파일 행을 선택하면 오른쪽에서 원인과 조치를 확인한다.
병합 완료 후 결과 경로를 복사하거나 저장 폴더를 열 수 있다.
사용 안내: 선택한 파일의 시트·셀 위치 등 원문은 검증 상세에서 확인한다.
병합 완료 후 결과 파일 경로 메뉴에서 경로 복사와 결과 폴더 열기를 사용할 수 있다.
원본 파일을 빠르게 바꿔 선택해도 마지막으로 선택한 파일의 분석 결과가 표시된다.
취소 버튼은 원본과 같이 숨겨 두며 레이아웃에 넣지 않는다.
"""
from __future__ import annotations

import sys

if __name__ == "__main__":
    import multiprocessing
    multiprocessing.freeze_support()
    if sys.argv[1:2] == ["--hapxell-scan"]:
        from hapxell_scanner import main as scan_main
        try:
            scan_main(sys.argv[2:])
        except Exception:
            # A failed preview must not open a second GUI or an EXE crash dialog.
            raise SystemExit(1)
        raise SystemExit

import html
import os
import subprocess
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path, PureWindowsPath

from PySide6.QtCore import QAbstractTableModel, QEvent, QFileSystemWatcher, QModelIndex, QPoint, QRect, QSize, QSettings, QThread, QTimer, Qt, QUrl, Signal, Slot
from PySide6.QtGui import QBrush, QColor, QDesktopServices, QIcon, QMouseEvent, QPainter, QPen
from PySide6.QtWidgets import (
    QAbstractItemView, QApplication, QButtonGroup, QComboBox, QDialog, QFileDialog, QFrame, QGroupBox,
    QGridLayout, QHBoxLayout, QHeaderView, QLabel, QLineEdit, QMainWindow, QMenu, QMessageBox, QScrollBar,
    QPlainTextEdit, QProgressBar, QPushButton, QRadioButton, QScrollArea, QSizePolicy, QStyle, QSplitter,
    QStyledItemDelegate, QStyleOptionButton, QStyleOptionSlider, QStyleOptionViewItem, QTableView, QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget, QWidgetAction,
)

from app_version import APP_VERSION
from hapxell_core import (
    BaseAnalysis, BaseInspection, BaseInspectionWorker, FileStamp, FileValidation, MergeSummary,
    MergeWorker, ValidationIssue, ValidationResult, ValidationWorker,
    EXCEL_MAX_ROWS, XLS_MAX_ROWS, OUTPUT_SUFFIXES, SUPPORTED_SUFFIXES, discover_excel_files, destination_stamp, result_path_for,
)


def _display_path(path: Path | str) -> str:
    """화면·로그·클립보드의 경로만 Windows 표기로 통일한다."""
    return str(PureWindowsPath(path))


def _format_elapsed(elapsed_seconds: float) -> str:
    """진행 바와 요약 바의 경과 시간 표기를 'N분 NN초' 또는 'N초'로 통일한다."""
    total_seconds = max(0, int(elapsed_seconds))
    minutes, seconds = divmod(total_seconds, 60)
    return f"{minutes}분 {seconds:02d}초" if minutes else f"{seconds}초"


APP_NAME = "HapXell"
ORGANIZATION_NAME = "JungJun-hwa"
FILE_CHANGED_REVALIDATION_MESSAGE = (
    "검증 후 원본 파일 또는 제출 파일이 변경되었습니다. 파일검증을 다시 실행하십시오."
)
REVALIDATION_MESSAGE = "설정 또는 파일이 변경되었습니다. 다시 검증해 주세요."


@dataclass
class FileRecord:
    path: Path
    checked: bool = True
    size: int = 0
    modified: str = "-"
    stamp: FileStamp | None = None
    row_count: int | str = "-"
    status: str = "대기"


@dataclass(frozen=True)
class ValidationDisplay:
    """Keep only the small portion needed to show an earlier validation."""

    base_path: Path
    base_ok: bool
    file_results: dict[str, FileValidation]
    issues: list[ValidationIssue]

    @classmethod
    def from_result(cls, result: ValidationResult) -> ValidationDisplay:
        return cls(result.base_path, result.base_ok, result.file_results, result.issues)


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
    HEADERS = ("", "제출 파일", "수정일시", "크기", "데이터 행 개수", "검증결과")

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
        if orientation == Qt.Orientation.Horizontal and section == 4:
            if role == Qt.ItemDataRole.FontRole:
                font = QApplication.font()
                font.setPointSizeF(max(8, font.pointSizeF() - 1))
                return font
            if role == Qt.ItemDataRole.TextAlignmentRole:
                return Qt.AlignmentFlag.AlignCenter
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
        checked = value in (Qt.CheckState.Checked, Qt.CheckState.Checked.value)
        if self.records[index.row()].checked == checked:
            return True
        self.records[index.row()].checked = checked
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
        if all(record.checked == checked for record in self.records):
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
        if logical_index == 4:
            painter.setFont(self.file_model.headerData(4, Qt.Orientation.Horizontal, Qt.ItemDataRole.FontRole))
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
        self.setToolTip("")
        self._update_text()
        self.updateGeometry()

    def sizeHint(self) -> QSize:
        hint = super().sizeHint()
        if self.full_text:
            return QSize(self.fontMetrics().horizontalAdvance(self.full_text) + 18, hint.height())
        return hint

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._update_text()

    def _update_text(self) -> None:
        available = self.width() - 16  # 좌우 여백과 테두리
        if available <= 0 or self.fontMetrics().horizontalAdvance(self.full_text) <= available:
            shown = self.full_text
            self.setToolTip("")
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
            self.setToolTip(self.full_text)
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


class IssueGridTable(QTableWidget):
    """검증 결과를 컴팩트하게 보여주고 바깥 스크롤과 휠이 충돌하지 않는 미니 그리드."""

    ROW_HEIGHT = 23
    HEADER_HEIGHT_SINGLE = 24
    HEADER_HEIGHT_DOUBLE = 36
    MIN_COL_WIDTH = 54
    DEFAULT_MAX_COL_WIDTH = 170
    DEFAULT_VISIBLE_ROWS = 5

    def __init__(self, payload: dict[str, object], parent=None):
        super().__init__(0, 0, parent)
        self._payload = payload
        self._has_row_headers = bool(payload.get("row_headers"))
        self._header_height = self.HEADER_HEIGHT_SINGLE
        self._expanded = False
        self._first_problem_col: int | None = None

        self.setObjectName("issueGridTable")
        font = self.font()
        if font.pointSize() > 0:
            font.setPointSize(max(8, font.pointSize() - 1))
            self.setFont(font)
        self.setFrameShape(QFrame.Shape.Box)
        self.setShowGrid(True)
        self.setWordWrap(False)
        self.setTextElideMode(Qt.TextElideMode.ElideRight)
        self.setAlternatingRowColors(False)
        self.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.verticalHeader().hide()
        self.verticalHeader().setDefaultSectionSize(self.ROW_HEIGHT)
        self.verticalHeader().setMinimumSectionSize(self.ROW_HEIGHT)
        self.horizontalHeader().setHighlightSections(False)
        self.horizontalHeader().setDefaultAlignment(Qt.AlignmentFlag.AlignCenter)
        self.horizontalHeader().setStretchLastSection(False)
        self.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.setStyleSheet(
            "QTableWidget#issueGridTable { background: #ffffff; color: #1f2937;"
            " gridline-color: #d4dae3; border: 1px solid #cbd5e1; }"
            "QTableWidget#issueGridTable::item { padding: 1px 6px; }"
            "QTableWidget#issueGridTable QHeaderView::section {"
            " background: #f1f5f9; color: #1e293b; font-weight: bold;"
            " border: none; border-right: 1px solid #cbd5e1; border-bottom: 1px solid #cbd5e1;"
            " padding: 2px 6px; }"
        )
        self.horizontalScrollBar().rangeChanged.connect(self._update_table_height)
        self._populate(payload)

    def wheelEvent(self, event) -> None:
        # 세로 스크롤은 바깥 QScrollArea에 위임하여 이중 스크롤 갇힘을 방지한다.
        event.ignore()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._update_table_height()

    def _populate(self, payload: dict[str, object]) -> None:
        raw_columns = [str(c) for c in (payload.get("columns") or ())]
        raw_tooltips = [str(t) for t in (payload.get("column_tooltips") or ())]
        row_headers = [str(r) for r in (payload.get("row_headers") or ())]
        rows = list(payload.get("rows") or ())
        highlights = list(payload.get("highlights") or ())
        max_col_width = int(payload.get("max_col_width") or self.DEFAULT_MAX_COL_WIDTH)

        offset = 1 if row_headers else 0
        headers = (["구분"] if row_headers else []) + raw_columns
        header_tooltips = (["구분"] if row_headers else []) + [
            raw_tooltips[i] if i < len(raw_tooltips) else raw_columns[i]
            for i in range(len(raw_columns))
        ]

        has_multiline_header = any("\n" in label for label in headers)
        self._header_height = self.HEADER_HEIGHT_DOUBLE if has_multiline_header else self.HEADER_HEIGHT_SINGLE
        self.horizontalHeader().setFixedHeight(self._header_height)

        self.setRowCount(len(rows))
        self.setColumnCount(len(headers))
        for col_idx, label in enumerate(headers):
            header_item = QTableWidgetItem(label)
            header_item.setToolTip(header_tooltips[col_idx])
            self.setHorizontalHeaderItem(col_idx, header_item)

        highlight_map: dict[tuple[int, int], str] = {}
        for r_idx, c_idx, tone in highlights:
            highlight_map[(int(r_idx), int(c_idx))] = str(tone)

        error_bg = QBrush(QColor("#fde8e8"))
        error_fg = QBrush(QColor("#b42318"))
        warning_bg = QBrush(QColor("#fef3c7"))
        warning_fg = QBrush(QColor("#92400e"))
        muted_fg = QBrush(QColor("#64748b"))
        row_hdr_bg = QBrush(QColor("#f8fafc"))
        row_hdr_fg = QBrush(QColor("#334155"))

        for r_idx, row_vals in enumerate(rows):
            self.setRowHeight(r_idx, self.ROW_HEIGHT)
            if row_headers:
                label_text = row_headers[r_idx] if r_idx < len(row_headers) else ""
                label_item = QTableWidgetItem(label_text)
                label_item.setToolTip(label_text)
                label_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                label_item.setBackground(row_hdr_bg)
                label_item.setForeground(row_hdr_fg)
                label_font = self.font()
                label_font.setBold(True)
                label_item.setFont(label_font)
                self.setItem(r_idx, 0, label_item)
            for c_idx, cell_val in enumerate(row_vals):
                text = str(cell_val)
                item = QTableWidgetItem(text)
                item.setToolTip(text)
                if not row_headers and c_idx == 0 and text.endswith("행"):
                    item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                elif row_headers:
                    item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                else:
                    item.setTextAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
                tone = highlight_map.get((r_idx, c_idx))
                if tone == "error":
                    item.setBackground(error_bg)
                    item.setForeground(error_fg)
                    cell_font = self.font()
                    cell_font.setBold(True)
                    item.setFont(cell_font)
                elif tone == "warning":
                    item.setBackground(warning_bg)
                    item.setForeground(warning_fg)
                    cell_font = self.font()
                    cell_font.setBold(True)
                    item.setFont(cell_font)
                elif tone == "muted":
                    item.setForeground(muted_fg)
                    cell_font = self.font()
                    cell_font.setItalic(True)
                    item.setFont(cell_font)
                self.setItem(r_idx, c_idx + offset, item)

        metrics = self.fontMetrics()
        header_font = self.font()
        header_font.setBold(True)
        header_metrics = self.horizontalHeader().fontMetrics()
        for col_idx in range(len(headers)):
            header_width = max(
                (header_metrics.horizontalAdvance(line) for line in headers[col_idx].split("\n")),
                default=0,
            ) + 20
            content_width = 0
            for r_idx in range(len(rows)):
                item = self.item(r_idx, col_idx)
                if item is not None:
                    content_width = max(content_width, metrics.horizontalAdvance(item.text()) + 20)
            if row_headers and col_idx == 0:
                width = min(92, max(52, header_width, content_width))
            elif not row_headers and col_idx == 0 and headers[0].endswith("행"):
                width = min(90, max(58, header_width, content_width))
            else:
                width = min(max_col_width, max(self.MIN_COL_WIDTH, header_width, content_width))
            self.setColumnWidth(col_idx, width)

        first_col = payload.get("first_problem_col")
        if isinstance(first_col, int) and 0 <= first_col < len(raw_columns):
            self._first_problem_col = first_col + offset
        self.set_expanded(False)
        if self._first_problem_col is not None and self.rowCount() > 0:
            QTimer.singleShot(0, self, self._scroll_to_first_problem)

    def _scroll_to_first_problem(self) -> None:
        if self._first_problem_col is None or self.rowCount() == 0:
            return
        if self._first_problem_col >= self.columnCount():
            return
        target = self.item(0, self._first_problem_col)
        if target is not None:
            self.scrollToItem(target, QAbstractItemView.ScrollHint.PositionAtCenter)

    def can_collapse(self) -> bool:
        return False

    def set_expanded(self, expanded: bool) -> None:
        self._expanded = expanded or not self.can_collapse()
        for r_idx in range(self.rowCount()):
            self.setRowHidden(r_idx, not self._expanded and r_idx >= self.DEFAULT_VISIBLE_ROWS)
        self._update_table_height()

    def visible_row_count(self) -> int:
        return sum(1 for r_idx in range(self.rowCount()) if not self.isRowHidden(r_idx))

    def _update_table_height(self, *_args) -> None:
        visible_rows = self.visible_row_count()
        hbar = self.horizontalScrollBar()
        hbar_needed = hbar.maximum() > hbar.minimum()
        hbar_height = (hbar.sizeHint().height() or 16) if hbar_needed else 0
        frame_height = self.frameWidth() * 2
        total_height = self._header_height + visible_rows * self.ROW_HEIGHT + hbar_height + frame_height + 2
        if self.height() != total_height or self.minimumHeight() != total_height:
            self.setFixedHeight(total_height)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"{APP_NAME} {APP_VERSION}")
        self.resize(880, 740)
        self.setStyleSheet(
            "QToolTip { background-color: #ffffe1; color: #202020; border: 1px solid #767676; padding: 2px 4px; }"
        )
        self.settings = QSettings()
        self.folder_path: Path | None = None
        self.available_files: list[Path] = []
        self.base_file_path: Path | None = None
        self.external_base_path: Path | None = None
        self.validation_result: ValidationResult | None = None
        self._display_validation: ValidationDisplay | None = None
        self._display_is_historical = False
        self._revalidation_required = False
        self._previous_validation_result: ValidationResult | None = None
        self._merged_output_path: Path | None = None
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
        self._base_analysis = None
        self._last_rows = {}
        self._base_watcher = QFileSystemWatcher(self)
        self._base_watcher.fileChanged.connect(self._base_file_changed)
        self._row_timer = QTimer(self)
        self._row_timer.setInterval(80)
        self._row_timer.timeout.connect(self._show_base_rows)
        self._validation_cancel_requested = False
        self._csv_retry_pending = False
        self._csv_retry_in_progress = False
        self._pending_csv_merge: ValidationResult | None = None
        self._header_manually_selected = False
        self._loading_ui = False
        self._build_ui()
        self._restore_settings()
        self._update_mode_ui()
        self._update_output_suffix_ui()

    def _build_ui(self) -> None:
        menu_bar = self.menuBar()
        menu_bar.setNativeMenuBar(False)
        menu_bar.setStyleSheet(
            "QMenuBar { background: #f8f8f8; border-bottom: 1px solid #d4d4d4; padding: 1px 4px; }"
            "QMenuBar::item { padding: 2px 8px; background: transparent; color: #202020; }"
            "QMenuBar::item:selected { background: #e5f1fb; border: 1px solid #cce4f7; }"
        )
        self.about_action = menu_bar.addAction("프로그램 정보")
        self.about_action.triggered.connect(self._show_about_dialog)

        central = QWidget(self)
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(16, 8, 16, 16)
        root.setSpacing(6)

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

        self.summary_bar = QFrame()
        self.summary_bar.setObjectName("validationSummary")
        self.summary_bar.setFixedHeight(max(28, self.fontMetrics().height() + 6))
        summary_bar_layout = QHBoxLayout(self.summary_bar)
        summary_bar_layout.setContentsMargins(10, 2, 10, 2)
        summary_bar_layout.setSpacing(12)
        self.summary_state = QLabel("검증 전")
        summary_bar_layout.addWidget(self.summary_state)
        self.summary_parts = [QLabel() for _ in range(5)]
        for label in self.summary_parts:
            summary_bar_layout.addWidget(label)
            label.hide()
        summary_bar_layout.addSpacing(max(0, self.fontMetrics().horizontalAdvance("가나") - 2 * summary_bar_layout.spacing()))
        self.summary_hint = ElidedLabel()
        self.summary_hint.setMinimumWidth(0)
        self.summary_hint.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.summary_hint.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        self.summary_hint.set_full_text("검증결과를 확인하시려면 해당 행을 클릭하세요!")
        summary_bar_layout.addWidget(self.summary_hint, 1)
        summary_bar_layout.addStretch()
        self.summary_hint.hide()
        root.addWidget(self.summary_bar)

        self.file_model = FileTableModel(self)
        self.file_model.checkedChanged.connect(self._selection_changed)
        self.table = QTableView()
        self.table.setStyleSheet(
            "QTableView { background-color: #ffffff; color: #202020;"
            " gridline-color: #c8c8c8; border: 1px solid #b8b8b8;"
            " selection-background-color: #dcecff; selection-color: #202020; }"
            "QTableView::item { padding: 3px 4px; }"
            "QHeaderView::section { background-color: #f0f0f0; color: #202020;"
            " border: none; padding: 1px 2px; }"
        )
        self.table.setModel(self.file_model)
        self._details_timer = QTimer(self)
        self._details_timer.setSingleShot(True)
        self._details_timer.setInterval(20)
        self._details_timer.timeout.connect(self._update_file_details)
        self.table.selectionModel().selectionChanged.connect(self._queue_file_details)
        self.table.setItemDelegateForColumn(0, CenteredCheckBoxDelegate(self.table))
        self.table.setAlternatingRowColors(False)
        self.table.setShowGrid(True)
        self.table.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOn)
        self.table.verticalHeader().show()
        self.table.verticalHeader().setMinimumWidth(32)
        self.table.verticalHeader().setDefaultAlignment(Qt.AlignmentFlag.AlignCenter)
        self.table.verticalHeader().setDefaultSectionSize(28)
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
        for section, width in ((1, 380), (2, 117), (3, 68), (4, 90)):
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
        log_layout.setContentsMargins(9, 2, 9, 9)
        log_layout.setSpacing(6)
        self.btn_output_path = QPushButton("병합결과 파일경로 ▾")
        self.btn_output_path.setEnabled(False)
        self.btn_output_path.setAccessibleName("병합 결과 파일 경로 메뉴")
        self.btn_output_path.clicked.connect(self._show_output_path_menu)

        self.output_path_menu = QMenu(self)
        path_widget = QWidget()
        path_layout = QHBoxLayout(path_widget)
        path_layout.setContentsMargins(8, 4, 8, 4)
        self.output_path_field = QLineEdit()
        self.output_path_field.setReadOnly(True)
        self.output_path_field.setFixedWidth(410)
        self.output_path_field.setAccessibleName("병합 결과 파일 경로")
        path_layout.addWidget(self.output_path_field)
        path_action = QWidgetAction(self.output_path_menu)
        path_action.setDefaultWidget(path_widget)
        self.output_path_menu.addAction(path_action)
        self.output_path_menu.addSeparator()
        self.copy_output_path_action = self.output_path_menu.addAction("경로 복사")
        self.copy_output_path_action.triggered.connect(self._copy_output_path)
        self.copy_output_path_action.setEnabled(False)
        self.open_output_folder_action = self.output_path_menu.addAction("폴더 열기")
        self.open_output_folder_action.triggered.connect(self._open_output_folder)
        self.open_output_folder_action.setEnabled(False)

        selected_pane = QWidget()
        selected_layout = QVBoxLayout(selected_pane)
        selected_layout.setContentsMargins(0, 0, 0, 0)
        selected_layout.setSpacing(4)
        self.selected_file_title = QLabel("선택한 제출 파일")
        self.selected_issue_badge = QLabel()
        self.selected_issue_badge.hide()
        selected_header = QHBoxLayout()
        selected_header.setContentsMargins(0, 0, 0, 0)
        selected_header.setSpacing(6)
        selected_header.addWidget(self.selected_file_title)
        selected_header.addWidget(self.selected_issue_badge)
        selected_header.addStretch()
        self.btn_full_record = QPushButton("검증 상세")
        self.btn_full_record.setEnabled(False)
        self.btn_full_record.clicked.connect(self._show_selected_record)
        selected_header.addWidget(self.btn_full_record)
        self.btn_save_log = QPushButton("기록 저장")
        self.btn_save_log.clicked.connect(self.save_log)
        selected_header.addWidget(self.btn_save_log)
        selected_header.addSpacing(12)
        selected_header.addWidget(self.btn_output_path)
        selected_layout.addLayout(selected_header)
        self.issue_scroll = QScrollArea()
        self.issue_scroll.setWidgetResizable(True)
        self.issue_scroll.setStyleSheet("QScrollArea { background: white; border: 1px solid #b8b8b8; }")
        self.issue_scroll.viewport().setStyleSheet("background: white;")
        self.issue_container = QWidget()
        self.issue_container.setObjectName("issueContainer")
        self.issue_container.setStyleSheet("QWidget#issueContainer { background: white; }")
        self.issue_layout = QVBoxLayout(self.issue_container)
        self.issue_layout.setContentsMargins(8, 8, 8, 8)
        self.issue_layout.setSpacing(6)
        self.issue_scroll.setWidget(self.issue_container)
        selected_layout.addWidget(self.issue_scroll)
        log_layout.addWidget(selected_pane, 1)

        self.log = QPlainTextEdit(log_box)
        self.log.setReadOnly(True)
        self.log.hide()
        log_box.setMinimumHeight(120)
        self.result_splitter.addWidget(log_box)
        self.result_splitter.setChildrenCollapsible(False)
        self.result_splitter.setStretchFactor(0, 0)
        self.result_splitter.setStretchFactor(1, 1)
        table_height_8_rows = 30 + 28 * 8 + 2 + 4
        progress_height = max(24, self.btn_validate.sizeHint().height()) + 2
        self.result_splitter.setSizes([table_height_8_rows + progress_height, 223])
        self._clear_summary()
        self._update_file_details()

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
            self.folder_edit.setText(_display_path(self.folder_path))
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
        self._cancel_base_rows()
        self._watch_base(None)
        self.settings.setValue("window/geometry", self.saveGeometry())
        event.accept()

    def select_folder(self) -> None:
        folder = QFileDialog.getExistingDirectory(self, "취합 폴더 선택", str(self.folder_path or Path.home()))
        if not folder:
            return
        self.log.clear()
        self.folder_path = Path(folder)
        self.folder_edit.setText(_display_path(self.folder_path))
        self.settings.setValue("paths/input_folder", str(self.folder_path))
        self.load_folder()

    def refresh_folder(self) -> None:
        if not self.folder_path or not self.folder_path.is_dir():
            QMessageBox.warning(self, "확인", "먼저 취합 폴더를 선택하십시오.")
            return
        self.load_folder(preserve_base_selection=True)
        if self.validation_result is not None:
            return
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
            QMessageBox.warning(parent, f"{kind} 열기", f"경로를 확인할 수 없습니다.\n{_display_path(path)}")
            return False
        if not QDesktopServices.openUrl(QUrl.fromLocalFile(str(path))):
            message = "폴더를 열 수 없습니다." if folder else "파일을 열 수 없습니다."
            QMessageBox.warning(parent, f"{kind} 열기", f"{message}\n{_display_path(path)}")
            return False
        return True

    def load_folder(self, preserve_base_selection: bool = False) -> None:
        if not self.folder_path:
            return
        previous_result = self.validation_result if preserve_base_selection else None
        selected_rows = self.table.selectionModel().selectedRows()
        selected_path = (self.file_model.records[selected_rows[0].row()].path
                         if selected_rows and selected_rows[0].row() < len(self.file_model.records) else None)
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
                self.base_combo.addItem(_display_path(self.base_file_path), str(self.base_file_path))
            selected = self.base_combo.findData(str(self.base_file_path)) if self.base_file_path else 0
            self.base_combo.setCurrentIndex(max(0, selected))
            self.base_combo.setToolTip(_display_path(self.base_file_path) if self.base_file_path else "")
            if self.base_file_path is None:
                self.last_data_row_value.setText("-")
                self.key_table.set_headers([])
        finally:
            self._loading_ui = False
        self._refresh_file_records(preserve_checks=preserve_base_selection)
        message = "취합 폴더를 새로 고침했습니다." if preserve_base_selection else "취합 폴더를 불러왔습니다."
        if previous_result is not None and self._validation_quick_current(previous_result):
            self.file_model.apply_validation(previous_result.file_results)
            self._watch_base(self.base_file_path)
            if selected_path is not None:
                for row, record in enumerate(self.file_model.records):
                    if record.path == selected_path:
                        self.table.selectRow(row)
                        break
            self._show_percent(100)
            self.elapsed_label.setText(_format_elapsed(previous_result.elapsed))
            self.progress_label.setText("파일검증 완료")
            self._update_file_details()
        else:
            self._invalidate_validation(REVALIDATION_MESSAGE if previous_result else message)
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
                self.base_combo.addItem(_display_path(path), str(path))
                index = self.base_combo.count() - 1
            self.base_combo.setCurrentIndex(index)
        finally:
            self._loading_ui = False
        self._base_changed(index)

    def _base_changed(self, _index: int) -> None:
        if self._loading_ui:
            return
        data = self.base_combo.currentData()
        selected_path = Path(data).resolve() if data else None
        if selected_path == self.base_file_path:
            return
        had_validation = self.validation_result is not None
        self._header_manually_selected = False
        self.base_file_path = selected_path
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
        self.base_combo.setToolTip(_display_path(self.base_file_path) if self.base_file_path else "")
        self.last_data_row_value.setText("-")
        self.key_table.set_headers([])
        if not self.base_file_path:
            self._clear_pending_preview()
            self._refresh_file_records(base_change=True)
            self._invalidate_validation("원본 파일을 선택하십시오.")
            return
        self._refresh_file_records(base_change=True)
        self._invalidate_validation(REVALIDATION_MESSAGE if had_validation else "원본 파일이 선택되었습니다.")
        self._start_base_inspection(None, auto_detect=True)

    def _header_changed(self, _index: int) -> None:
        if self._loading_ui or not self.base_file_path:
            return
        self._header_manually_selected = True
        self._invalidate_validation(REVALIDATION_MESSAGE if self.validation_result else "헤더 행이 변경되었습니다.")
        self.last_data_row_value.setText("-")
        self.key_table.set_headers([])
        self._start_base_inspection(
            self.header_combo.currentIndex() + 1, auto_detect=False
        )

    def _clear_pending_preview(self) -> None:
        self._watch_base(None)
        self._cancel_base_rows()
        self._preview_timer.stop()
        self._stop_progress()
        self._show_percent(0)
        self.elapsed_label.setText("0초")
        self._inspection_serial += 1
        self._pending_inspection = None
        if self._thread is None:
            self.btn_validate.setEnabled(True)

    def _watch_base(self, path):
        watched = self._base_watcher.files()
        if watched:
            self._base_watcher.removePaths(watched)
        if path is not None:
            self._base_watcher.addPath(str(path))

    def _base_file_changed(self, filename):
        # 검증·저장 중에는 작업자 자체의 내용 지문 검사와 완료 처리를 우선한다.
        if (self._close_pending or Path(filename) != self.base_file_path
                or isinstance(self._worker, (ValidationWorker, MergeWorker))):
            return
        if (self._display_is_historical or
                (self.validation_result is not None and
                 self._validation_quick_current(self.validation_result))):
            # A watcher signal alone does not establish that the input changed.
            if str(self.base_file_path) not in self._base_watcher.files():
                self._base_watcher.addPath(str(self.base_file_path))
            return
        self._invalidate_validation(REVALIDATION_MESSAGE)
        self._start_base_inspection(
            self.header_combo.currentIndex() + 1 if self._header_manually_selected else None,
            auto_detect=not self._header_manually_selected,
        )

    def _start_base_inspection(
        self, forced_header_row: int | None, auto_detect: bool
    ) -> None:
        if not self.base_file_path:
            return
        self._inspection_serial += 1
        self._pending_inspection = (self.base_file_path, forced_header_row, auto_detect, self._inspection_serial)
        self._watch_base(self.base_file_path)
        self._cancel_base_rows()
        self.last_data_row_value.setText("확인 중…")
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
        # 표본 확인 후에도 마지막 행이 표시될 때까지 선택 시점의 시계를 유지한다.
        self.progress_label.setText("마지막 데이터 행 확인 중…")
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
        # 표본 분석만 UI를 잠근다. 전체 원본 분석은 검증과 공유한다.
        if self.base_file_path:
            header = self.header_combo.currentIndex() + 1
            key = (self.base_file_path, header, inspection.stamp)
            if key in self._last_rows:
                self.last_data_row_value.setText(self._last_rows[key])
                self._finish_base_progress("원본 분석 완료 (캐시)")
                return
            self._base_analysis = BaseAnalysis(
                self.base_file_path, header,
                "left" if self.radio_left.isChecked() else "union",
                isolated=inspection.isolated, stamp=inspection.stamp,
            )
            self._row_timer.start()

    def _finish_base_progress(self, message, success=True):
        if not self._elapsed_timer.isActive() or isinstance(self._worker, (ValidationWorker, MergeWorker)):
            return
        self._stop_progress(completed=success)
        self.progress_label.setText(REVALIDATION_MESSAGE if (success and self._revalidation_required) else message)
        if self.elapsed_label.text() == "0초":
            self.elapsed_label.setText("1초 미만")

    def _cancel_base_rows(self):
        self._row_timer.stop()
        if self._base_analysis is not None:
            self._base_analysis.cancel()
            self._base_analysis = None

    def _show_base_rows(self):
        task = self._base_analysis
        if task is None or not task.future.done():
            return
        self._row_timer.stop()
        if (task.path != self.base_file_path or task.header != self.header_combo.currentIndex() + 1
                or self.validation_result is not None or self._close_pending):
            return
        if task.future.cancelled() or task.future.exception():
            self.last_data_row_value.setText("확인 불가")
            self._finish_base_progress("마지막 데이터 행 확인 실패", success=False)
            return
        stamp, _, last = task.future.result()
        self._remember_last_row(task.path, task.header, stamp, last)
        self._finish_base_progress("원본 분석 완료")

    def _remember_last_row(self, path, header, stamp, last):
        text = f"{last:,}행" if last is not None else "없음"
        self.last_data_row_value.setText(text)
        if stamp is not None:
            if len(self._last_rows) >= 64:
                self._last_rows.pop(next(iter(self._last_rows)))
            self._last_rows[path, header, stamp] = text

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
            self.last_data_row_value.setText("확인 불가")
            QMessageBox.warning(self, "헤더 행 오류", message)

    def _configuration_changed(self, _checked=False) -> None:
        if self._loading_ui:
            return
        if self.sender() in (self.radio_union, self.radio_left) and not _checked:
            return
        self._update_mode_ui()
        self.settings.setValue("merge/left_mode", self.radio_left.isChecked())
        self._invalidate_validation(REVALIDATION_MESSAGE if self.validation_result else "병합 설정이 변경되었습니다.")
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

    def _clear_summary(self) -> None:
        self._set_summary("", [])

    def _set_summary(self, state: str, parts: list[str], tone: str = "neutral", *, show_result_hint: bool = False) -> None:
        foreground = {
            "neutral": "#303030", "success": "#176b37",
            "warning": "#8b5400", "error": "#a32118",
        }[tone]
        self.summary_bar.setStyleSheet(
            "QFrame#validationSummary { background: white; border: 1px solid #b8b8b8; }"
        )
        self.summary_state.setText(state)
        self.summary_state.setVisible(bool(state))
        self.summary_state.setStyleSheet(f"font-weight: bold; color: {foreground};")
        self.summary_hint.setVisible(show_result_hint)
        for label, part in zip(self.summary_parts, parts + [""] * len(self.summary_parts)):
            label.setText(part)
            label.setVisible(bool(part))
            if part.startswith("오류") or part.startswith("원본 오류"):
                label.setStyleSheet("background: #fce0dd; color: #a32118; border-radius: 8px; padding: 2px 6px;")
            elif part.startswith("경고") or part.startswith("기준값 변경"):
                label.setStyleSheet("background: #ffedc7; color: #8b5400; border-radius: 8px; padding: 2px 6px;")
            else:
                label.setStyleSheet("color: #303030; padding: 2px 0;")

    def _selection_changed(self) -> None:
        if not self._loading_ui:
            self._invalidate_validation(REVALIDATION_MESSAGE if self.validation_result else "선택 파일이 변경되었습니다.")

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
        self._merge_error_issue = None
        self.validation_result = None
        self._previous_validation_result = None
        self._display_validation = None
        self._display_is_historical = False
        self._revalidation_required = (reason == REVALIDATION_MESSAGE)
        self.btn_merge.setEnabled(False)
        self.file_model.reset_validation()
        if reason:
            self._set_output_path(None)
            self._clear_summary()
        self._update_file_details()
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

    def start_validation(self, *, csv_retry=False) -> None:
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
        self._previous_validation_result = self.validation_result
        self.validation_result = None
        self._revalidation_required = False
        self.btn_merge.setEnabled(False)
        if self._previous_validation_result is None:
            self._display_validation = None
            self._display_is_historical = False
            self.file_model.reset_validation()
        self.log.clear()
        self._set_output_path(None)
        self._clear_summary()
        self._update_file_details()
        if self._base_analysis is None and self.last_data_row_value.text() in ("-", "확인 불가"):
            self.last_data_row_value.setText("확인 중…")
        self._log("===== 파일검증 시작 =====")
        if self._base_analysis is not None and self._base_analysis.isolated:
            self._row_timer.stop()
            self._base_analysis.cancel()
            if self.last_data_row_value.text() == "확인 중…":
                self.last_data_row_value.setText("검증 중")
        self._csv_retry_in_progress = csv_retry
        self._start_worker(
            ValidationWorker("left" if self.radio_left.isChecked() else "union",
                             self.base_file_path, files, self.header_combo.currentIndex() + 1,
                             self.key_table.selected_keys() if self.radio_left.isChecked() else None,
                             self._selected_output_suffix(), analysis=self._base_analysis),
            self._validation_completed,
        )

    def _validation_summary(self, result: ValidationResult) -> tuple[str, list[str], str, bool]:
        if result.base_ok:
            normal_count = len(result.files) - len(result.warning_paths) - len(result.error_paths)
            parts = [
                f"선택 {len(result.files):,}개", f"정상 {normal_count:,}개",
                f"경고 {len(result.warning_paths):,}개", f"오류 {len(result.error_paths):,}개",
                f"검증 시간 {_format_elapsed(result.elapsed)}",
            ]
            state = "검증 완료"
            tone = ("error" if result.error_paths else "warning" if result.warning_paths or result.output_error
                    else "success")
        else:
            base_errors = sum(issue.severity == "오류" and issue.file_name == result.base_path.name
                              for issue in result.issues)
            parts = [f"선택 {len(result.files):,}개", f"원본 오류 {base_errors:,}건",
                     f"검증 시간 {_format_elapsed(result.elapsed)}"]
            state, tone = "검증 중단", "error"
        hint = any(issue.severity in {"경고", "오류"} for issue in result.issues)
        return state, parts, tone, hint

    def _restore_previous_validation(self, *, input_changed: bool = False) -> bool:
        previous = self._previous_validation_result
        self._previous_validation_result = None
        if previous is None or input_changed or not self._validation_quick_current(previous):
            self._invalidate_validation()
            return False
        self.validation_result = previous
        self._display_validation = ValidationDisplay.from_result(previous)
        self._display_is_historical = False
        state, parts, tone, hint = self._validation_summary(previous)
        self._set_summary(state, parts, tone, show_result_hint=hint)
        self.btn_merge.setEnabled(self._can_merge(previous))
        self._update_file_details()
        return True

    @Slot(object)
    def _validation_completed(self, result: ValidationResult) -> None:
        self._stop_progress(completed=not self._validation_cancel_requested,
                            cancelled=self._validation_cancel_requested)
        if self._close_pending:
            self._csv_retry_in_progress = False
            return
        if self._validation_cancel_requested:
            self._csv_retry_in_progress = False
            self.progress_label.setText("파일검증이 취소되었습니다.")
            if not self._restore_previous_validation():
                self._clear_summary()
            self._log("파일검증 취소 요청으로 검증 결과를 적용하지 않았습니다.")
            return
        self.progress_label.setText("파일검증 완료" if result.base_ok and result.normal_paths and not result.error_paths else "검증 오류 발견")
        self.btn_validate.setEnabled(False)
        self.validation_result = result
        self._previous_validation_result = None
        self._display_validation = ValidationDisplay.from_result(result)
        self._display_is_historical = False
        self._cancel_base_rows()
        if result.base_sheet is not None and result.base_ok:
            self._remember_last_row(result.base_path, result.header_row,
                                    result.stamps.get(str(result.base_path.resolve())), result.last_data_row)
        else:
            self.last_data_row_value.setText("확인 불가")
        self._last_validation_stamps = dict(result.stamps)
        self.file_model.apply_validation(result.file_results)
        self._update_file_details()
        self._log_issues(result.issues)
        self._log(f"선택 파일: {len(result.files):,}개")
        self._log(f"정상 파일: {len(result.normal_paths):,}개")
        self._log(f"경고 파일: {len(result.warning_paths):,}개")
        self._log(f"오류 파일: {len(result.error_paths):,}개")
        self._log(f"검증 시간: {result.elapsed:.2f}초")
        self._log("===== 파일검증 종료 =====")
        state, parts, tone, hint = self._validation_summary(result)
        self._set_summary(state, parts, tone, show_result_hint=hint)
        self.btn_merge.setEnabled(self._can_merge(result))
        csv_retry = self._csv_retry_in_progress
        self._csv_retry_in_progress = False
        if not result.base_ok:
            QMessageBox.critical(self, "원본 파일 오류", "원본 파일 검증에 실패했습니다. 아래 원본 파일 오류를 확인하십시오.")
        elif result.error_paths:
            QMessageBox.warning(self, "오류 파일 발견", "체크된 파일에 오류가 있어 병합할 수 없습니다.\n오류를 수정하거나 해당 파일의 체크를 해제한 뒤 다시 검증하십시오.")
        elif not result.normal_paths:
            QMessageBox.warning(self, "검증 실패", "정상으로 병합할 제출 파일이 없습니다.")
        elif result.output_error:
            self.progress_label.setText(result.output_error)
            if not self._offer_csv_for_xlsx_overflow(result):
                QMessageBox.warning(self, "저장 형식 변경 필요", result.output_error + "\n다른 형식을 선택하십시오. 파일검증 결과는 유지됩니다.")
        elif csv_retry and result.output_suffix == ".csv" and self._can_merge(result):
            # 사용자가 승인한 CSV 재검증에 한해 검증 스레드 정리 후 병합한다.
            self._pending_csv_merge = result
        else:
            QMessageBox.information(self, "검증 완료", "파일검증이 완료되었습니다.")

    def _can_merge(self, result: ValidationResult) -> bool:
        return bool(result.base_ok and not result.output_error and result.normal_paths and not result.error_paths)

    def _offer_csv_for_xlsx_overflow(self, result: ValidationResult) -> bool:
        suffix = result.output_suffix
        limit = XLS_MAX_ROWS if suffix == ".xls" else EXCEL_MAX_ROWS
        if suffix not in (".xlsx", ".xlsm", ".xls") or result.header_row + result.output_rows <= limit:
            return False
        message = (
            f"예상 병합 결과가 {result.header_row + result.output_rows:,}행으로 최대 {limit:,}행을\n"
            f"초과하므로 {suffix} 형식으로 저장할 수 없습니다.\n\n"
            "병합 결과를 새 파일에 생성으로 설정하고 .csv 형식으로\n"
            "다시 검증한 후 .csv 파일로 자동 병합하시겠습니까?"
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
            if self._thread is None:
                self.start_validation(csv_retry=True)
            else:
                self._csv_retry_pending = True
        return True

    def _validated_files_changed(self) -> bool:
        tracked = [
            path for path in [self.base_file_path, *self.file_model.checked_paths()]
            if path is not None and str(path.resolve()) in self._last_validation_stamps
        ]
        return any(not self._metadata_matches(path, self._last_validation_stamps[str(path.resolve())])
                   for path in tracked)

    @staticmethod
    def _metadata_matches(path: Path, stamp: FileStamp) -> bool:
        try:
            stat = path.stat()
            return (stat.st_size, stat.st_mtime_ns) == (stamp.size, stamp.mtime_ns)
        except OSError:
            return False

    def _validation_options_current(self, result: ValidationResult) -> bool:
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
        return True

    def _validation_quick_current(self, result: ValidationResult) -> bool:
        # UI checks stay cheap. MergeWorker also verifies full SHA-256 fingerprints.
        if not self._validation_options_current(result):
            return False
        required = {str(path.resolve()) for path in [result.base_path, *result.files]}
        return required.issubset(result.stamps) and all(
            self._metadata_matches(Path(path), stamp)
            for path, stamp in result.stamps.items()
        )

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
        if not self._validation_quick_current(result):
            self._invalidate_validation(REVALIDATION_MESSAGE)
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
        if self.radio_original.isChecked():
            expected = result.stamps[str(output.resolve())]
            if not already_merged and QMessageBox.question(
                self, "원본 파일 갱신", f"병합 결과로 아래 경로의 원본 파일을 갱신하시겠습니까?\n\n{_display_path(output)}",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.No,
            ) != QMessageBox.StandardButton.Yes:
                return
        else:
            target = self._choose_result_target(output, result)
            if target is None:
                self.progress_label.setText("결과 파일 저장을 취소했습니다.")
                self._log("결과 파일 저장을 취소했습니다.")
                return
            output, expected = target
        if not self._validation_quick_current(result):
            self._invalidate_validation(REVALIDATION_MESSAGE)
            QMessageBox.warning(self, "재검증 필요", "확인 중 파일이 변경되었습니다. 다시 검증하십시오.")
            return
        self._log("===== 병합 시작 =====")
        if output == result.base_path:
            self._watch_base(None)
        self._start_worker(MergeWorker(result, paths, output, expected), self._merge_completed)

    def _choose_result_target(self, output: Path, result: ValidationResult) -> tuple[Path, FileStamp | None] | None:
        """새 결과 파일의 이름 충돌을 해결하고 승인 시점의 파일 정보를 보관한다."""
        buttons = QMessageBox.StandardButton
        suffix = result.output_suffix
        inputs = {p.resolve() for p in [result.base_path, *result.files]}
        if output.suffix.lower() != suffix or output.resolve() in inputs:
            QMessageBox.warning(self, "저장 위치 확인", "결과 파일의 형식 또는 원본·제출 파일과의 이름 중복을 확인하십시오.")
            return None
        try:
            expected = destination_stamp(output)
            if expected is None:
                return output, None
            # 가장 작은 빈 번호를 제안하고, 저장 시에도 새 파일만 생성하도록 한다.
            number = 1
            while True:
                candidate = output.with_name(f"{output.stem}({number}){suffix}")
                if not candidate.exists() and not candidate.is_symlink() and candidate.resolve() not in inputs:
                    break
                number += 1
        except OSError as exc:
            QMessageBox.warning(self, "저장 대상 확인 실패", str(exc))
            return None
        answer = QMessageBox.question(
            self, "새 이름으로 저장",
            f"<p>동일한 이름의 파일이 존재합니다.<br>{html.escape(_display_path(output))}</p>"
            f"<p>새 이름: <b style='color:#0057d9'>{html.escape(candidate.name)}</b><br>"
            "위 새 이름으로 저장하시려면 Yes<br>"
            "기존 파일을 덮어쓰시려면 No<br>"
            "저장하지 않고 끝내시려면 Cancel을 클릭하세요.</p>",
            buttons.Yes | buttons.No | buttons.Cancel, buttons.Yes,
        )
        if answer == buttons.Yes:
            return candidate, None
        if answer == buttons.No:
            return output, expected
        return None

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
                raise FileNotFoundError(f"결과 파일을 찾을 수 없습니다.\n{_display_path(path)}")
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
        self._set_output_path(summary.output_path)
        self._log(f"결과 파일: {_display_path(summary.output_path)}")
        self._log(f"병합 파일: {summary.file_count:,}개")
        self._log(f"결과 행: {summary.row_count:,}행")
        if summary.warning_count:
            self._log(f"기준값 변경: {summary.warning_count:,}셀")
        self._log(f"처리 시간: {summary.elapsed:.2f}초")
        self._log("===== 병합 종료 =====")
        parts = [f"병합 파일 {summary.file_count:,}개", f"결과 {summary.row_count:,}행"]
        if summary.warning_count:
            parts.append(f"기준값 변경 {summary.warning_count:,}셀")
        parts.append(f"처리 시간 {_format_elapsed(summary.elapsed)}")
        self._set_summary("병합 완료", parts, "warning" if summary.warning_count else "success")
        if summary.output_path == self.base_file_path:
            if self.radio_union.isChecked():
                self.last_data_row_value.setText(f"{self.header_combo.currentIndex() + 1 + summary.row_count:,}행")
            # The input changed, so the result may be displayed only as a record.
            self.validation_result = None
            self._previous_validation_result = None
            self._display_is_historical = True
            self._update_file_details()
            # Reattach only after the completed state is visible. The thread-finished
            # signal can arrive before this slot and must not expose our own write.
            self._watch_base(self.base_file_path)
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
            f"결과: {_display_path(summary.output_path)}\n"
            f"파일 {summary.file_count:,}개 · 결과 {summary.row_count:,}행 · "
            f"처리 시간 {_format_elapsed(summary.elapsed)}"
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
        restore_base_watch = (
            isinstance(self._worker, MergeWorker)
            and self._worker.output_path == self.base_file_path
            and not self._close_pending
        )
        cancelled = bool(self._worker and self._worker.was_cancelled)
        self._stop_progress(cancelled=cancelled, failed=not cancelled)
        is_merge = isinstance(self._worker, MergeWorker)
        self.progress_label.setText("병합 실패" if is_merge else "검증 실패")
        if isinstance(self._worker, ValidationWorker):
            self._csv_retry_in_progress = False
            self._csv_retry_pending = False
        if isinstance(self._worker, ValidationWorker) and cancelled:
            self._log("===== 파일검증 취소 =====")
            self.progress_label.setText("파일검증이 취소되었습니다.")
            if not self._restore_previous_validation():
                self._clear_summary()
            return
        if is_merge and cancelled:
            self._log("===== 병합 취소 =====")
            self.progress_label.setText("병합이 취소되었습니다.")
            if self.validation_result is not None and not self._validation_quick_current(self.validation_result):
                self._invalidate_validation(REVALIDATION_MESSAGE)
                self._clear_summary()
            elif self.validation_result is not None:
                val_state, parts, tone, hint = self._validation_summary(self.validation_result)
                self._set_summary(val_state, parts, tone, show_result_hint=hint)
            else:
                self._clear_summary()
            if restore_base_watch:
                self._watch_base(self.base_file_path)
            return
        self._log(f"[오류] {message}")
        input_changed = any(part in message for part in (
            "검증 후 파일이 변경되었습니다", "병합 중 파일이 변경되었습니다",
            "검증 중 파일이 변경되었습니다", "읽는 중 파일이 변경되었습니다",
        ))
        if is_merge and self.validation_result is not None:
            input_changed = input_changed or not self._validation_quick_current(self.validation_result)
        if is_merge and input_changed:
            self._invalidate_validation(REVALIDATION_MESSAGE)
        elif is_merge and self.validation_result is not None:
            val_state, parts, tone, hint = self._validation_summary(self.validation_result)
            self._set_summary(val_state, parts, tone, show_result_hint=hint)
        elif not is_merge and self._restore_previous_validation(input_changed=input_changed):
            pass
        else:
            self._clear_summary()
        if is_merge:
            target_name = self.base_file_path.name if self.base_file_path else "병합 결과"
            self._merge_error_issue = ValidationIssue(
                "오류",
                target_name,
                "병합 실패",
                message,
                "열려 있는 병합결과 파일이 있으면 닫고, 파일 상태를 확인한 뒤 다시 병합하십시오.",
                view_type="text",
            )
            self._update_file_details()
        if restore_base_watch:
            self._watch_base(self.base_file_path)
        if self._close_pending:
            return
        QMessageBox.warning(self, "작업 취소" if cancelled else "작업 오류", message)

    def _begin_progress(self, message: str) -> None:
        self._cancel_pending = False
        self._merge_error_issue = None
        self.progress.setStyleSheet("")
        self._last_percent = 0
        self._started_at = time.monotonic()
        self._update_elapsed()
        self._elapsed_timer.start(1000)
        self._progress_updated(-1, message)

    def _update_elapsed(self) -> None:
        self.elapsed_label.setText(_format_elapsed(time.monotonic() - self._started_at))

    def _stop_progress(self, *, completed: bool = False, cancelled: bool = False, failed: bool = False) -> None:
        if self._elapsed_timer.isActive():
            self._update_elapsed()
            self._elapsed_timer.stop()
        if cancelled:
            self._show_percent(0)
            self.elapsed_label.setText("0초")
        elif completed:
            self._show_percent(100)
        elif not self.progress.maximum():
            self._show_percent(self._last_percent)
        if failed:
            self.progress.setStyleSheet(
                "QProgressBar { background: #f1f5f9; border: 1px solid #cbd5e1; border-radius: 2px; }"
                "QProgressBar::chunk { background: #dc2626; }"
            )
        self._cancel_pending = False

    def _show_percent(self, value: int) -> None:
        self.progress.setRange(0, 0 if value < 0 else 100)
        if value >= 0:
            self._last_percent = value
            self.progress.setValue(value)
        self.percent_label.setText(f"{self._last_percent}%")

    @Slot(int, str)
    def _progress_updated(self, value: int, message: str) -> None:
        if self._cancel_pending or not self._elapsed_timer.isActive():
            return
        # Negative values mean this stage has no measurable total.
        self._show_percent(value)
        self.progress_label.setText(message)

    @Slot()
    def _thread_finished(self) -> None:
        inspection_only = self._inspection_worker_active
        validation_worker = isinstance(self._worker, ValidationWorker)
        merge_worker = isinstance(self._worker, MergeWorker)
        pending = self._pending_csv_merge
        self._pending_csv_merge = None
        cancelled = self._validation_cancel_requested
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
            if (self.validation_result is None and self.last_data_row_value.text() == "검증 중"):
                self._cancel_base_rows()
                self.last_data_row_value.setText("확인 불가")
            elif (self.validation_result is None and self._base_analysis is None
                    and self.last_data_row_value.text() == "확인 중…"):
                self.last_data_row_value.setText("확인 불가")
        if self._close_pending:
            self.close()
        elif inspection_only:
            self._launch_pending_preview()
        elif cancelled:
            self._csv_retry_pending = False
        elif self._csv_retry_pending:
            self._csv_retry_pending = False
            self.start_validation(csv_retry=True)
        elif (validation_worker and pending is not None and pending is self.validation_result
              and self.radio_new.isChecked() and self._selected_output_suffix() == ".csv"):
            self._merge_button_clicked()

    def cancel_work(self) -> None:
        if self._worker and not self._cancel_pending:
            if isinstance(self._worker, (ValidationWorker, MergeWorker)):
                self._update_elapsed()
                task = "파일검증" if isinstance(self._worker, ValidationWorker) else "병합"
                self._log(f"{task} 취소 요청 시점 · 진행률 {self._last_percent}% · 경과 시간 {self.elapsed_label.text()}")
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
        self.btn_output_path.setEnabled(not busy and self._merged_output_path is not None)
        if busy:
            self.output_path_menu.hide()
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

    def _set_output_path(self, path: Path | None) -> None:
        self._merged_output_path = path
        self.output_path_field.setText(_display_path(path) if path else "")
        self.output_path_field.setCursorPosition(0)
        self.output_path_field.setToolTip(_display_path(path) if path else "")
        self.btn_output_path.setEnabled(path is not None)
        self.copy_output_path_action.setEnabled(path is not None)
        self.open_output_folder_action.setEnabled(path is not None)
        if path is None:
            self.output_path_menu.hide()

    def _show_output_path_menu(self) -> None:
        if self._merged_output_path is None:
            return
        menu_width = self.output_path_menu.sizeHint().width()
        button_right = self.btn_output_path.mapToGlobal(QPoint(self.btn_output_path.width(), 0)).x()
        selected_row_bottom = max(
            self.btn_full_record.mapToGlobal(QPoint(0, self.btn_full_record.height())).y(),
            self.btn_save_log.mapToGlobal(QPoint(0, self.btn_save_log.height())).y(),
            self.btn_output_path.mapToGlobal(QPoint(0, self.btn_output_path.height())).y(),
        )
        self.output_path_menu.popup(QPoint(button_right - menu_width, selected_row_bottom + 4))

    def _copy_output_path(self) -> None:
        if self._merged_output_path is not None:
            QApplication.clipboard().setText(_display_path(self._merged_output_path))

    def _open_output_folder(self) -> None:
        if self._merged_output_path is not None:
            self._open_local_path(self._merged_output_path.parent, self, folder=True)

    def _clear_issue_cards(self) -> None:
        while self.issue_layout.count():
            item = self.issue_layout.takeAt(0)
            if item.widget() is not None:
                item.widget().deleteLater()

    def _add_issue_message(self, message: str) -> None:
        label = QLabel(message)
        label.setWordWrap(True)
        self.issue_layout.addWidget(label)

    @staticmethod
    def _prepare_display_issues(issues: list[ValidationIssue]) -> list[ValidationIssue]:
        """동일 파일의 연속된 목록형 이슈(예: 병합된 셀)를 UI에서 하나의 표 카드로 묶는다."""
        grouped: list[ValidationIssue] = []
        for issue in issues:
            payload = issue.diff_payload if isinstance(issue.diff_payload, dict) else None
            group_key = payload.get("group_key") if payload else None
            if (
                group_key
                and grouped
                and grouped[-1].file_name == issue.file_name
                and grouped[-1].item == issue.item
                and grouped[-1].view_type == issue.view_type
                and isinstance(grouped[-1].diff_payload, dict)
                and grouped[-1].diff_payload.get("group_key") == group_key
            ):
                prev = grouped[-1]
                prev_payload = dict(prev.diff_payload)
                prev_rows = list(prev_payload.get("rows") or ())
                prev_highlights = list(prev_payload.get("highlights") or ())
                add_rows = list(payload.get("rows") or ())
                add_highlights = list(payload.get("highlights") or ())
                prev_total = int(prev_payload.get("total_count") or len(prev_rows))
                add_total = int(payload.get("total_count") or len(add_rows))
                for offset_r, row in enumerate(add_rows):
                    if len(prev_rows) >= 10:
                        break
                    new_row_idx = len(prev_rows)
                    prev_rows.append(row)
                    for hr, hc, tone in add_highlights:
                        if int(hr) == offset_r:
                            prev_highlights.append((new_row_idx, int(hc), str(tone)))
                prev_payload["rows"] = prev_rows
                prev_payload["highlights"] = prev_highlights
                prev_payload["total_count"] = prev_total + add_total
                prev_payload["shown_count"] = len(prev_rows)
                grouped[-1] = ValidationIssue(
                    severity=prev.severity,
                    file_name=prev.file_name,
                    item=prev.item,
                    detail=prev.detail,
                    action=prev.action,
                    sheet_name=prev.sheet_name,
                    cell_address=prev.cell_address,
                    expected_value=prev.expected_value,
                    actual_value=prev.actual_value,
                    view_type=prev.view_type,
                    diff_payload=prev_payload,
                )
            else:
                grouped.append(issue)
        return grouped

    @staticmethod
    def _issue_action_text(issue: ValidationIssue) -> str:
        action = issue.action
        if not action and issue.item == "이미 병합한 파일":
            return "다시 추가하지 않으려면 이 제출 파일의 체크를 해제하세요. 그대로 병합하면 데이터가 중복됩니다."
        if not action:
            return "내용을 확인한 뒤 필요한 경우 파일을 수정하고 다시 검증하십시오."
        return " ".join(action.split())

    def _add_issue_card(self, issue: ValidationIssue) -> None:
        if self.issue_layout.count():
            separator = QFrame()
            separator.setFrameShape(QFrame.Shape.HLine)
            separator.setStyleSheet("color: #d8d8d8;")
            self.issue_layout.addWidget(separator)

        payload = issue.diff_payload if isinstance(issue.diff_payload, dict) else None
        has_grid = bool(
            issue.view_type != "text"
            and payload
            and payload.get("columns")
            and payload.get("rows")
        )
        if not has_grid:
            self._add_text_issue_card(issue)
            return

        assert payload is not None
        card = QWidget()
        layout = QVBoxLayout(card)
        layout.setContentsMargins(6, 5, 6, 5)
        layout.setSpacing(4)

        is_error = issue.severity == "오류"
        accent = "#b42318" if is_error else "#a55300"
        action_text = self._issue_action_text(issue)
        header_label = QLabel(
            f"<span style='font-weight:bold; color:{accent};'>"
            f"[{html.escape(issue.severity)}] {html.escape(issue.item)}</span>"
            f" <span style='color:#475569;'>— 조치:</span> {html.escape(action_text)}"
        )
        header_label.setTextFormat(Qt.TextFormat.RichText)
        header_label.setWordWrap(True)
        layout.addWidget(header_label)

        table = IssueGridTable(payload, card)

        problem_summary = str(payload.get("problem_summary") or "").strip()
        total_count = payload.get("total_count")
        unit = str(payload.get("unit") or "건")
        show_badge = issue.view_type in {"row_preview", "cross_file_conflict", "value_diff", "cell_list", "title_diff"} or (
            isinstance(total_count, int) and total_count > len(payload.get("rows") or ())
        )

        if problem_summary or show_badge:
            meta_row = QHBoxLayout()
            meta_row.setContentsMargins(0, 0, 0, 0)
            meta_row.setSpacing(6)
            if show_badge and isinstance(total_count, int):
                badge_label = QLabel()
                badge_bg = "#fce8e6" if is_error else "#fef3c7"
                badge_fg = "#b42318" if is_error else "#92400e"
                badge_label.setStyleSheet(
                    f"background: {badge_bg}; color: {badge_fg};"
                    " border-radius: 6px; padding: 1px 6px; font-weight: bold;"
                )
                visible = table.visible_row_count()
                if issue.view_type == "cross_file_conflict":
                    shown_keys = int(payload.get("shown_count") or visible)
                    if total_count > shown_keys:
                        badge_label.setText(f"중복 기준값 총 {total_count:,}건 중 상위 {shown_keys:,}건 미리보기")
                    else:
                        badge_label.setText(f"중복 기준값 총 {total_count:,}건")
                elif issue.view_type == "title_diff":
                    shown_diff = int(payload.get("shown_count") or 0)
                    if total_count > shown_diff:
                        badge_label.setText(f"제목 차이 총 {total_count:,}행 중 상위 {shown_diff:,}행 미리보기")
                    else:
                        badge_label.setText(f"제목 차이 총 {total_count:,}행")
                elif total_count > visible:
                    badge_label.setText(f"총 {total_count:,}{unit} 중 상위 {visible:,}{unit} 미리보기")
                else:
                    badge_label.setText(f"총 {total_count:,}{unit}")
                meta_row.addWidget(badge_label)
            if problem_summary:
                summary_label = ElidedLabel()
                summary_label.setMinimumWidth(0)
                summary_label.setSizePolicy(QSizePolicy.Policy.Maximum, QSizePolicy.Policy.Fixed)
                summary_label.set_full_text(problem_summary)
                summary_bg = "#fef2f2" if is_error else "#fffbeb"
                summary_fg = "#991b1b" if is_error else "#92400e"
                summary_label.setStyleSheet(
                    f"background: {summary_bg}; color: {summary_fg};"
                    " border: 1px solid #e5e7eb; border-radius: 6px; padding: 1px 6px;"
                )
                meta_row.addWidget(summary_label)

            meta_row.addStretch()
            layout.addLayout(meta_row)

        layout.addWidget(table)
        self.issue_layout.addWidget(card)

    def _add_text_issue_card(self, issue: ValidationIssue) -> None:
        card = QWidget()
        layout = QGridLayout(card)
        layout.setContentsMargins(8, 6, 8, 6)
        layout.setHorizontalSpacing(10)
        layout.setVerticalSpacing(3)
        title = QLabel(f"{issue.severity} : {issue.item}")
        title.setStyleSheet("font-weight: bold; color: " + ("#b42318" if issue.severity == "오류" else "#a55300") + ";")
        layout.addWidget(title, 0, 0, 1, 2)
        cause = " ".join(issue.detail.split())
        cause_label = QLabel(cause)
        cause_label.setWordWrap(True)
        layout.addWidget(QLabel("원인 :"), 1, 0, Qt.AlignmentFlag.AlignTop)
        layout.addWidget(cause_label, 1, 1)
        action_label = QLabel(self._issue_action_text(issue))
        action_label.setWordWrap(True)
        layout.addWidget(QLabel("조치 :"), 2, 0, Qt.AlignmentFlag.AlignTop)
        layout.addWidget(action_label, 2, 1)
        layout.setColumnStretch(1, 1)
        self.issue_layout.addWidget(card)

    def _update_selected_issue_badge(self, issues: list[ValidationIssue]) -> None:
        if not hasattr(self, "selected_issue_badge"):
            return
        if not issues:
            self.selected_issue_badge.hide()
            return
        err_cnt = sum(issue.severity == "오류" for issue in issues)
        warn_cnt = sum(issue.severity == "경고" for issue in issues)
        parts: list[str] = []
        if err_cnt:
            parts.append(f"오류 {err_cnt:,}")
        if warn_cnt:
            parts.append(f"경고 {warn_cnt:,}")
        if not parts:
            self.selected_issue_badge.hide()
            return
        self.selected_issue_badge.setText(" · ".join(parts))
        if err_cnt:
            self.selected_issue_badge.setStyleSheet(
                "background: #fce0dd; color: #a32118; border-radius: 8px;"
                " padding: 1px 7px; font-weight: bold;"
            )
        else:
            self.selected_issue_badge.setStyleSheet(
                "background: #ffedc7; color: #8b5400; border-radius: 8px;"
                " padding: 1px 7px; font-weight: bold;"
            )
        self.selected_issue_badge.show()

    def _queue_file_details(self, *_args):
        self.btn_full_record.setEnabled(False)
        self._details_timer.start()

    def _update_file_details(self, *_args) -> None:
        self._details_timer.stop()
        if not hasattr(self, "issue_layout"):
            return
        self._clear_issue_cards()
        self._visible_issues: list[ValidationIssue] = []
        merge_error_issue = getattr(self, "_merge_error_issue", None)
        if merge_error_issue is not None:
            self._visible_issues.append(merge_error_issue)
            self._add_issue_card(merge_error_issue)
        result = self._display_validation
        if result is not None and not result.base_ok:
            prefix = "병합 전 검증 결과 · " if self._display_is_historical else ""
            self.selected_file_title.setText(f"{prefix}원본 파일 : {result.base_path.name}")
            issues = [issue for issue in result.issues if issue.file_name == result.base_path.name]
            self._visible_issues.extend(issues)
            for issue in self._prepare_display_issues(issues):
                self._add_issue_card(issue)
            if not issues and merge_error_issue is None:
                self._add_issue_message("원본 파일을 확인한 뒤 다시 검증하십시오.")
        else:
            selected = self.table.selectionModel().selectedRows()
            if not selected or selected[0].row() >= len(self.file_model.records):
                prefix = "병합 전 검증 결과 · " if self._display_is_historical else ""
                self.selected_file_title.setText(prefix + "선택한 제출 파일")
                if merge_error_issue is None:
                    self._add_issue_message("그리드에서 제출 파일을 선택하면 검증 결과가 표시됩니다.")
            else:
                record = self.file_model.records[selected[0].row()]
                prefix = "병합 전 검증 결과 · " if self._display_is_historical else ""
                self.selected_file_title.setText(f"{prefix}선택한 제출 파일 : {record.path.name}")
                file_result = result.file_results.get(str(record.path.resolve())) if result else None
                if file_result is None:
                    if merge_error_issue is None:
                        self._add_issue_message("파일검증 후 이 파일의 결과가 표시됩니다." if result is None
                                                else "이번 검증에서 선택되지 않은 파일입니다.")
                elif file_result.issues:
                    self._visible_issues.extend(file_result.issues)
                    for issue in self._prepare_display_issues(file_result.issues):
                        self._add_issue_card(issue)
                elif merge_error_issue is None:
                    self._add_issue_message("검증 결과 : 정상")
        self._update_selected_issue_badge(self._visible_issues)
        self.btn_full_record.setEnabled(bool(self._visible_issues))
        self.issue_layout.addStretch()
        self.issue_scroll.verticalScrollBar().setValue(0)

    def _show_selected_record(self) -> None:
        if not self._visible_issues:
            return
        dialog = QDialog(self)
        dialog.setWindowTitle(self.selected_file_title.text() + " · 검증 상세")
        dialog.resize(700, 400)
        layout = QVBoxLayout(dialog)
        record_text = QPlainTextEdit(dialog)
        record_text.setReadOnly(True)
        entries = []
        for issue in self._visible_issues:
            lines = [f"[{issue.severity}] {issue.item}", f"파일: {issue.file_name}", f"내용: {issue.detail}"]
            for label, value in (("시트", issue.sheet_name), ("위치", issue.cell_address),
                                 ("기준값", issue.expected_value), ("제출값", issue.actual_value),
                                 ("조치", issue.action)):
                if value:
                    lines.append(f"{label}: {value}")
            entries.append("\n".join(lines))
        record_text.setPlainText("\n\n".join(entries))
        layout.addWidget(record_text)
        close_row = QHBoxLayout()
        close_row.addStretch()
        close_button = QPushButton("닫기")
        close_button.clicked.connect(dialog.accept)
        close_row.addWidget(close_button)
        layout.addLayout(close_row)
        dialog.exec()

    def save_log(self) -> None:
        if not self.log.toPlainText().strip():
            QMessageBox.information(self, "기록", "저장할 기록이 없습니다.")
            return
        default_folder = self.folder_path or Path.home()
        default_name = default_folder / f"HapXell_기록_{datetime.now():%Y%m%d_%H%M%S}.txt"
        filename, _ = QFileDialog.getSaveFileName(self, "기록 저장", str(default_name), "텍스트 파일 (*.txt)")
        if not filename:
            return
        try:
            Path(filename).write_text(self.log.toPlainText(), encoding="utf-8-sig")
        except OSError as exc:
            QMessageBox.critical(self, "기록 저장 오류", str(exc))

    def _log(self, text: str) -> None:
        lines = [line for line in text.splitlines() if line.strip()]
        if lines:
            self.log.appendPlainText("\n".join(lines))

    def _show_about_dialog(self) -> None:
        dialog = QDialog(self)
        dialog.setWindowTitle(f"{APP_NAME} 정보")
        dialog.resize(560, 420)
        layout = QVBoxLayout(dialog)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(8)

        title = QLabel(f"{APP_NAME} {APP_VERSION}")
        title_font = title.font()
        title_font.setBold(True)
        title_font.setPointSize(title_font.pointSize() + 1)
        title.setFont(title_font)
        layout.addWidget(title)

        summary = QLabel(
            f"제작: {ORGANIZATION_NAME}\n"
            "이 프로그램은 PySide6 (Qt for Python, GNU LGPL v3) 및 오픈소스 라이브러리를 사용하여 제작되었습니다."
        )
        summary.setWordWrap(True)
        layout.addWidget(summary)

        license_path = Path(__file__).resolve().parent / "OPEN_SOURCE_LICENSES.txt"
        try:
            license_text = license_path.read_text(encoding="utf-8")
        except OSError:
            license_text = (
                "PySide6 (Qt for Python) - GNU Lesser General Public License v3.0 (LGPL-3.0)\n"
                "Copyright (C) The Qt Company Ltd. and contributors.\n"
                "Website: https://www.qt.io/ | Source: https://code.qt.io/cgit/pyside/pyside-setup.git/\n"
                "LGPL v3.0: https://www.gnu.org/licenses/lgpl-3.0.txt"
            )
        viewer = QPlainTextEdit(dialog)
        viewer.setReadOnly(True)
        viewer.setPlainText(license_text)
        layout.addWidget(viewer, 1)

        buttons = QHBoxLayout()
        buttons.addStretch()
        close_btn = QPushButton("닫기")
        close_btn.clicked.connect(dialog.accept)
        buttons.addWidget(close_btn)
        layout.addLayout(buttons)
        dialog.exec()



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
