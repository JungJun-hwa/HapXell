"""개선판 코어 (원본 보존).

변경 이력: 검증 결과 그리드 UI용 구조화 필드(view_type, diff_payload)를 25종 검증 이슈 전체에 추가함.
하단 검증 결과 영역이 줄글 대신 이슈별 맞춤 표/그리드(패턴 A~D)를 렌더링하도록 지원하며 기존 원문 필드를 유지한다.
입력·출력 파일의 내용 변경을 감지하고 다른 시트 수식과 제목, 시간 값을 보호한다.
일반 공용 문자열 시트는 미리보기에 필요한 문자열까지만 읽는다.
검증한 시트별로 같은 열 조합의 유효 행을 재사용하며 파일 재검증 시 새로 계산한다.
CSV와 Excel 저장 중 진행률은 256행마다 확인하고 마지막 행은 항상 표시한다.
원본 선택 시 표본을 먼저 읽는다. 소형 원본은 검증과 공유하고 대용량 XLSX·XLSM·CSV는 행 번호만 별도로 분석한다.
자동화 보안, 헤더/키/한계 검증, 셀별 숫자 서식, 변경 감지,
취소 검사와 캐싱을 보강한다. 행 단위 XML 스캔·표시 형식 및 불변 스타일 캐시로 대용량 쓰기를 최적화한다. 비표준 XML은 정밀 스캔한다. 사용법: ExcelMerge_main_new.py를 실행한다.
헤더가 비었거나 출처파일명 열이 충돌하면 수정 후 재검증해야 한다.
검증 이후 파일 변경 시 재검증하며, 좌우 병합에는 값 열이 하나 이상 필요하다.
검증한 결과 크기를 보관하고 저장 형식별 행·열 한계는 별도로 확인한다.
CSV 원본·제출 파일을 읽고 Excel 결과용 임시 템플릿을 구성한다.
좌우 병합의 기준값 비교에서 날짜형 자정 값과 CSV 날짜 문자열을 일치시킨다.
셀 값 비교에서도 같은 날짜를 동일하게 처리해 변경 경고를 피한다.
UTF-16 BOM이 있는 CSV와 Excel 유니코드 텍스트의 탭 구분 값을 읽는다.
숫자형 기준항목의 동등한 소수 표기를 경고와 함께 매칭하고 상하 병합의 숫자 표기 차이를 알린다.
검증 취소 요청 후에는 다음 제출 파일 읽기를 시작하지 않는다. 원본 XML 스캔 중에도 취소를 확인한다.
Excel 데이터 변환 중 취소는 현재 읽기가 끝난 후 반영된다.
Excel COM 변환·저장을 공통 세션으로 정리하고, 새 인스턴스로 확인한 프로세스 핸들에만 종료 대기를 적용한다.
"""
from __future__ import annotations

import csv
import gc
import hashlib
import json
import logging
import math
import subprocess
import sys
import hapxell_scanner as scanner
import importlib.util
import os
import posixpath
import re
import tempfile
import threading
import time
import zipfile
from concurrent.futures import ThreadPoolExecutor
from contextlib import contextmanager
from contextvars import ContextVar
from copy import copy
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from datetime import date, datetime, time as clock_time, timedelta
from functools import lru_cache
from itertools import combinations, islice
from numbers import Real
from pathlib import Path
from typing import Iterable, Iterator
from xml.parsers import expat
from xml.etree import ElementTree

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.cell.read_only import ReadOnlyCell
from openpyxl.styles.cell_style import StyleArray
from openpyxl.styles.stylesheet import Stylesheet
from openpyxl.styles.numbers import (
    is_date_format, BUILTIN_FORMATS, BUILTIN_FORMATS_REVERSE, BUILTIN_FORMATS_MAX_SIZE,
)
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_to_tuple, range_boundaries
from PySide6.QtCore import QObject, Signal, Slot


_TEMPORAL = (date, clock_time, timedelta)
SUPPORTED_SUFFIXES = {".xls", ".xlsx", ".xlsm", ".csv"}
RESULT_PREFIX = "(취합)"
SOURCE_COLUMN = "출처파일명"
EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_COLUMNS = 16_384
XLS_MAX_ROWS = 65_536
XLS_MAX_COLUMNS = 256
OUTPUT_SUFFIXES = (".xlsx", ".xls", ".xlsm", ".csv")
_validation_cancel_event: ContextVar[threading.Event | None] = ContextVar(
    "validation_cancel_event", default=None
)


def _check_cancel(cancel: threading.Event | None) -> None:
    if cancel is not None and cancel.is_set():
        raise InterruptedError("사용자가 작업을 취소했습니다.")


def _check_active_validation_cancel() -> None:
    _check_cancel(_validation_cancel_event.get())


def _check_excel_limits(header_row: int, rows: int, columns: int) -> None:
    if header_row < 1 or header_row + rows > EXCEL_MAX_ROWS or not 1 <= columns <= EXCEL_MAX_COLUMNS:
        raise ValueError("Excel 최대 행(1,048,576) 또는 열(16,384) 한계를 초과합니다.")


def _check_output_limits(header_row: int, rows: int, columns: int, suffix: str) -> None:
    suffix = suffix.lower()
    if suffix == ".csv":
        return
    if suffix == ".xls":
        max_rows, max_columns = XLS_MAX_ROWS, XLS_MAX_COLUMNS
    elif suffix in {".xlsx", ".xlsm"}:
        max_rows, max_columns = EXCEL_MAX_ROWS, EXCEL_MAX_COLUMNS
    else:
        raise ValueError(f"지원하지 않는 결과 파일 형식입니다: {suffix}")
    if header_row < 1 or header_row + rows > max_rows:
        raise ValueError(f"{suffix} 최대 {max_rows:,}행 초과")
    if not 1 <= columns <= max_columns:
        raise ValueError(f"{suffix} 최대 {max_columns:,}열 초과")


def _same_cell_value(left: object, right: object) -> bool:
    if isinstance(left, ExcelCellError) != isinstance(right, ExcelCellError):
        return False
    if isinstance(left, datetime) or isinstance(right, datetime):
        return normalized_key(left) == normalized_key(right)
    if str(left) == str(right):
        return True
    if _is_number(left) or _is_number(right):
        left_number = _decimal_number(left)
        right_number = _decimal_number(right)
        return left_number is not None and left_number == right_number
    return False



class ExcelCellError(str):
    """An Excel error value, distinct from text with the same spelling."""


def is_blank(value: object) -> bool:
    if value is None:
        return True
    try:
        if pd.isna(value):
            return True
    except (TypeError, ValueError):
        pass
    return str(value).strip() == ""


def normalized_text(value: object) -> str:
    if is_blank(value):
        return ""
    return " ".join(str(value).replace("\r\n", "\n").replace("\r", "\n").split()).casefold()


def display_header(value: object) -> str:
    return "" if is_blank(value) else " ".join(str(value).split())


def normalized_key(value: object) -> str | None:
    """날짜형 자정 값은 날짜 문자열과 맞추고, 그 외 식별값은 그대로 둔다."""
    if is_blank(value):
        return None
    if isinstance(value, datetime) and value.time() == clock_time.min:
        return value.date().isoformat()
    return str(value).strip()


_DECIMAL_TEXT = re.compile(r"[+-]?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?\Z")


def _is_number(value: object) -> bool:
    return not isinstance(value, bool) and isinstance(value, (Real, Decimal))


def _decimal_number(value: object) -> Decimal | None:
    if _is_number(value):
        candidate = str(value)
    elif isinstance(value, str):
        candidate = value.strip()
        if not _DECIMAL_TEXT.fullmatch(candidate):
            return None
    else:
        return None
    try:
        number = Decimal(candidate)
    except InvalidOperation:
        return None
    return number if number.is_finite() else None


def _numeric_key_columns(frame: pd.DataFrame, keys: tuple[str, ...]) -> frozenset[str]:
    return frozenset(
        key for key in keys
        if key in frame.columns and all(
            _is_number(value) for value in frame[key] if not is_blank(value)
        )
    )


def _left_key(values: Iterable[object], keys: tuple[str, ...], numeric_columns: frozenset[str]) -> tuple[str, ...] | None:
    parts: list[str] = []
    for key, value in zip(keys, values):
        if is_blank(value):
            return None
        number = _decimal_number(value) if key in numeric_columns else None
        if number is None:
            part = normalized_key(value)
        else:
            part = format(number, "f")
            if "." in part:
                part = part.rstrip("0").rstrip(".")
            if part == "-0":
                part = "0"
        assert part is not None
        parts.append(part)
    return tuple(parts)


_PERCENT_TEXT = re.compile(r"[+-]?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?%\Z")
_FORMAT_STRIP_RE = re.compile(r'"[^"]*"|\[[^\]]*\]|\\.')


def _is_percent_format(number_format: str | None) -> bool:
    if not number_format or number_format == "General":
        return False
    return "%" in _FORMAT_STRIP_RE.sub("", number_format)


def _number_format_category(number_format: str | None) -> str:
    if not number_format or number_format == "General":
        return "일반 숫자"
    if _is_percent_format(number_format):
        return "백분율"
    if is_date_format(number_format):
        return "날짜/시간"
    return "일반 숫자"


def _has_decimal_number_format(number_format: str | None) -> bool:
    if not number_format or number_format == "General":
        return False
    if _is_percent_format(number_format) or is_date_format(number_format):
        return False
    return "." in _FORMAT_STRIP_RE.sub("", number_format)


def _cell_format_category(number_format: str | None) -> str:
    category = _number_format_category(number_format)
    if category != "일반 숫자":
        return category
    return "소수 숫자" if _has_decimal_number_format(number_format) else "일반 숫자"


def _format_percent_display(value: object) -> str:
    number = _decimal_number(value)
    if number is None:
        return str(value).strip()
    scaled = format(number * Decimal(100), "f")
    if "." in scaled:
        scaled = scaled.rstrip("0").rstrip(".")
    if scaled == "-0":
        scaled = "0"
    return f"{scaled}%"


def _column_format_and_notation_samples(
    sheet: SheetData,
    column: str,
    col_idx: int,
    header_row: int,
    special_for_col: dict[int, str],
) -> tuple[dict[str, str], dict[str, str]]:
    category_samples: dict[str, str] = {}
    notation_samples: dict[str, str] = {}
    values = sheet.frame[column].tolist()
    has_special = bool(special_for_col)
    source_rows = sheet.source_row_numbers
    data_start = header_row + 1
    percent_re = _PERCENT_TEXT
    decimal_re = _DECIMAL_TEXT
    isfinite = math.isfinite

    for row_pos, value in enumerate(values):
        if value is None or value == "":
            continue
        vtype = type(value)
        if vtype is str:
            s = value.strip()
            if not s:
                continue
            special_cat = (
                special_for_col.get(source_rows[row_pos] if source_rows is not None else row_pos + data_start)
                if has_special else None
            )
            if special_cat == "백분율":
                if _decimal_number(s) is not None:
                    if "백분율" not in category_samples:
                        category_samples["백분율"] = _format_percent_display(s)
            elif special_cat == "날짜/시간":
                if "날짜/시간" not in category_samples:
                    category_samples["날짜/시간"] = _format_preview_value(value)
            elif percent_re.fullmatch(s):
                if "백분율" not in category_samples:
                    category_samples["백분율"] = s
            elif decimal_re.fullmatch(s) and _decimal_number(s) is not None:
                if "일반 숫자" not in category_samples:
                    category_samples["일반 숫자"] = s
                notation = (
                    "소수 표기"
                    if special_cat == "소수 숫자" or "." in s or "e" in s.lower()
                    else "정수 표기"
                )
                if notation not in notation_samples:
                    notation_samples[notation] = s
        elif vtype is int:
            special_cat = (
                special_for_col.get(source_rows[row_pos] if source_rows is not None else row_pos + data_start)
                if has_special else None
            )
            if special_cat == "백분율":
                if "백분율" not in category_samples:
                    category_samples["백분율"] = _format_percent_display(value)
            elif special_cat == "날짜/시간":
                if "날짜/시간" not in category_samples:
                    category_samples["날짜/시간"] = _format_preview_value(value)
            else:
                notation = "소수 표기" if special_cat == "소수 숫자" else "정수 표기"
                if "일반 숫자" not in category_samples or notation not in notation_samples:
                    text = str(value)
                    if "일반 숫자" not in category_samples:
                        category_samples["일반 숫자"] = text
                    if notation not in notation_samples:
                        notation_samples[notation] = text
        elif vtype is float:
            if not isfinite(value):
                continue
            special_cat = (
                special_for_col.get(source_rows[row_pos] if source_rows is not None else row_pos + data_start)
                if has_special else None
            )
            if special_cat == "백분율":
                if "백분율" not in category_samples:
                    category_samples["백분율"] = _format_percent_display(value)
            elif special_cat == "날짜/시간":
                if "날짜/시간" not in category_samples:
                    category_samples["날짜/시간"] = _format_preview_value(value)
            else:
                text = str(value)
                if "일반 숫자" not in category_samples:
                    category_samples["일반 숫자"] = text
                notation = (
                    "소수 표기"
                    if special_cat == "소수 숫자" or "." in text or "e" in text.lower()
                    else "정수 표기"
                )
                if notation not in notation_samples:
                    notation_samples[notation] = text
        else:
            if is_blank(value):
                continue
            special_cat = (
                special_for_col.get(source_rows[row_pos] if source_rows is not None else row_pos + data_start)
                if has_special else None
            )
            if special_cat == "백분율" and _decimal_number(value) is not None:
                if "백분율" not in category_samples:
                    category_samples["백분율"] = _format_percent_display(value)
            elif special_cat == "날짜/시간" or isinstance(value, (datetime, date)):
                if "날짜/시간" not in category_samples:
                    category_samples["날짜/시간"] = _format_preview_value(value)
            elif _decimal_number(value) is not None:
                text = str(value).strip()
                if "일반 숫자" not in category_samples:
                    category_samples["일반 숫자"] = text
                notation = (
                    "소수 표기"
                    if special_cat == "소수 숫자" or "." in text or "e" in text.lower()
                    else "정수 표기"
                )
                if notation not in notation_samples:
                    notation_samples[notation] = text
        if len(category_samples) == 3 and len(notation_samples) == 2:
            break
    return category_samples, notation_samples


def _prepare_union_base_format_samples(
    base: SheetData,
    header_row: int,
    base_special: dict[tuple[int, int], str],
) -> dict[str, tuple[dict[str, str], dict[str, str]]]:
    base_by_col: dict[int, dict[int, str]] = {}
    for (r, c), cat in base_special.items():
        base_by_col.setdefault(c, {})[r] = cat
    samples: dict[str, tuple[dict[str, str], dict[str, str]]] = {}
    for base_col_idx, column in enumerate(base.headers, start=1):
        if column == SOURCE_COLUMN:
            continue
        samples[column] = _column_format_and_notation_samples(
            base, column, base_col_idx, header_row, base_by_col.get(base_col_idx, {})
        )
    return samples


def _union_numeric_format_issues(
    file_name: str,
    base: SheetData,
    submitted: SheetData,
    *,
    base_path: Path | None = None,
    submitted_path: Path | None = None,
    header_row: int = 1,
    base_special: dict[tuple[int, int], str] | None = None,
    submitted_stamp: FileStamp | None = None,
    base_format_samples: dict[str, tuple[dict[str, str], dict[str, str]]] | None = None,
    submitted_special: dict[tuple[int, int], str] | None = None,
) -> list[ValidationIssue]:
    if base_format_samples is None:
        if base_special is None:
            base_special = _special_cell_format_categories(base_path) if base_path is not None else {}
        base_format_samples = _prepare_union_base_format_samples(base, header_row, base_special)
    if submitted_special is None:
        sub_special = (
            _special_cell_format_categories(submitted_path, submitted_stamp)
            if submitted_path is not None else {}
        )
    else:
        sub_special = submitted_special
    sub_by_col: dict[int, dict[int, str]] = {}
    for (r, c), cat in sub_special.items():
        sub_by_col.setdefault(c, {})[r] = cat

    sub_col_indices = {header: idx + 1 for idx, header in enumerate(submitted.headers)}
    issues: list[ValidationIssue] = []
    for base_col_idx, column in enumerate(base.headers, start=1):
        if column == SOURCE_COLUMN or column not in submitted.frame.columns:
            continue
        sub_col_idx = sub_col_indices.get(column, base_col_idx)
        base_cats, base_notations = base_format_samples[column]
        sub_cats, sub_notations = _column_format_and_notation_samples(
            submitted, column, sub_col_idx, header_row, sub_by_col.get(sub_col_idx, {})
        )
        if base_cats and sub_cats:
            new_cat = next((cat for cat in sub_cats if cat not in base_cats), None)
            if new_cat is not None:
                base_cat, base_val = next(iter(base_cats.items()))
                sub_val = sub_cats[new_cat]
                issues.append(ValidationIssue(
                    "경고", file_name, "열의 숫자 표기 차이",
                    f"{column}열: 원본 {base_cat} {base_val} / 제출 {new_cat} {sub_val}",
                    "병합 시 값을 바꾸지 않고 그대로 추가합니다. 숫자 표기가 의도한 형식인지 확인하십시오.",
                    sheet_name=submitted.sheet_name,
                    view_type="value_diff",
                    diff_payload={
                        "columns": ["열", "원본 숫자 표기 예시", "제출 숫자 표기 예시"],
                        "rows": [[f"{column}열", f"{base_cat} ({base_val})", f"{new_cat} ({sub_val})"]],
                        "highlights": [(0, 2, "warning")],
                        "total_count": 1,
                        "shown_count": 1,
                        "unit": "열",
                        "group_key": "union_numeric_format",
                    },
                ))
                continue
        if not base_notations or not sub_notations:
            continue
        new_notation = next((kind for kind in sub_notations if kind not in base_notations), None)
        if new_notation is None:
            continue
        base_kind, base_value = next(iter(base_notations.items()))
        submitted_value = sub_notations[new_notation]
        issues.append(ValidationIssue(
            "경고", file_name, "열의 숫자 표기 차이",
            f"{column}열: 원본 {base_kind} {base_value} / 제출 {new_notation} {submitted_value}",
            "병합 시 값을 바꾸지 않고 그대로 추가합니다. 숫자 표기가 의도한 형식인지 확인하십시오.",
            sheet_name=submitted.sheet_name,
            view_type="value_diff",
            diff_payload={
                "columns": ["열", "원본 숫자 표기 예시", "제출 숫자 표기 예시"],
                "rows": [[f"{column}열", f"{base_kind} ({base_value})", f"{new_notation} ({submitted_value})"]],
                "highlights": [(0, 2, "warning")],
                "total_count": 1,
                "shown_count": 1,
                "unit": "열",
                "group_key": "union_numeric_format",
            },
        ))
    return issues


def normalized_composite_key(row: pd.Series, keys: tuple[str, ...]) -> tuple[str, ...] | None:
    """선택한 모든 기준 항목이 채워진 경우에만 복합 식별값을 만든다."""
    values: list[str] = []
    for key in keys:
        value = normalized_key(row[key])
        if value is None:
            return None
        values.append(value)
    return tuple(values)


def display_composite_key(keys: tuple[str, ...], values: tuple[str, ...]) -> str:
    return " / ".join(f"{key}={value}" for key, value in zip(keys, values))


def excel_value(value: object) -> object:
    # Most dense sheets contain plain strings and Python numeric scalars.
    # Keep extension scalars, errors and dates on the existing conversion path.
    value_type = type(value)
    if value_type is str:
        return value if value.strip() else None
    if value_type is int or value_type is bool:
        return value
    if value_type is float:
        return None if value != value else value
    if is_blank(value):
        return None
    if hasattr(value, "item"):
        try:
            return value.item()
        except (ValueError, AttributeError):
            pass
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()
    if isinstance(value, pd.Timedelta):
        return value.to_pytimedelta()
    if isinstance(value, (datetime, date, clock_time, timedelta, str, int, float, bool)):
        return value
    return str(value)


def active_row_mask(df: pd.DataFrame, columns: list[str] | None = None) -> pd.Series:
    if df.empty or columns == []:
        return pd.Series(False, index=df.index, dtype=bool)
    values = df if columns is None else df.loc[:, columns]
    mask = pd.Series(False, index=values.index, dtype=bool)
    for idx in range(len(values.columns)):
        col = values.iloc[:, idx]
        dtype = col.dtype
        if (
            pd.api.types.is_numeric_dtype(dtype)
            or pd.api.types.is_bool_dtype(dtype)
            or pd.api.types.is_datetime64_any_dtype(dtype)
        ):
            mask |= col.notna()
        else:
            notna = col.notna()
            if notna.any():
                non_null = col[notna]
                non_empty = (non_null != "") & non_null.astype(str).str.strip().ne("")
                col_mask = pd.Series(False, index=values.index, dtype=bool)
                col_mask.loc[non_null.index] = non_empty
                mask |= col_mask
    return mask


@dataclass(frozen=True)
class FileStamp:
    size: int
    mtime_ns: int
    digest: bytes = b""


def file_stamp(path: Path) -> FileStamp:
    stat = path.stat()
    hasher = hashlib.sha256()
    with path.open("rb") as stream:
        while chunk := stream.read(2 * 1024 * 1024):
            _check_active_validation_cancel()
            hasher.update(chunk)
    _check_active_validation_cancel()
    after = path.stat()
    if (stat.st_size, stat.st_mtime_ns, stat.st_ino) != (after.st_size, after.st_mtime_ns, after.st_ino):
        raise OSError(f"읽는 중 파일이 변경되었습니다: {path.name}")
    return FileStamp(stat.st_size, stat.st_mtime_ns, hasher.digest())


def destination_stamp(path):
    try:
        return file_stamp(path)
    except FileNotFoundError:
        return None


_UNSET = object()


def _commit_output(temp, output, expected, cancel, freshness_check):
    if freshness_check and not freshness_check():
        raise ValueError("병합 중 파일이 변경되었습니다. 다시 검증하십시오.")
    if destination_stamp(output) != expected:
        raise ValueError("저장 대상이 변경되어 덮어쓰기를 중단했습니다.")
    _check_cancel(cancel)
    if expected is not None:
        os.replace(temp, output)
    elif os.name == "nt":
        os.rename(temp, output)
    else:
        os.link(temp, output)


def _check_text_length(value, row, column):
    if isinstance(value, str) and len(value) > 32767:
        raise ValueError(f"{get_column_letter(column)}{row} 셀이 Excel 한도 32,767자를 초과합니다. CSV로 저장하십시오.")


@dataclass
class ValidationIssue:
    severity: str
    file_name: str
    item: str
    detail: str
    action: str = ""
    sheet_name: str = ""
    cell_address: str = ""
    expected_value: str = ""
    actual_value: str = ""
    view_type: str = "text"
    diff_payload: dict[str, object] | None = None


_MAX_ISSUE_PREVIEW_ROWS = 5
_MAX_ROW_PREVIEW_EXTRA_COLS = 3


def _format_preview_value(value: object, *, blank_text: str = "") -> str:
    if is_blank(value):
        return blank_text
    if isinstance(value, datetime) and value.time() == clock_time.min:
        return value.date().isoformat()
    return " ".join(str(value).split())


def _excel_row_number(sheet: SheetData, row_pos: int, header_row: int) -> int:
    if sheet.source_row_numbers is not None and 0 <= row_pos < len(sheet.source_row_numbers):
        return sheet.source_row_numbers[row_pos]
    return row_pos + header_row + 1


def _summarize_positions(items: list[str], limit: int = 8) -> str:
    if not items:
        return ""
    shown = ", ".join(items[:limit])
    if len(items) > limit:
        shown += f" 외 {len(items) - limit:,}건"
    return shown


def _build_header_align_payload(
    base_headers: list[str],
    base_col_indices: list[int],
    submitted_headers: list[str],
    header_row: int,
    *,
    highlight_missing: bool = False,
    highlight_extra: bool = False,
    highlight_keys: set[str] | None = None,
) -> dict[str, object]:
    sub_norm = [normalized_text(h) for h in submitted_headers]
    sub_slots: dict[str, list[int]] = {}
    for idx, norm in enumerate(sub_norm):
        if norm:
            sub_slots.setdefault(norm, []).append(idx)

    # 1) Match expected base columns to submitted columns by normalized header name.
    matched_sub_indices: set[int] = set()
    entries: list[dict[str, object]] = []
    sub_to_entry_pos: dict[int, int] = {}
    for b_name, b_col in zip(base_headers, base_col_indices):
        b_norm = normalized_text(b_name)
        slots = sub_slots.get(b_norm)
        s_idx = slots.pop(0) if slots else None
        if s_idx is not None:
            matched_sub_indices.add(s_idx)
            sub_to_entry_pos[s_idx] = len(entries)
        entries.append({
            "kind": "matched" if s_idx is not None else "missing",
            "base_col": b_col,
            "base_name": b_name,
            "sub_col": s_idx + 1 if s_idx is not None else None,
            "sub_name": submitted_headers[s_idx] if s_idx is not None else None,
        })

    # 2) Insert extra submitted columns at their natural relative position.
    extra_entries: list[tuple[int, dict[str, object]]] = []
    last_matched_sub = -1
    for s_idx, s_name in enumerate(submitted_headers):
        if s_idx in matched_sub_indices:
            last_matched_sub = s_idx
            continue
        if not normalized_text(s_name):
            continue
        insert_after = sub_to_entry_pos[last_matched_sub] if last_matched_sub in sub_to_entry_pos else -1
        extra_entries.append((
            insert_after,
            {
                "kind": "extra",
                "base_col": None,
                "base_name": None,
                "sub_col": s_idx + 1,
                "sub_name": s_name,
            },
        ))

    ordered: list[dict[str, object]] = []
    leading_extras = [entry for after, entry in extra_entries if after == -1]
    ordered.extend(leading_extras)
    for idx, entry in enumerate(entries):
        ordered.append(entry)
        ordered.extend(extra for after, extra in extra_entries if after == idx)

    columns: list[str] = []
    tooltips: list[str] = []
    base_row: list[str] = []
    sub_row: list[str] = []
    highlights: list[tuple[int, int, str]] = []
    problem_items: list[str] = []
    first_problem_col: int | None = None

    for col_idx, entry in enumerate(ordered):
        kind = entry["kind"]
        if kind == "matched":
            b_col = int(entry["base_col"])  # type: ignore[arg-type]
            s_col = int(entry["sub_col"])  # type: ignore[arg-type]
            b_let = get_column_letter(b_col)
            s_let = get_column_letter(s_col)
            b_name = str(entry["base_name"] or "")
            s_name = str(entry["sub_name"] or "")
            if b_col == s_col:
                columns.append(f"{b_let}{header_row}")
                tooltips.append(f"{b_let}{header_row}: {b_name}")
            else:
                columns.append(f"원본 {b_let}{header_row}\n제출 {s_let}{header_row}")
                tooltips.append(f"원본 {b_let}{header_row} ({b_name}) / 제출 {s_let}{header_row} ({s_name})")
            base_row.append(b_name)
            sub_row.append(s_name)
        elif kind == "missing":
            b_col = int(entry["base_col"])  # type: ignore[arg-type]
            b_let = get_column_letter(b_col)
            b_name = str(entry["base_name"] or "")
            columns.append(f"원본 {b_let}{header_row}\n(제출 없음)")
            tooltips.append(f"원본 {b_let}{header_row} ({b_name}) — 제출 파일에 없음")
            base_row.append(b_name)
            sub_row.append("(누락)")
            should_highlight = highlight_missing or (highlight_keys is not None and b_name in highlight_keys)
            if should_highlight:
                highlights.append((0, col_idx, "error"))
                highlights.append((1, col_idx, "error"))
                problem_items.append(f"원본 {b_let}{header_row}({b_name})")
                if first_problem_col is None:
                    first_problem_col = col_idx
            else:
                highlights.append((1, col_idx, "muted"))
        else:
            s_col = int(entry["sub_col"])  # type: ignore[arg-type]
            s_let = get_column_letter(s_col)
            s_name = str(entry["sub_name"] or "")
            columns.append(f"제출 {s_let}{header_row}\n(원본 없음)")
            tooltips.append(f"제출 {s_let}{header_row} ({s_name}) — 원본 파일에 없음")
            base_row.append("(없음)")
            sub_row.append(s_name)
            if highlight_extra:
                highlights.append((0, col_idx, "error"))
                highlights.append((1, col_idx, "error"))
                problem_items.append(f"제출 {s_let}{header_row}({s_name})")
                if first_problem_col is None:
                    first_problem_col = col_idx
            else:
                highlights.append((0, col_idx, "muted"))

    return {
        "columns": columns,
        "column_tooltips": tooltips,
        "row_headers": ["원본", "제출"],
        "rows": [base_row, sub_row],
        "highlights": highlights,
        "first_problem_col": first_problem_col,
        "problem_summary": f"문제 열: {_summarize_positions(problem_items)}" if problem_items else "",
    }


def _build_header_pos_payload(
    base_headers: list[str],
    submitted_headers: list[str],
    header_row: int,
) -> dict[str, object]:
    width = max(len(base_headers), len(submitted_headers))
    columns: list[str] = []
    tooltips: list[str] = []
    base_row: list[str] = []
    sub_row: list[str] = []
    highlights: list[tuple[int, int, str]] = []
    problem_items: list[str] = []
    first_problem_col: int | None = None

    for idx in range(width):
        let = get_column_letter(idx + 1)
        coord = f"{let}{header_row}"
        b_val = base_headers[idx] if idx < len(base_headers) else "(없음)"
        s_val = submitted_headers[idx] if idx < len(submitted_headers) else "(없음)"
        columns.append(coord)
        tooltips.append(f"{coord} — 원본: {b_val} / 제출: {s_val}")
        base_row.append(b_val)
        sub_row.append(s_val)
        if normalized_text(b_val) != normalized_text(s_val):
            highlights.append((0, idx, "error"))
            highlights.append((1, idx, "error"))
            problem_items.append(f"{coord}({b_val}↔{s_val})")
            if first_problem_col is None:
                first_problem_col = idx

    return {
        "columns": columns,
        "column_tooltips": tooltips,
        "row_headers": ["원본", "제출"],
        "rows": [base_row, sub_row],
        "highlights": highlights,
        "first_problem_col": first_problem_col,
        "problem_summary": f"순서 불일치 열: {_summarize_positions(problem_items)}" if problem_items else "",
    }


def _build_header_single_payload(
    headers: list[str],
    header_row: int,
    row_label: str,
    highlight_indices: set[int],
    *,
    blank_indices: set[int] | None = None,
    tone: str = "error",
    problem_summary: str = "",
    extra_missing_labels: list[str] | None = None,
    reference_headers: list[str] | None = None,
) -> dict[str, object]:
    blanks = blank_indices or set()
    columns: list[str] = []
    tooltips: list[str] = []
    highlights: list[tuple[int, int, str]] = []
    first_problem_col: int | None = None

    if reference_headers is not None:
        width = max(len(headers), len(reference_headers))
        base_row: list[str] = []
        target_row: list[str] = []
        for idx in range(width):
            coord = f"{get_column_letter(idx + 1)}{header_row}"
            b_text = reference_headers[idx] if idx < len(reference_headers) else "(없음)"
            if idx in blanks or (idx < len(headers) and not headers[idx]):
                t_text = "(빈 헤더)"
            elif idx < len(headers):
                t_text = headers[idx]
            else:
                t_text = "(없음)"
            columns.append(coord)
            tooltips.append(f"{coord} — 원본: {b_text} / {row_label}: {t_text}")
            base_row.append(b_text)
            target_row.append(t_text)
            if idx >= len(reference_headers):
                highlights.append((0, idx, "muted"))
            if idx in highlight_indices:
                highlights.append((1, idx, tone))
                if first_problem_col is None:
                    first_problem_col = idx
            elif idx >= len(headers):
                highlights.append((1, idx, "muted"))
        return {
            "columns": columns,
            "column_tooltips": tooltips,
            "row_headers": ["원본", row_label],
            "rows": [base_row, target_row],
            "highlights": highlights,
            "first_problem_col": first_problem_col,
            "problem_summary": problem_summary,
        }

    row_values: list[str] = []
    for idx, header in enumerate(headers):
        coord = f"{get_column_letter(idx + 1)}{header_row}"
        text = "(빈 헤더)" if idx in blanks or not header else header
        columns.append(coord)
        tooltips.append(f"{coord}: {text}")
        row_values.append(text)
        if idx in highlight_indices:
            highlights.append((0, idx, tone))
            if first_problem_col is None:
                first_problem_col = idx

    for label in extra_missing_labels or ():
        col_idx = len(columns)
        columns.append("(원본 없음)")
        tooltips.append(f"선택한 기준 항목 '{label}'이(가) 원본 헤더에 없음")
        row_values.append(label)
        highlights.append((0, col_idx, "error"))
        if first_problem_col is None:
            first_problem_col = col_idx

    return {
        "columns": columns,
        "column_tooltips": tooltips,
        "row_headers": [row_label],
        "rows": [row_values],
        "highlights": highlights,
        "first_problem_col": first_problem_col,
        "problem_summary": problem_summary,
    }


def _build_title_diff_payload(
    base_title_rows: list[list[object]],
    submitted_title_rows: list[list[object]],
) -> dict[str, object]:
    base_comp = _comparable_title_rows(base_title_rows)
    sub_comp = _comparable_title_rows(submitted_title_rows)
    total_rows = max(len(base_comp), len(sub_comp))
    diff_indices: list[int] = []
    max_col = 0

    for row_idx in range(total_rows):
        b_c = base_comp[row_idx] if row_idx < len(base_comp) else []
        s_c = sub_comp[row_idx] if row_idx < len(sub_comp) else []
        if b_c != s_c:
            diff_indices.append(row_idx)
            max_col = max(max_col, len(b_c), len(s_c))

    max_col = max(max_col, 1)
    columns = [get_column_letter(c + 1) for c in range(max_col)]
    row_headers: list[str] = []
    rows: list[list[str]] = []
    highlights: list[tuple[int, int, str]] = []
    problem_items: list[str] = []
    first_problem_col: int | None = None

    for row_idx in diff_indices[:5]:
        b_raw = base_title_rows[row_idx] if row_idx < len(base_title_rows) else []
        s_raw = submitted_title_rows[row_idx] if row_idx < len(submitted_title_rows) else []
        b_row_idx = len(rows)
        s_row_idx = b_row_idx + 1
        row_headers.append(f"{row_idx + 1}행 원본")
        row_headers.append(f"{row_idx + 1}행 제출")
        b_vals: list[str] = []
        s_vals: list[str] = []
        for c in range(max_col):
            bv = b_raw[c] if c < len(b_raw) else None
            sv = s_raw[c] if c < len(s_raw) else None
            b_vals.append(_format_preview_value(bv))
            s_vals.append(_format_preview_value(sv))
            if normalized_text(bv) != normalized_text(sv):
                highlights.append((b_row_idx, c, "warning"))
                highlights.append((s_row_idx, c, "warning"))
                problem_items.append(f"{get_column_letter(c + 1)}{row_idx + 1}")
                if first_problem_col is None:
                    first_problem_col = c
        rows.append(b_vals)
        rows.append(s_vals)

    return {
        "columns": columns,
        "row_headers": row_headers,
        "rows": rows,
        "highlights": highlights,
        "first_problem_col": first_problem_col,
        "problem_summary": f"차이 셀: {_summarize_positions(problem_items)}" if problem_items else "",
        "total_count": len(diff_indices),
        "shown_count": min(len(diff_indices), 5),
        "unit": "행",
    }


def _pick_representative_columns(
    frame: pd.DataFrame,
    row_positions: list[int],
    key_columns: tuple[str, ...],
    max_extra: int = _MAX_ROW_PREVIEW_EXTRA_COLS,
) -> list[str]:
    candidates = [col for col in frame.columns if col not in key_columns]
    if not candidates or max_extra <= 0:
        return []
    populated: list[str] = []
    remaining: list[str] = []
    for col in candidates:
        if any(not is_blank(frame.at[pos, col]) for pos in row_positions):
            populated.append(col)
        else:
            remaining.append(col)
    return (populated + remaining)[:max_extra]


def _build_row_preview_payload(
    frame: pd.DataFrame,
    sheet: SheetData,
    header_row: int,
    row_positions: list[int],
    key_columns: tuple[str, ...],
    *,
    total_count: int,
    row_label_header: str = "제출 행",
    highlight_key_mode: str = "all",
    status_col_header: str = "",
    status_value: str = "",
    tone: str = "error",
) -> dict[str, object]:
    preview_positions = row_positions[:_MAX_ISSUE_PREVIEW_ROWS]
    extra_cols = _pick_representative_columns(frame, preview_positions, key_columns)
    columns = [row_label_header] + [f"{k} (기준)" for k in key_columns] + extra_cols
    if status_col_header:
        columns.append(status_col_header)

    rows: list[list[str]] = []
    highlights: list[tuple[int, int, str]] = []
    for r_out, pos in enumerate(preview_positions):
        excel_row = _excel_row_number(sheet, pos, header_row)
        row_vals = [f"{excel_row:,}행"]
        for k_idx, key_col in enumerate(key_columns):
            val = frame.at[pos, key_col]
            blank = is_blank(val)
            row_vals.append("(비어 있음)" if blank else _format_preview_value(val))
            if highlight_key_mode == "all" or (highlight_key_mode == "blank" and blank):
                highlights.append((r_out, 1 + k_idx, tone))
        for extra_col in extra_cols:
            row_vals.append(_format_preview_value(frame.at[pos, extra_col]))
        if status_col_header:
            row_vals.append(status_value)
            highlights.append((r_out, len(columns) - 1, tone))
        rows.append(row_vals)

    return {
        "columns": columns,
        "rows": rows,
        "highlights": highlights,
        "total_count": total_count,
        "shown_count": len(rows),
        "unit": "건",
        "first_problem_col": 1 if key_columns else 0,
    }


def _build_already_merged_payload(
    frame: pd.DataFrame,
    sheet: SheetData,
    header_row: int,
    row_positions: list[int],
    source_col_letter: str,
    file_name: str,
    *,
    total_count: int,
) -> dict[str, object]:
    """원본의 출처파일명 헤더 셀 위치와 중복 파일명이 들어 있는 데이터 행 미리보기 그리드를 만든다."""
    preview_positions = row_positions[:_MAX_ISSUE_PREVIEW_ROWS]
    extra_cols = _pick_representative_columns(frame, preview_positions, (SOURCE_COLUMN,))
    source_header = f"{SOURCE_COLUMN}\n({source_col_letter}{header_row})"
    columns = ["원본 행"] + extra_cols + [source_header]
    column_tooltips = ["원본 행"] + extra_cols + [f"원본 헤더 {source_col_letter}{header_row} ({SOURCE_COLUMN})"]

    rows: list[list[str]] = []
    highlights: list[tuple[int, int, str]] = []
    source_col_idx = len(columns) - 1
    for r_out, pos in enumerate(preview_positions):
        excel_row = _excel_row_number(sheet, pos, header_row)
        row_vals = [f"{excel_row:,}행"]
        for extra_col in extra_cols:
            row_vals.append(_format_preview_value(frame.at[pos, extra_col]))
        row_vals.append(_format_preview_value(frame.at[pos, SOURCE_COLUMN]))
        highlights.append((r_out, source_col_idx, "warning"))
        rows.append(row_vals)

    return {
        "columns": columns,
        "column_tooltips": column_tooltips,
        "rows": rows,
        "highlights": highlights,
        "problem_summary": f"원본 {source_col_letter}{header_row}({SOURCE_COLUMN}) 열에 '{file_name}' 이미 있음",
        "total_count": total_count,
        "shown_count": len(rows),
        "unit": "행",
        "first_problem_col": source_col_idx,
    }


def _build_cross_file_conflict_payload(
    all_keys: list[tuple[str, ...]],
    component_conflicts: dict[tuple[str, ...], list[Path]],
    sheets: dict[str, SheetData],
    header_row: int,
    key_columns: tuple[str, ...],
    base_headers: list[str],
    numeric_key_columns: frozenset[str],
) -> dict[str, object]:
    value_columns = [col for col in base_headers if col not in key_columns]
    # Limit to top conflict keys (up to 10 preview rows, keeping at least 1 full conflict group).
    target_keys = set(all_keys[:_MAX_ISSUE_PREVIEW_ROWS])
    key_file_entries: dict[tuple[tuple[str, ...], str], list[tuple[int, str]]] = {}
    involved_paths = {
        path
        for key in target_keys
        for path in component_conflicts.get(key, ())
    }
    for path in involved_paths:
        sheet = sheets.get(str(path.resolve()))
        if sheet is None:
            continue
        active = sheet.frame.loc[sheet.active_rows(value_columns)]
        if active.empty:
            continue
        key_cols_data = [active[k].tolist() for k in key_columns]
        for idx, key_parts in zip(active.index, zip(*key_cols_data)):
            norm_key = _left_key(key_parts, key_columns, numeric_key_columns)
            if norm_key not in target_keys:
                continue
            excel_row = _excel_row_number(sheet, int(idx), header_row)
            populated_pairs: list[str] = []
            for col in value_columns:
                val = sheet.frame.at[idx, col]
                if not is_blank(val):
                    populated_pairs.append(f"{col}={_format_preview_value(val)}")
                    if len(populated_pairs) >= 3:
                        break
            summary = ", ".join(populated_pairs) if populated_pairs else "(입력값 없음)"
            key_file_entries.setdefault((norm_key, path.name), []).append((excel_row, summary))

    rows: list[list[str]] = []
    highlights: list[tuple[int, int, str]] = []
    shown_keys = 0
    for key_val in all_keys[:_MAX_ISSUE_PREVIEW_ROWS]:
        key_text = key_val[0] if len(key_columns) == 1 else display_composite_key(key_columns, key_val)
        paths_for_key = sorted(dict.fromkeys(component_conflicts[key_val]), key=lambda p: p.name.casefold())
        key_rows: list[list[str]] = []
        for path in paths_for_key:
            occurrences = key_file_entries.get((key_val, path.name))
            if occurrences:
                excel_row, summary = occurrences[0]
                key_rows.append([key_text, path.name, f"{excel_row:,}행", summary])
            else:
                key_rows.append([key_text, path.name, "-", "-"])
        if rows and len(rows) + len(key_rows) > _MAX_ISSUE_PREVIEW_ROWS:
            break
        for entry in key_rows:
            r_idx = len(rows)
            rows.append(entry)
            highlights.append((r_idx, 0, "error"))
            highlights.append((r_idx, 1, "error"))
        shown_keys += 1

    return {
        "columns": ["중복 기준값", "충돌 파일명", "행", "주요 입력값"],
        "rows": rows,
        "highlights": highlights,
        "total_count": len(all_keys),
        "shown_count": shown_keys,
        "unit": "건",
        "max_col_width": 220,
    }


@dataclass
class FileValidation:
    path: Path
    row_count: int | str = "-"
    status: str = "대기"
    issues: list[ValidationIssue] = field(default_factory=list)

    @property
    def has_error(self) -> bool:
        return any(issue.severity == "오류" for issue in self.issues)

    @property
    def has_warning(self) -> bool:
        return any(issue.severity == "경고" for issue in self.issues)


@dataclass
class SheetData:
    headers: list[str]
    normalized_headers: list[str]
    title_rows: list[list[object]]
    frame: pd.DataFrame
    sheet_name: str = ""
    blank_data_header_cells: list[str] = field(default_factory=list)
    source_max_row: int = 0
    source_row_numbers: tuple[int, ...] | None = None
    raw_headers: list[object] = field(default_factory=list)

    def header_confirmation(self, row_number: int) -> str:
        numeric = any(not isinstance(v, str) or v.strip().isdecimal() for v in self.raw_headers)
        prior = any(sum(not is_blank(v) for v in row) >= 2 for row in self.title_rows)
        if not (numeric or prior):
            return ""
        def sample(values):
            return " | ".join(display_header(v)[:30] for v in values[:5])
        lines = [f"{row_number}행을 헤더로 사용하면 그 위의 행은 제목으로 처리됩니다."]
        if self.title_rows:
            lines.append("이전 행　" + sample(self.title_rows[-1]))
        lines.append("헤더 후보　" + sample(self.headers))
        if not self.frame.empty:
            lines.append("첫 데이터　" + sample(self.frame.iloc[0].tolist()))
        return "\n".join(lines + ["이 헤더로 병합하시겠습니까?"])

    _masks: dict[tuple[str, ...] | None, pd.Series] = field(
        default_factory=dict, init=False, repr=False, compare=False
    )

    def active_rows(self, columns: list[str] | None = None) -> pd.Series:
        """검증 후 읽기 전용인 시트에 한정한다. 병합은 복사본만 수정한다."""
        key = None if columns is None else tuple(columns)
        if key not in self._masks:
            self._masks[key] = active_row_mask(self.frame, columns)
        return self._masks[key]


@dataclass
class BaseInspection:
    detected_header_row: int
    headers: list[str]
    warning: str = ""
    recommended_keys: tuple[str, ...] = ()
    stamp: FileStamp | None = None
    isolated: bool = False


@dataclass
class ValidationResult:
    mode: str
    base_path: Path
    header_row: int
    key: tuple[str, ...]
    files: list[Path]
    base_sheet: SheetData | None
    sheets: dict[str, SheetData]
    file_results: dict[str, FileValidation]
    issues: list[ValidationIssue]
    stamps: dict[str, FileStamp]
    elapsed: float
    base_ok: bool
    output_suffix: str = ".xlsx"
    output_rows: int = 0
    output_columns: int = 0
    last_data_row: int | None = None

    @property
    def output_error(self) -> str:
        if not self.base_ok:
            return ""
        try:
            _check_output_limits(self.header_row, self.output_rows, self.output_columns, self.output_suffix)
        except ValueError as exc:
            return str(exc)
        return ""

    @property
    def normal_paths(self) -> list[Path]:
        return [
            path for path in self.files
            if not self.file_results[str(path.resolve())].has_error
        ]

    @property
    def error_paths(self) -> list[Path]:
        return [
            path for path in self.files
            if self.file_results[str(path.resolve())].has_error
        ]

    @property
    def warning_paths(self) -> list[Path]:
        return [
            path for path in self.files
            if self.file_results[str(path.resolve())].has_warning
            and not self.file_results[str(path.resolve())].has_error
        ]


@dataclass
class MergeSummary:
    output_path: Path
    row_count: int
    file_count: int
    warning_count: int
    elapsed: float
    csv_total_rows: int | None = None


def discover_excel_files(folder: Path) -> list[Path]:
    files = []
    for path in folder.iterdir():
        if not path.is_file():
            continue
        if path.suffix.lower() not in SUPPORTED_SUFFIXES:
            continue
        if path.name.startswith("~$") or path.name.startswith(RESULT_PREFIX):
            continue
        files.append(path.resolve())
    return sorted(files, key=lambda item: item.name.casefold())


def result_path_for(base_path: Path, suffix: str = ".xlsx") -> Path:
    if suffix.lower() not in OUTPUT_SUFFIXES:
        raise ValueError(f"지원하지 않는 결과 파일 형식입니다: {suffix}")
    return base_path.parent / f"{RESULT_PREFIX}{base_path.stem}{suffix.lower()}"


class _ExcelComSession:
    """Manage only the Excel instance created by this session."""

    def __init__(self) -> None:
        self.excel = None
        self._books: list[object] = []
        self._process_handle = None
        self.pid: int | None = None
        self._may_quit = True
        self._pythoncom = None
        self._win32event = None
        self._win32process = None

    def __enter__(self) -> _ExcelComSession:
        import pythoncom
        import win32api
        import win32con
        import win32event
        import win32process
        import win32com.client

        self._pythoncom = pythoncom
        self._win32event = win32event
        self._win32process = win32process
        pythoncom.CoInitialize()
        try:
            try:
                existing_pids = set(win32process.EnumProcesses())
            except Exception:
                existing_pids = None
                logging.getLogger(__name__).warning(
                    "기존 프로세스 목록을 확인하지 못해 강제 종료를 사용하지 않습니다.", exc_info=True
                )
            self.excel = win32com.client.DispatchEx("Excel.Application")
            try:
                _, pid = win32process.GetWindowThreadProcessId(self.excel.Hwnd)
                if not pid:
                    raise RuntimeError("Excel 창의 PID를 확인할 수 없습니다.")
            except Exception:
                logging.getLogger(__name__).warning(
                    "Excel 인스턴스의 PID를 확인하지 못해 강제 종료를 사용하지 않습니다.", exc_info=True
                )
            else:
                if existing_pids is not None and pid in existing_pids:
                    self._may_quit = False
                    raise RuntimeError("새 Excel 인스턴스를 확인하지 못했습니다. 기존 Excel은 종료하지 않습니다.")
                if existing_pids is not None:
                    try:
                        self._process_handle = win32api.OpenProcess(
                            win32con.SYNCHRONIZE | win32con.PROCESS_TERMINATE, False, pid
                        )
                        self.pid = pid
                    except Exception:
                        logging.getLogger(__name__).warning(
                            "Excel 인스턴스의 프로세스 핸들을 확보하지 못했습니다.", exc_info=True
                        )
            self.excel.Visible = False
            self.excel.DisplayAlerts = False
            self.excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
            self.excel.EnableEvents = False
            return self
        except BaseException:
            self.__exit__(*sys.exc_info())
            raise

    def open_workbook(self, path: Path, **kwargs):
        book = self.excel.Workbooks.Open(str(path.resolve()), **kwargs)
        self._books.append(book)
        return book

    def close_workbook(self, book) -> None:
        book.Close(SaveChanges=False)
        self._books = [item for item in self._books if item is not book]

    def __exit__(self, exc_type, exc_value, traceback) -> None:
        log = logging.getLogger(__name__)
        try:
            for book in reversed(self._books):
                try:
                    book.Close(SaveChanges=False)
                except Exception:
                    log.warning("Excel 통합 문서를 닫지 못했습니다.", exc_info=True)
            book = None
            self._books.clear()
            excel = self.excel
            self.excel = None
            if excel is not None and self._may_quit:
                try:
                    excel.Quit()
                except Exception:
                    log.warning("Excel.Quit()에 실패했습니다.", exc_info=True)
            excel = None
            gc.collect()
            handle = self._process_handle
            if handle is not None:
                try:
                    state = self._win32event.WaitForSingleObject(handle, 2000)
                    if state == self._win32event.WAIT_TIMEOUT:
                        # The open handle still identifies this session's process,
                        # even if Windows has reused its numeric PID elsewhere.
                        self._win32process.TerminateProcess(handle, 1)
                        if self._win32event.WaitForSingleObject(handle, 2000) != self._win32event.WAIT_OBJECT_0:
                            log.warning("Excel 프로세스 종료를 확인하지 못했습니다 (PID %s).", self.pid)
                    elif state != self._win32event.WAIT_OBJECT_0:
                        log.warning("Excel 프로세스 종료 상태를 확인하지 못했습니다: %s", state)
                except Exception:
                    log.warning("Excel 프로세스를 정리하지 못했습니다 (PID %s).", self.pid, exc_info=True)
                finally:
                    handle.Close()
                    self._process_handle = None
        finally:
            self._pythoncom.CoUninitialize()


def _convert_xls_with_excel(source: Path, destination: Path) -> None:
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError(
            ".xls 처리를 위한 Microsoft Excel 자동화 모듈을 사용할 수 없습니다. "
            "파일을 .xlsx로 변환한 뒤 다시 시도하십시오."
        ) from exc

    try:
        with _ExcelComSession() as session:
            workbook = None
            try:
                workbook = session.open_workbook(
                    source, UpdateLinks=0, ReadOnly=True, IgnoreReadOnlyRecommended=True
                )
                workbook.SaveAs(str(destination.resolve()), FileFormat=51)
                session.close_workbook(workbook)
            finally:
                workbook = None
    except Exception as exc:
        raise RuntimeError(
            f".xls 파일을 .xlsx로 변환하지 못했습니다: {source.name}. "
            "Microsoft Excel 설치 여부와 파일 상태를 확인하십시오."
        ) from exc


@contextmanager
def xlsx_compatible_path(path: Path) -> Iterator[Path]:
    suffix = path.suffix.lower()
    if suffix not in {".xls", ".csv"}:
        yield path
        return
    with tempfile.TemporaryDirectory(prefix="excelmerge_convert_") as temp_dir:
        converted = Path(temp_dir) / f"{path.stem}.xlsx"
        if suffix == ".xls":
            _convert_xls_with_excel(path, converted)
        else:
            raw = _read_raw_sheet(path)
            workbook = Workbook()
            try:
                sheet = workbook.active
                for r, row in enumerate(raw.itertuples(index=False, name=None), 1):
                    for c, value in enumerate(row, 1):
                        if isinstance(value, str):
                            _check_text_length(value, r, c)
                            sheet.cell(r, c, value).data_type = "s"
                        elif not is_blank(value):
                            sheet.cell(r, c, value)
                workbook.save(converted)
            finally:
                workbook.close()
        yield converted


_SPREADSHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_DOCUMENT_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_LARGE_WORKSHEET_XML_SIZE = 4 * 1024 * 1024
_MAX_REPORTED_FORMULA_CELLS = 20


@dataclass(frozen=True)
class WorksheetScan:
    """첫 워크시트에서 값 또는 수식이 실제로 존재하는 범위이다."""

    max_row: int
    max_column: int
    meaningful_row_count: int
    uncached_formula_cells: tuple[str, ...]
    xml_size: int
    trailing_styles: dict[tuple[str, str], str]
    merged_ranges: tuple[str, ...]
    error_values: dict[tuple[int, int], ExcelCellError]
    fast_scanned: bool = False
    cell_style_ids: dict[tuple[int, int], int] | None = None
    uncached_formula_count: int = 0

    @property
    def has_large_xml_with_small_data_range(self) -> bool:
        return self.xml_size >= _LARGE_WORKSHEET_XML_SIZE and self.max_row <= 10_000


# Only row tags enter Python; cell/value tags are searched in C over each chunk.
_FAST_TAG_PATTERN = re.compile(rb"""<(?:"[^"]*"|'[^']*'|[^'">])*>""")
_FAST_ROW_PATTERN = re.compile(rb"</?(?:[A-Za-z_][A-Za-z0-9_.-]*:)?row(?=[\s/>])([^>]*)>")
_FAST_XML_PREFIX = rb"(?:[A-Za-z_][A-Za-z0-9_.-]*:)?"
_FAST_TEXT_CONTENT = rb"(?:\s[^<>]*?)?(?<!/)>[^<]"
_FAST_VALUE_PATTERN = re.compile(
    rb"<" + _FAST_XML_PREFIX + rb"v" + _FAST_TEXT_CONTENT
    + rb"|<" + _FAST_XML_PREFIX + rb"is(?:\s[^<>]*?)?(?<!/)>"
    + rb"(?:(?!</" + _FAST_XML_PREFIX + rb"is[\s>]).)*?"
    + rb"<" + _FAST_XML_PREFIX + rb"t" + _FAST_TEXT_CONTENT,
    re.S,
)
_FAST_ATTR_PATTERN = re.compile(rb"""\s+([A-Za-z_][A-Za-z0-9_.:-]*)\s*=\s*(["'])(.*?)\2""", re.S)
_FAST_ERROR_PATTERN = re.compile(rb"""\bt\s*=\s*(?:"(?:e"|[^"]*&#)|'(?:e'|[^']*&#))""")
_FAST_MAX_TAG_SIZE = 64 * 1024
# Candidate long tags are checked separately, without rejecting long text runs.
_FAST_LONG_TOKEN_PATTERN = re.compile(rb"<[^<]{65536}")
_FAST_SPECIAL_MARKERS = (b"<!", b"<f", b":f", b"<mergeCell", b":mergeCell")


def _try_fast_scan_worksheet(archive: zipfile.ZipFile, worksheet_part: str, xml_size: int) -> WorksheetScan | None:
    """Stream dense rows without constructing or parsing individual cells."""
    pending = b""
    value_pending = b""
    row_count = last_row_r = 0
    in_row = row_has_value = False
    first_chunk = True
    with archive.open(worksheet_part) as worksheet_xml:
        while chunk := worksheet_xml.read(256 * 1024):
            _check_active_validation_cancel()
            if first_chunk:
                first_chunk = False
                if chunk.startswith((b"\xff\xfe", b"\xfe\xff")) or b"\x00" in chunk[:200]:
                    return None
            combined = pending + chunk
            # Only the last tag can be incomplete. Inspect it with quote awareness,
            # so even an attribute containing '>' cannot break boundary handling.
            last_open = combined.rfind(b"<")
            pending = b""
            if last_open >= 0 and _FAST_TAG_PATTERN.match(combined, last_open) is None:
                pending = combined[last_open:]
                combined = combined[:last_open]
                if len(pending) > _FAST_MAX_TAG_SIZE:
                    return None
            if (any(marker in combined for marker in _FAST_SPECIAL_MARKERS)
                    or _FAST_ERROR_PATTERN.search(combined)):
                return None
            for long_token in _FAST_LONG_TOKEN_PATTERN.finditer(combined):
                complete = _FAST_TAG_PATTERN.match(combined, long_token.start())
                if complete is None or complete.end() - complete.start() > _FAST_MAX_TAG_SIZE:
                    return None
            consumed = 0
            for match in _FAST_ROW_PATTERN.finditer(combined):
                if in_row and not row_has_value:
                    if value_pending:
                        row_has_value = _FAST_VALUE_PATTERN.search(value_pending + combined[consumed:match.start()]) is not None
                    else:
                        row_has_value = _FAST_VALUE_PATTERN.search(combined, consumed, match.start()) is not None
                tag = match.group()
                consumed = match.end()
                if tag.startswith(b"</"):
                    if not in_row or not row_has_value:
                        return None
                    in_row = False
                    continue
                if in_row or tag.endswith(b"/>"):
                    return None
                # Parse attributes only on row starts, never on every cell.
                attributes = match[1]
                attrs = {}
                attr_end = 0
                for attr in _FAST_ATTR_PATTERN.finditer(attributes):
                    if attributes[attr_end:attr.start()].strip() or attr[1] in attrs:
                        return None
                    attrs[attr[1]] = attr[3]
                    attr_end = attr.end()
                if attributes[attr_end:].strip():
                    return None
                row_r = attrs.get(b"r", b"")
                if not row_r.isdigit() or len(row_r) > 7:
                    return None
                row_number = int(row_r)
                if not last_row_r < row_number <= EXCEL_MAX_ROWS:
                    return None
                last_row_r = row_number
                row_count += 1
                in_row, row_has_value = True, False
                value_pending = b""
            if in_row and not row_has_value:
                # A complete <v>/<t> may end at a chunk boundary before its text.
                # Retain only an unresolved row fragment, with a bounded fallback.
                fragment = value_pending + combined[consumed:]
                row_has_value = _FAST_VALUE_PATTERN.search(fragment) is not None
                value_pending = b"" if row_has_value else fragment
                if len(value_pending) > _FAST_MAX_TAG_SIZE:
                    return None
    if pending or in_row or row_count == 0:
        return None
    if xml_size >= _LARGE_WORKSHEET_XML_SIZE and xml_size > row_count * 4096:
        return None
    if last_row_r - row_count > max(10_000, row_count * 4):
        return None
    return WorksheetScan(
        max_row=last_row_r, max_column=0, meaningful_row_count=row_count,
        uncached_formula_cells=(), xml_size=xml_size, trailing_styles={},
        merged_ranges=(), error_values={}, fast_scanned=True,
    )


def _first_worksheet_part(archive: zipfile.ZipFile) -> str:
    workbook_root = ElementTree.fromstring(archive.read("xl/workbook.xml"))
    first_sheet = workbook_root.find(f"{{{_SPREADSHEET_NS}}}sheets/{{{_SPREADSHEET_NS}}}sheet")
    if first_sheet is None:
        raise ValueError("통합 문서에 워크시트가 없습니다.")
    relationship_id = first_sheet.attrib.get(f"{{{_DOCUMENT_REL_NS}}}id")
    if not relationship_id:
        raise ValueError("첫 번째 워크시트의 연결 정보를 찾을 수 없습니다.")

    relationships_root = ElementTree.fromstring(
        archive.read("xl/_rels/workbook.xml.rels")
    )
    for relationship in relationships_root.findall(f"{{{_PACKAGE_REL_NS}}}Relationship"):
        if relationship.attrib.get("Id") != relationship_id:
            continue
        target = relationship.attrib.get("Target", "")
        if not target:
            break
        if target.startswith("/"):
            return target.lstrip("/")
        return posixpath.normpath(posixpath.join("xl", target))
    raise ValueError("첫 번째 워크시트 파일을 찾을 수 없습니다.")


@lru_cache(maxsize=128)
def _scan_first_worksheet_cached(
    resolved_path: str,
    stamp: FileStamp,
) -> WorksheetScan:
    """서식 전용 셀을 제외하고 XLSX XML을 한 번만 스트리밍한다."""
    del stamp  # 파일 변경 시 캐시 키를 바꾸기 위한 값이다.
    max_row = max_column = meaningful_row_count = 0
    merged_ranges: list[str] = []
    uncached_formulas: list[str] = []
    uncached_formula_count = 0
    trailing_styles: dict[tuple[str, str], str] = {}
    error_values: dict[tuple[int, int], ExcelCellError] = {}
    prefix = f"{_SPREADSHEET_NS}}}"
    cell_tag, row_tag = prefix + "c", prefix + "row"
    formula_tag, value_tag = prefix + "f", prefix + "v"
    inline_tag, text_tag = prefix + "is", prefix + "t"
    merge_tag = prefix + "mergeCell"

    parser = expat.ParserCreate(namespace_separator="}")
    cell_type = ""
    value_present = False
    coordinate: str | None = None
    style_id: str | None = None
    error_parts: list[str] | None = None
    has_formula = has_value = has_inline_text = in_inline = False
    row_has_value = False

    def mark_value(text: str) -> None:
        nonlocal has_value
        has_value = has_value or bool(text)

    def mark_error_value(text: str) -> None:
        mark_value(text)
        if error_parts is not None:
            error_parts.append(text)

    def mark_inline_text(text: str) -> None:
        nonlocal has_inline_text
        has_inline_text = has_inline_text or bool(text)

    def start_element(tag: str, attrs: dict[str, str]) -> None:
        nonlocal coordinate, style_id, has_formula, has_value, has_inline_text, in_inline
        nonlocal row_has_value, error_parts, cell_type, value_present
        if tag == row_tag:
            row_has_value = False
        elif tag == cell_tag:
            coordinate = attrs.get("r")
            cell_type = attrs.get("t", "")
            value_present = False
            raw_style = attrs.get("s")
            if raw_style and raw_style != "0" and coordinate:
                row_idx, col_idx = coordinate_to_tuple(coordinate)
                cell_style_ids[row_idx, col_idx] = int(raw_style)
            style_id = raw_style if collect_styles else None
            error_parts = [] if attrs.get("t") == "e" else None
            has_formula = has_value = has_inline_text = in_inline = False
        elif coordinate:
            if tag == formula_tag:
                has_formula = True
            elif tag == value_tag:
                value_present = True
                parser.CharacterDataHandler = mark_value if error_parts is None else mark_error_value
            elif tag == inline_tag:
                in_inline = True
            elif tag == text_tag and in_inline:
                parser.CharacterDataHandler = mark_inline_text
        elif tag == merge_tag:
            merged_ranges.append(attrs["ref"])

    def end_element(tag: str) -> None:
        nonlocal coordinate, in_inline, max_row, max_column, row_has_value
        nonlocal meaningful_row_count, uncached_formula_count
        if tag == cell_tag and coordinate:
            if has_formula or has_value or has_inline_text:
                row_index, column_index = coordinate_to_tuple(coordinate)
                max_column = max(max_column, column_index)
                max_row = max(max_row, row_index)
                row_has_value = True
                if error_parts:
                    error_values[row_index, column_index] = ExcelCellError("".join(error_parts))
                if (
                    has_formula and not has_value
                    and not (cell_type == "str" and value_present)
                ):
                    uncached_formula_count += 1
                    if len(uncached_formulas) < _MAX_REPORTED_FORMULA_CELLS:
                        uncached_formulas.append(coordinate)
            elif style_id and style_id != "0" and not row_has_value:
                column = coordinate.rstrip("0123456789")
                trailing_styles.setdefault((column, style_id), coordinate)
            coordinate = None
        elif tag == row_tag and row_has_value:
            meaningful_row_count += 1
            trailing_styles.clear()
        elif tag == value_tag or tag == text_tag:
            parser.CharacterDataHandler = None
        elif tag == inline_tag:
            in_inline = False

    with zipfile.ZipFile(resolved_path, "r") as archive:
        worksheet_part = _first_worksheet_part(archive)
        xml_size = archive.getinfo(worksheet_part).file_size
        fast_result = _try_fast_scan_worksheet(archive, worksheet_part, xml_size)
        if fast_result is not None:
            return fast_result
        collect_styles = xml_size >= _LARGE_WORKSHEET_XML_SIZE
        cell_style_ids: dict[tuple[int, int], int] = {}
        parser.StartElementHandler = start_element
        parser.EndElementHandler = end_element
        with archive.open(worksheet_part) as worksheet_xml:
            try:
                while chunk := worksheet_xml.read(256 * 1024):
                    _check_active_validation_cancel()
                    parser.Parse(chunk, False)
                parser.Parse(b"", True)
            finally:
                parser.StartElementHandler = None
                parser.EndElementHandler = None
                parser.CharacterDataHandler = None

    return WorksheetScan(
        max_row, max_column, meaningful_row_count, tuple(uncached_formulas),
        xml_size, trailing_styles, tuple(merged_ranges), error_values,
        cell_style_ids=cell_style_ids,
        uncached_formula_count=uncached_formula_count,
    )


def _scan_first_worksheet(path: Path) -> WorksheetScan:
    stamp = file_stamp(path)
    return _scan_first_worksheet_cached(
        str(path.resolve()), stamp
    )


def _read_csv_sheet(path: Path, nrows: int | None = None) -> tuple[pd.DataFrame, str]:
    last_error = None
    with path.open("rb") as stream:
        bom = stream.read(4)
    utf16_bom = bom.startswith((b"\xff\xfe", b"\xfe\xff")) and not bom.startswith(b"\xff\xfe\x00\x00")
    encodings = ("utf-16",) if utf16_bom else ("utf-8-sig", "cp949")
    for encoding in encodings:
        try:
            with path.open("r", encoding=encoding, newline="") as stream:
                delimiter = ","
                if utf16_bom:
                    first_line = stream.readline()
                    stream.seek(0)
                    if first_line.count("\t") > first_line.count(","):
                        delimiter = "\t"
                reader = csv.reader(stream, delimiter=delimiter, strict=True)
                try:
                    rows = []
                    for index, row in enumerate(islice(reader, nrows)):
                        if index % 4096 == 0:
                            _check_active_validation_cancel()
                        rows.append(row)
                except csv.Error as exc:
                    raise ValueError(f"CSV 형식 오류 ({reader.line_num}행): {exc}") from exc
            width = max((len(row) for row in rows), default=0)
            return pd.DataFrame(rows, columns=range(width), dtype=object), "CSV"
        except UnicodeError as exc:
            last_error = exc
    raise ValueError("CSV 문자 인코딩을 읽을 수 없습니다. UTF-8, UTF-16(BOM) 또는 CP949로 저장하십시오.") from last_error


def _read_raw_sheet_uncached(
    path: Path, nrows: int | None = None
) -> tuple[pd.DataFrame, str]:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return _read_csv_sheet(path, nrows)
    has_calamine = importlib.util.find_spec("python_calamine") is not None
    if suffix == ".xls" and not has_calamine:
        with xlsx_compatible_path(path) as converted:
            return _read_raw_sheet_with_name(converted, nrows)

    scan = _scan_first_worksheet(path) if suffix in {".xlsx", ".xlsm"} else None
    _check_active_validation_cancel()
    row_limit = nrows
    if scan is not None:
        row_limit = scan.max_row if nrows is None else min(nrows, scan.max_row)
    errors = {
        (row, column): value
        for (row, column), value in (scan.error_values.items() if scan else ())
        if row_limit is None or row <= row_limit
    }
    # Excel readers may expose error cells as blanks, including cells beyond the
    # non-empty area they report. Restore these from the worksheet scan.
    usecols = range(scan.max_column) if scan is not None and not scan.fast_scanned and not errors else None
    engine = (
        "calamine"
        if has_calamine and not (scan and scan.has_large_xml_with_small_data_range)
        else "openpyxl"
    )
    with pd.ExcelFile(path, engine=engine) as excel_file:
        sheet_name = excel_file.sheet_names[0]
        if scan is not None and not scan.fast_scanned and (scan.max_row == 0 or scan.max_column == 0):
            return pd.DataFrame(), sheet_name
        frame = pd.read_excel(
            excel_file, sheet_name=0, header=None, dtype=object,
            nrows=row_limit, usecols=usecols, na_filter=False,
        )
    _check_active_validation_cancel()
    if scan is not None and not scan.fast_scanned:
        frame = frame.iloc[:, :scan.max_column]
    if errors:
        last_row = max(max(row for row, _ in errors), len(frame.index))
        last_column = max(max(column for _, column in errors), len(frame.columns))
        frame = frame.reindex(index=range(last_row), columns=range(last_column)).astype(object)
        for (row, column), value in errors.items():
            frame.iat[row - 1, column - 1] = value
    return frame, sheet_name


@lru_cache(maxsize=4)
def _raw_sheet_cached(path: str, stamp: FileStamp, nrows: int | None):
    return _read_raw_sheet_uncached(Path(path), nrows)


def _read_raw_sheet_with_name(
    path: Path, nrows: int | None = None, *, readonly=False, stamp: FileStamp | None = None
):
    resolved_stamp = stamp if stamp is not None else file_stamp(path)
    raw, name = _raw_sheet_cached(str(path.resolve()), resolved_stamp, nrows)
    return (raw if readonly else raw.copy(deep=True)), name


def _read_raw_sheet(path: Path, nrows: int | None = None) -> pd.DataFrame:
    return _read_raw_sheet_with_name(path, nrows)[0]


def _is_sparse_row_candidate(scan: WorksheetScan, header_row: int) -> bool:
    """값이 있는 행에 비해 마지막 행이 지나치게 먼 경우만 희소 로딩을 쓴다."""
    data_span = max(0, scan.max_row - header_row)
    meaningful_rows = max(scan.meaningful_row_count, 1)
    return data_span >= 10_000 and data_span > meaningful_rows * 8


def _read_sparse_ooxml_sheet_with_name(
    path: Path, header_row: int
) -> tuple[pd.DataFrame, str]:
    """제목/헤더 행과 값이 있는 데이터 행만 DataFrame으로 만든다."""
    workbook = load_workbook(
        path,
        read_only=False,
        data_only=True,
        keep_vba=False,
    )
    try:
        if not workbook.worksheets:
            raise ValueError("통합 문서에 워크시트가 없습니다.")
        worksheet = workbook.worksheets[0]
        values_by_row: dict[int, dict[int, object]] = {}
        max_column = 0

        for (row_index, column_index), cell in worksheet._cells.items():
            if isinstance(cell, MergedCell) or is_blank(cell.value):
                continue
            value = ExcelCellError(cell.value) if cell.data_type == "e" else cell.value
            values_by_row.setdefault(row_index, {})[column_index] = value
            max_column = max(max_column, column_index)

        row_numbers = list(range(1, header_row + 1))
        row_numbers.extend(
            row_index
            for row_index in sorted(values_by_row)
            if row_index > header_row
        )
        if max_column == 0:
            return pd.DataFrame(index=range(len(row_numbers))), worksheet.title

        rows = [
            [
                values_by_row.get(row_index, {}).get(column_index)
                for column_index in range(1, max_column + 1)
            ]
            for row_index in row_numbers
        ]
        return pd.DataFrame(rows, index=row_numbers, dtype=object), worksheet.title
    finally:
        workbook.close()


def _header_values(raw: pd.DataFrame, row_index: int) -> list[object]:
    if row_index < 0 or row_index >= len(raw.index):
        return []
    values = raw.iloc[row_index].tolist()
    last_nonblank = -1
    for index, value in enumerate(values):
        if not is_blank(value):
            last_nonblank = index
    return values[: last_nonblank + 1]


_KEY_NAME_HINTS = ("id", "key", "번호", "코드", "식별", "키", "순번", "일련", "ip", "mac", "uuid", "guid")
_NON_KEY_NAME_HINTS = ("이름", "명칭", "설명", "내용", "비고", "주소", "이메일", "전화", "날짜", "일자", "금액", "수량", "상태", "출처")
_MAX_RECOMMENDED_KEY_COLUMNS = 4
_MAX_RECOMMENDED_CANDIDATE_COLUMNS = 20


def _key_header_score(header: str, column_index: int) -> float:
    compact = "".join(header.casefold().split())
    score = 0.0
    if compact in {"id", "key", "ip", "mac", "uuid", "guid", "pk"}:
        score += 150.0
    elif any(hint in compact for hint in _KEY_NAME_HINTS):
        score += 100.0
    if any(hint in compact for hint in _NON_KEY_NAME_HINTS):
        score -= 70.0
    if column_index == 0:
        score += 18.0
    else:
        score += max(0.0, 8.0 - column_index)
    return score


def infer_key_headers(
    raw: pd.DataFrame, header_row: int, headers: list[str]
) -> tuple[str, ...]:
    """원본 데이터에서 중복과 빈 값이 없는 최소 단일키 또는 복합키를 추천한다."""
    if not headers or len(raw.index) <= header_row:
        return ()

    width = min(len(headers), len(raw.columns))
    normalized_headers = [normalized_text(header) for header in headers[:width]]
    header_counts: dict[str, int] = {}
    for header in normalized_headers:
        if header:
            header_counts[header] = header_counts.get(header, 0) + 1

    usable_indices = [
        index
        for index, header in enumerate(normalized_headers)
        if header and header_counts.get(header) == 1
    ]
    if not usable_indices:
        return ()

    data = raw.iloc[header_row:, :width]
    usable_mask = active_row_mask(data.iloc[:, usable_indices])
    if not usable_mask.any():
        return ()
    active_data = data.loc[usable_mask]

    values_by_column: dict[int, tuple[str, ...]] = {}
    for column_index in usable_indices:
        values = tuple(
            normalized_key(value)
            for value in active_data.iloc[:, column_index].tolist()
        )
        if all(value is not None for value in values):
            values_by_column[column_index] = values  # type: ignore[assignment]

    if not values_by_column:
        return ()

    distinct_counts = {
        index: len(set(values))
        for index, values in values_by_column.items()
    }

    ranked_columns = sorted(
        values_by_column,
        key=lambda index: (
            -_key_header_score(headers[index], index),
            -distinct_counts[index],
            index,
        ),
    )[:_MAX_RECOMMENDED_CANDIDATE_COLUMNS]
    ranked_columns.sort()

    unique_candidates: list[tuple[int, ...]] = []
    max_size = min(_MAX_RECOMMENDED_KEY_COLUMNS, len(ranked_columns))
    for size in range(1, max_size + 1):
        searched = False
        for candidate in combinations(ranked_columns, size):
            if any(set(other).issubset(candidate) for other in unique_candidates):
                continue
            searched = True
            seen = set()
            for value in zip(*(values_by_column[index] for index in candidate)):
                if value in seen:
                    break
                seen.add(value)
            else:
                unique_candidates.append(candidate)
        if not searched:
            break  # Every larger combination also contains a known unique subset.

    if not unique_candidates:
        return ()

    def candidate_score(candidate: tuple[int, ...]) -> tuple[float, int, tuple[int, ...]]:
        semantic = sum(_key_header_score(headers[index], index) for index in candidate)
        distinct_bonus = sum(
            distinct_counts[index] / len(active_data.index) * 10.0
            for index in candidate
        )
        size_penalty = (len(candidate) - 1) * 25.0
        return semantic + distinct_bonus - size_penalty, -len(candidate), tuple(-i for i in candidate)

    best = max(unique_candidates, key=candidate_score)
    return tuple(headers[index] for index in best)


def _shared_string_preview(path: Path, limit: int) -> pd.DataFrame | None:
    """Read only sampled rows for plain inline or shared strings, even without dimension."""
    ns = f"{{{_SPREADSHEET_NS}}}"
    strings = "xl/sharedStrings.xml"
    with zipfile.ZipFile(path) as archive:
        part = _first_worksheet_part(archive)
        if not part.startswith("xl/worksheets/"):
            return None
        rows = []
        needed = set()
        with archive.open(part) as stream:
            for _, row in ElementTree.iterparse(stream):
                if row.tag != ns + "row":
                    continue
                number = len(rows) + 1
                if row.get("r") != str(number) or not len(row) or len(row) > 256:
                    return None
                refs = []
                for column, cell in enumerate(row, 1):
                    if (cell.tag != ns + "c"
                            or cell.get("r") != f"{get_column_letter(column)}{number}"
                            or len(cell) != 1):
                        return None
                    if cell.get("t") == "inlineStr" and cell[0].tag == ns + "is":
                        inline = cell[0]
                        if len(inline) != 1 or inline[0].tag != ns + "t" or len(inline[0]):
                            return None
                        refs.append(inline[0].text)
                        continue
                    if cell.get("t") != "s" or cell[0].tag != ns + "v":
                        return None
                    index = int(cell[0].text or "-1")
                    if not 0 <= index < 100_000:
                        return None
                    refs.append(index)
                    needed.add(index)
                rows.append(refs)
                row.clear()
                if number == limit:
                    break
        if not rows:
            return None
        if not needed:
            return pd.DataFrame(rows, dtype=object)
        values = {}
        with archive.open(strings) as stream:
            index = 0
            for _, item in ElementTree.iterparse(stream):
                if item.tag != ns + "si":
                    continue
                if index in needed:
                    if len(item) != 1 or item[0].tag != ns + "t" or len(item[0]):
                        return None
                    text = item[0].text
                    if not text or "x005F_" in text:
                        return None
                    values[index] = text
                    if len(values) == len(needed):
                        return pd.DataFrame([[values.get(i, i) for i in r] for r in rows], dtype=object)
                item.clear()
                index += 1
    return None


@lru_cache(maxsize=8)
def _preview_rows(path: Path, stamp: FileStamp, limit: int) -> pd.DataFrame:
    # Keep previews separate so browsing does not evict validated full sheets.
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        try:
            raw = _shared_string_preview(path, limit)
        except (KeyError, ValueError, ElementTree.ParseError, zipfile.BadZipFile):
            raw = None
        if raw is None:
            book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
            try:
                sheet = book.worksheets[0]
                sheet.reset_dimensions()
                raw = pd.DataFrame(list(sheet.iter_rows(max_row=limit, values_only=True)), dtype=object)
            finally:
                book.close()
    else:
        raw, _ = _read_raw_sheet_uncached(path, nrows=limit)
    # The scan checks the full digest again before publishing the last row.
    stat = path.stat()
    if (stat.st_size, stat.st_mtime_ns) != (stamp.size, stamp.mtime_ns):
        raise ValueError("헤더를 읽는 중 원본 파일이 변경되었습니다. 다시 선택하십시오.")
    return raw


def inspect_base(path: Path, forced_header_row: int | None = None, *, recommend_keys: bool = True) -> BaseInspection:
    path = path.resolve()
    stamp = file_stamp(path)
    raw = _preview_rows(path, stamp, 205 if recommend_keys else 5)
    if raw.empty:
        raise ValueError("첫 번째 시트에 읽을 수 있는 셀이 없습니다.")

    candidates: list[tuple[float, int, list[object]]] = []
    for row_index in range(min(5, len(raw.index))):
        values = _header_values(raw, row_index)
        nonblank = [normalized_text(value) for value in values if not is_blank(value)]
        if not nonblank:
            continue
        unique = len(set(nonblank))
        contiguous = sum(1 for value in values if not is_blank(value))
        score = len(nonblank) * 10 + unique * 3 + contiguous - row_index * 0.01
        candidates.append((score, row_index + 1, values))

    if forced_header_row is not None:
        row = forced_header_row
        values = _header_values(raw, row - 1)
        if not values:
            raise ValueError(f"{row}행에서 헤더 값을 찾을 수 없습니다.")
        headers = [display_header(value) for value in values]
        return BaseInspection(
            row,
            headers,
            recommended_keys=infer_key_headers(raw, row, headers) if recommend_keys else (),
            stamp=stamp,
        )

    if not candidates:
        raise ValueError("1행부터 5행 사이에서 헤더 후보를 찾을 수 없습니다.")
    candidates.sort(reverse=True, key=lambda item: item[0])
    best = candidates[0]
    # 중간에 빈 열이 하나 있는 헤더보다 완전히 채워진 데이터 행의 점수가 높을 수 있다.
    # 짧은 제목 행의 문자열 두 개만으로는 높은 점수의 헤더 후보를 뒤집지 않는다.
    best_filled = sum(not is_blank(value) for value in best[2])
    for candidate in sorted(candidates, key=lambda item: item[1]):
        if candidate[1] >= best[1]:
            break
        values = candidate[2]
        labels = [value for value in values if not is_blank(value)]
        if (len(labels) >= 2
                and len(labels) >= best_filled - 1
                and len(values) >= len(best[2])
                and any(is_blank(value) for value in values)
                and all(isinstance(value, str) for value in labels)):
            best = candidate
            break
    warning = ""
    if len(candidates) > 1 and abs(best[0] - candidates[1][0]) < 5:
        warning = "헤더 후보 점수가 비슷합니다. 헤더 행을 직접 확인하십시오."
    headers = [display_header(value) for value in best[2]]
    return BaseInspection(
        best[1],
        headers,
        warning,
        infer_key_headers(raw, best[1], headers) if recommend_keys else (),
        stamp=stamp,
    )


def load_sheet(
    path: Path,
    header_row: int,
    canonical_headers: list[str] | None = None,
    sparse_data_rows: bool = False,
    nrows: int | None = None,
    stamp: FileStamp | None = None,
) -> SheetData:
    scan = (
        _scan_first_worksheet(path)
        if nrows is None and path.suffix.lower() in {".xlsx", ".xlsm"}
        else None
    )
    _check_active_validation_cancel()
    use_sparse_rows = bool(
        nrows is None
        and sparse_data_rows
        and scan is not None
        and _is_sparse_row_candidate(scan, header_row)
    )
    source_row_numbers = None
    if use_sparse_rows:
        try:
            raw, sheet_name = _read_sparse_ooxml_sheet_with_name(path, header_row)
            source_row_numbers = tuple(raw.index[header_row:])
        except Exception:
            # 특수한 OOXML 구조를 만나면 속도보다 기존 결과 보존을 우선한다.
            raw, sheet_name = _read_raw_sheet_with_name(path, nrows=nrows, readonly=True, stamp=stamp)
    else:
        raw, sheet_name = _read_raw_sheet_with_name(path, nrows=nrows, readonly=True, stamp=stamp)
    _check_active_validation_cancel()
    if raw.empty or len(raw.index) < header_row:
        raise ValueError(f"첫 번째 시트의 {header_row}행을 헤더로 읽을 수 없습니다.")
    header_values = raw.iloc[header_row - 1].tolist()
    last_named_header = -1
    for index, value in enumerate(header_values):
        if not is_blank(value):
            last_named_header = index

    data_slice = raw.iloc[header_row:]
    # Named headers already establish a minimum width. Check only the tail
    # for data under missing headers, preserving all intervening blank cells.
    width = last_named_header + 1
    for index in range(len(raw.columns) - 1, last_named_header, -1):
        if active_row_mask(data_slice.iloc[:, [index]]).any():
            width = index + 1
            break
    raw_headers = header_values[:width]
    headers = [display_header(value) for value in raw_headers]
    normalized_headers = [normalized_text(value) for value in raw_headers]
    if width == 0:
        raise ValueError(f"{header_row}행에 헤더가 없습니다.")
    blank_data_header_cells = [
        f"{get_column_letter(index + 1)}{header_row}"
        for index in range(width)
        if is_blank(raw_headers[index])
    ]
    data = raw.iloc[header_row:, :width].copy()
    data.columns = canonical_headers if canonical_headers is not None and len(canonical_headers) == width else headers
    data.reset_index(drop=True, inplace=True)
    title_rows = []
    for row_index in range(header_row - 1):
        values = raw.iloc[row_index].tolist()
        title_rows.append([v if isinstance(v, str) else excel_value(v) for v in values])
    return SheetData(
        headers, normalized_headers, title_rows, data,
        sheet_name, blank_data_header_cells,
        scan.max_row if scan is not None else len(raw.index), source_row_numbers, raw_headers,
    )


def _merged_cell_ranges(path: Path) -> tuple[str, ...]:
    _check_active_validation_cancel()
    if path.suffix.lower() == ".csv":
        return ()
    if path.suffix.lower() != ".xls":
        return _scan_first_worksheet(path).merged_ranges
    if importlib.util.find_spec("python_calamine") is not None:
        from python_calamine import CalamineWorkbook

        with CalamineWorkbook.from_path(path) as workbook:
            sheet = workbook.get_sheet_by_index(0)
            ranges = getattr(sheet, "merged_cell_ranges", None)
            if ranges is not None:
                return tuple(
                    f"{get_column_letter(first_col + 1)}{first_row + 1}:"
                    f"{get_column_letter(last_col + 1)}{last_row + 1}"
                    for (first_row, first_col), (last_row, last_col) in ranges
                )
    with xlsx_compatible_path(path) as converted:
        return _scan_first_worksheet(converted).merged_ranges


def _intersecting_merged_ranges(
    ranges: Iterable[str], first_row: int, last_row: int, last_column: int
) -> Iterator[str]:
    for ref in ranges:
        left, top, _, bottom = range_boundaries(ref)
        if left <= last_column and top <= last_row and bottom >= first_row:
            yield ref


def _merged_cell_issues(
    path: Path,
    sheet: SheetData,
    ranges: Iterable[str],
    first_row: int,
    last_row: int,
    last_column: int,
) -> Iterator[ValidationIssue]:
    for ref in _intersecting_merged_ranges(ranges, first_row, last_row, last_column):
        yield ValidationIssue(
            "오류", path.name, "병합된 셀",
            "헤더 또는 데이터 처리 범위에 병합된 셀이 있습니다.",
            "표시된 범위의 셀 병합을 해제하고 각 셀에 필요한 값을 입력한 뒤 다시 검증하십시오.",
            sheet_name=sheet.sheet_name,
            cell_address=ref,
            view_type="cell_list",
            diff_payload={
                "columns": ["시트", "병합 범위", "상태"],
                "rows": [[sheet.sheet_name, ref, "셀 병합됨"]],
                "highlights": [(0, 1, "error"), (0, 2, "error")],
                "total_count": 1,
                "shown_count": 1,
                "unit": "건",
                "group_key": "merged_cells",
            },
        )


def _uncached_formula_summary(path: Path, limit: int = 20) -> tuple[list[str], int]:
    """미계산 수식 셀의 대표 좌표 목록과 전체 건수를 함께 반환한다."""
    _check_active_validation_cancel()
    if path.suffix.lower() in {".xls", ".csv"}:
        return [], 0
    with xlsx_compatible_path(path) as readable:
        scan = _scan_first_worksheet(readable)
    cells = list(scan.uncached_formula_cells[:limit])
    total = max(scan.uncached_formula_count, len(scan.uncached_formula_cells))
    return cells, total


def _uncached_formula_cells(path: Path, limit: int = 20) -> list[str]:
    cells, _ = _uncached_formula_summary(path, limit=limit)
    return cells


def _build_uncached_formula_issue(
    file_name: str,
    sheet_name: str,
    missing_formula: list[str],
    total_count: int,
) -> ValidationIssue:
    formula_rows = [
        [sheet_name, coord, "계산 결과 없음"]
        for coord in missing_formula[:_MAX_ISSUE_PREVIEW_ROWS]
    ]
    coord_text = ", ".join(missing_formula)
    if total_count > len(missing_formula):
        coord_text = f"{coord_text} 외 {total_count - len(missing_formula):,}셀"
    return ValidationIssue(
        "오류", file_name, "수식 계산 결과 없음",
        coord_text,
        "Excel에서 수식을 다시 계산하고 저장한 뒤 재시도하십시오.",
        sheet_name=sheet_name,
        cell_address=coord_text,
        expected_value="저장된 수식 계산 결과",
        actual_value="계산 결과 없음",
        view_type="cell_list",
        diff_payload={
            "columns": ["시트", "셀 좌표", "상태"],
            "rows": formula_rows,
            "highlights": [
                (r_idx, col_idx, "error")
                for r_idx in range(len(formula_rows))
                for col_idx in (1, 2)
            ],
            "total_count": total_count,
            "shown_count": len(formula_rows),
            "unit": "셀",
        },
    )


def _duplicate_values(values: list[object]) -> set[object]:
    seen: set[object] = set()
    duplicates: set[object] = set()
    for value in values:
        if value in seen:
            duplicates.add(value)
        seen.add(value)
    return duplicates


def _comparable_title_rows(rows: list[list[object]]) -> list[list[str]]:
    """제목 비교에 의미 없는 각 행 오른쪽 끝의 빈 셀을 제거한다."""
    comparable: list[list[str]] = []
    for row in rows:
        trimmed = [normalized_text(v) for v in row]
        while trimmed and not trimmed[-1]:
            trimmed.pop()
        comparable.append(trimmed)
    return comparable


class BaseInspectionWorker(QObject):
    progress = Signal(int, str)
    completed = Signal(object)
    failed = Signal(str)
    finished = Signal()

    def __init__(self, path: Path, forced_header_row: int | None = None, *, recommend_keys: bool = True):
        super().__init__()
        self.path = path
        self.forced_header_row = forced_header_row
        self.recommend_keys = recommend_keys
        self._cancel = threading.Event()
        self.was_cancelled = False

    def cancel(self) -> None:
        self._cancel.set()

    @Slot()
    def run(self) -> None:
        try:
            if self._cancel.is_set():
                raise InterruptedError("사용자가 작업을 취소했습니다.")
            inspection = inspect_base(self.path, self.forced_header_row, recommend_keys=self.recommend_keys)
            inspection.isolated = scanner.is_large(self.path)
            if self._cancel.is_set():
                raise InterruptedError("사용자가 작업을 취소했습니다.")
            self.completed.emit(inspection)
        except InterruptedError as exc:
            self.was_cancelled = True
            self.failed.emit(str(exc))
        except Exception as exc:
            self.failed.emit(str(exc))
        finally:
            self.finished.emit()


def _base_rows(sheet, header, mode):
    columns = [h for h in sheet.headers if h != SOURCE_COLUMN] if mode == "union" else None
    active = sheet.active_rows(columns)
    count = int(active.sum())
    if mode == "union" and SOURCE_COLUMN in sheet.headers:
        active = active | sheet.active_rows([SOURCE_COLUMN])
    last = header + len(active) - int(active.iloc[::-1].argmax()) if active.any() else None
    return columns, count, last


# 원본을 바꿔도 여러 대용량 파일을 동시에 적재하지 않는다.
_base_pool = ThreadPoolExecutor(max_workers=1, thread_name_prefix="base-preview")


def _last_from_tail(sheet, header):
    for stop in range(len(sheet.frame), 0, -256):
        _check_active_validation_cancel()
        mask = active_row_mask(sheet.frame.iloc[max(0, stop - 256):stop])
        if mask.any():
            return header + stop - int(mask.iloc[::-1].argmax())
    return None


class BaseAnalysis:
    """표본 분석 뒤 원본을 미리 읽고, 검증 작업과 동일한 읽기 결과를 공유한다."""
    def __init__(self, path, header, mode, *, isolated=False, stamp=None):
        self.path, self.header, self.mode = path, header, mode
        self.isolated = isolated
        self.stamp = stamp
        self.stopped = threading.Event()
        self.future = _base_pool.submit(self._read)

    def cancel(self):
        self.stopped.set()
        self.future.cancel()

    def _isolated_read(self, stamp):
        # One private result file also works with a windowed PyInstaller executable.
        command = [sys.executable]
        if getattr(sys, "frozen", False):
            command.append("--hapxell-scan")
        else:
            command.append(str(Path(scanner.__file__).resolve()))
        flags = 0
        if os.name == "nt":
            flags = subprocess.CREATE_NO_WINDOW | subprocess.BELOW_NORMAL_PRIORITY_CLASS
        with tempfile.TemporaryDirectory(prefix="hapxell_rows_") as directory:
            result = Path(directory) / "row.json"
            command.extend([str(self.path.resolve()), str(self.header), str(result)])
            _check_active_validation_cancel()
            with subprocess.Popen(command, creationflags=flags, stdin=subprocess.DEVNULL,
                                  stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL) as child:
                try:
                    while child.poll() is None:
                        if self.stopped.wait(.025):
                            _check_active_validation_cancel()
                finally:
                    if child.poll() is None:
                        child.terminate()
                        child.wait()
                if child.returncode:
                    raise ValueError("원본 행 분석 실패")
            digest, last = json.loads(result.read_text(encoding="ascii"))
            stat = self.path.stat()
            if (digest, stat.st_size, stat.st_mtime_ns) != (stamp.digest.hex(), stamp.size, stamp.mtime_ns):
                raise ValueError("분석 중 원본 파일이 변경되었습니다.")
            return stamp, None, last

    def _read(self):
        token = _validation_cancel_event.set(self.stopped)
        try:
            _check_active_validation_cancel()
            stamp = self.stamp or file_stamp(self.path)
            if self.isolated:
                return self._isolated_read(stamp)
            sheet = load_sheet(self.path, self.header)
            _check_active_validation_cancel()
            last = _last_from_tail(sheet, self.header)
            _check_active_validation_cancel()
            if file_stamp(self.path) != stamp:
                raise ValueError("분석 중 원본 파일이 변경되었습니다.")
            return stamp, sheet, last
        finally:
            _validation_cancel_event.reset(token)

    def reuse(self, path, header, stamp, cancel):
        if self.isolated:
            self.cancel()
        if (path, header) != (self.path, self.header):
            return None
        while not self.future.done():
            if cancel.wait(0.05):
                _check_cancel(cancel)
        _check_cancel(cancel)
        if self.stopped.is_set() or self.future.cancelled() or self.future.exception():
            return None
        original, sheet, _ = self.future.result()
        return sheet if stamp == original else None


class ValidationWorker(QObject):
    progress = Signal(int, str)
    completed = Signal(object)
    failed = Signal(str)
    finished = Signal()

    def __init__(
        self,
        mode: str,
        base_path: Path,
        files: list[Path],
        header_row: int,
        key: str | list[str] | tuple[str, ...] | None,
        output_suffix: str = ".xlsx",
        analysis: BaseAnalysis | None = None,
    ):
        super().__init__()
        self.analysis = analysis
        self.mode = mode
        self.base_path = base_path
        self.files = files
        self.header_row = header_row
        self.key = (key,) if isinstance(key, str) else tuple(key or ())
        self.output_suffix = output_suffix.lower()
        self._cancel = threading.Event()
        self.was_cancelled = False

    def cancel(self) -> None:
        self._cancel.set()

    def _check_cancel(self) -> None:
        if self._cancel.is_set():
            raise InterruptedError("사용자가 작업을 취소했습니다.")

    @Slot()
    def run(self) -> None:
        started = time.perf_counter()
        token = _validation_cancel_event.set(self._cancel)
        try:
            result = self._validate(started)
            self.completed.emit(result)
        except InterruptedError as exc:
            self.was_cancelled = True
            self.failed.emit(str(exc))
        except Exception as exc:
            self.failed.emit(f"검증 중 예상하지 못한 오류가 발생했습니다.\n{exc}")
        finally:
            self.finished.emit()

    def _validate(self, started: float) -> ValidationResult:
        token = _validation_cancel_event.set(self._cancel)
        try:
            return self._validate_impl(started)
        finally:
            _validation_cancel_event.reset(token)

    def _validate_impl(self, started: float) -> ValidationResult:
        issues: list[ValidationIssue] = []
        sheets: dict[str, SheetData] = {}
        file_results: dict[str, FileValidation] = {
            str(path.resolve()): FileValidation(path) for path in self.files
        }
        stamps: dict[str, FileStamp] = {}

        self.progress.emit(-1, "원본 파일 읽는 중…")
        self._check_cancel()
        stamps[str(self.base_path.resolve())] = file_stamp(self.base_path)
        base_sheet: SheetData | None = None
        base_ok = True
        try:
            if self.analysis is not None:
                base_sheet = self.analysis.reuse(
                    self.base_path, self.header_row, stamps[str(self.base_path.resolve())], self._cancel
                )
            if base_sheet is None:
                base_sheet = load_sheet(self.base_path, self.header_row, stamp=stamps[str(self.base_path.resolve())])
            self._check_cancel()
            self.progress.emit(-1, "원본 데이터 검증 중…")
            base_merges = _merged_cell_ranges(self.base_path)
            has_source_column = SOURCE_COLUMN in base_sheet.headers
            output_width = len(base_sheet.headers) + (self.mode == "union" and not has_source_column)
            base_last_row = self.header_row
            if self.mode == "left":
                base_last_row += len(base_sheet.frame)
            issues.extend(_merged_cell_issues(
                self.base_path, base_sheet, base_merges,
                self.header_row, base_last_row, output_width,
            ))
            base_errors = self._validate_headers(
                self.base_path.name, base_sheet, self.header_row, row_label="원본"
            )
            issues.extend(base_errors)
            data_columns, base_data_rows, last_data_row = _base_rows(base_sheet, self.header_row, self.mode)
            if self.mode == "union" and has_source_column and base_sheet.headers[-1] != SOURCE_COLUMN:
                source_indices = {i for i, h in enumerate(base_sheet.headers) if h == SOURCE_COLUMN}
                last_index = len(base_sheet.headers) - 1
                src_cells = ", ".join(
                    f"{get_column_letter(i + 1)}{self.header_row}" for i in sorted(source_indices)
                )
                last_cell = f"{get_column_letter(last_index + 1)}{self.header_row}"
                issues.append(ValidationIssue(
                    "오류", self.base_path.name, "출처 열 위치",
                    f"{SOURCE_COLUMN} 열을 마지막 열로 옮기십시오.",
                    f"{SOURCE_COLUMN} 열을 마지막 열로 옮기십시오.",
                    sheet_name=base_sheet.sheet_name,
                    cell_address=src_cells,
                    view_type="header_single",
                    diff_payload=_build_header_single_payload(
                        base_sheet.headers,
                        self.header_row,
                        "원본",
                        source_indices | {last_index},
                        problem_summary=f"현재 위치: {src_cells} → 마지막 열({last_cell})로 이동 필요",
                    ),
                ))
            missing_formula, missing_formula_total = _uncached_formula_summary(self.base_path)
            if missing_formula:
                issues.append(_build_uncached_formula_issue(
                    self.base_path.name,
                    base_sheet.sheet_name,
                    missing_formula,
                    missing_formula_total,
                ))
            base_ok = not any(issue.severity == "오류" and issue.file_name == self.base_path.name for issue in issues)
        except InterruptedError:
            raise
        except Exception as exc:
            base_ok = False
            issues.append(ValidationIssue(
                "오류", self.base_path.name, "원본 파일 읽기", str(exc),
                "파일이 손상되었거나 암호화되었는지 확인한 뒤 다시 시도하십시오.",
                actual_value=str(exc),
                view_type="text",
            ))

        if not base_ok or base_sheet is None:
            return ValidationResult(
                self.mode, self.base_path, self.header_row, self.key, self.files,
                base_sheet, sheets, file_results, issues, stamps,
                time.perf_counter() - started, False, self.output_suffix
            )

        base_norm = base_sheet.normalized_headers
        base_headers = base_sheet.headers
        existing_source_positions: dict[str, list[int]] = {}
        if self.mode == "union" and SOURCE_COLUMN in base_headers:
            active_mask = base_sheet.active_rows(data_columns)
            for pos in base_sheet.frame.index[active_mask]:
                value = base_sheet.frame.at[pos, SOURCE_COLUMN]
                if not is_blank(value):
                    existing_source_positions.setdefault(normalized_text(value), []).append(int(pos))
        missing_keys = [key for key in self.key if key not in base_headers]
        if self.mode == "left" and (not self.key or missing_keys):
            detail = (
                f"원본 파일에 없는 열: {', '.join(missing_keys)}"
                if missing_keys else "기준 항목을 하나 이상 선택해야 합니다."
            )
            key_problem = (
                f"원본에 없는 기준 항목: {', '.join(missing_keys)}"
                if missing_keys else "기준 항목이 선택되지 않았습니다."
            )
            issues.append(ValidationIssue(
                "오류", self.base_path.name, "기준 항목", detail,
                "원본 파일에 존재하는 기준 항목을 하나 이상 선택하십시오.",
                sheet_name=base_sheet.sheet_name,
                expected_value=", ".join(self.key) or "기준 항목 1개 이상",
                actual_value=", ".join(base_headers),
                view_type="header_single",
                diff_payload=_build_header_single_payload(
                    base_headers,
                    self.header_row,
                    "원본",
                    set() if missing_keys else set(range(len(base_headers))),
                    problem_summary=key_problem,
                    extra_missing_labels=missing_keys,
                ),
            ))
            base_ok = False

        if self.mode == "left" and not [h for h in base_headers if h not in self.key]:
            issues.append(ValidationIssue(
                "오류", self.base_path.name, "값 열 없음",
                "전체 열이 기준 항목입니다. 값을 입력할 열을 하나 이상 남기십시오.",
                "전체 열이 기준 항목입니다. 값을 입력할 열을 하나 이상 남기십시오.",
                sheet_name=base_sheet.sheet_name,
                view_type="header_single",
                diff_payload=_build_header_single_payload(
                    base_headers,
                    self.header_row,
                    "원본",
                    set(range(len(base_headers))),
                    problem_summary="전체 열이 기준 항목으로 선택됨 (값 열 0개)",
                ),
            ))
            base_ok = False

        base_key_set: set[tuple[str, ...]] = set()
        numeric_key_columns = _numeric_key_columns(base_sheet.frame, self.key) if self.mode == "left" else frozenset()
        if self.mode == "left" and base_ok:
            raw_keys = [
                _left_key(row, self.key, numeric_key_columns)
                for row in base_sheet.frame.loc[:, list(self.key)].itertuples(index=False, name=None)
            ]
            blank_count = sum(value is None for value in raw_keys)
            valid_keys = [value for value in raw_keys if value is not None]
            duplicates = _duplicate_values(valid_keys)
            if blank_count:
                blank_positions: list[int] = []
                for pos, value in enumerate(raw_keys):
                    if value is None:
                        blank_positions.append(pos)
                        if len(blank_positions) >= _MAX_ISSUE_PREVIEW_ROWS:
                            break
                issues.append(ValidationIssue(
                    "오류", self.base_path.name, "빈 식별값",
                    f"원본 파일에 빈 식별값이 {blank_count:,}건 있습니다.",
                    "모든 원본 데이터 행의 기준 항목 값을 입력하십시오.",
                    sheet_name=base_sheet.sheet_name,
                    cell_address=f"{self.header_row + 1}행 이후 기준 항목",
                    expected_value="모든 기준 항목 값 입력",
                    actual_value=f"빈 식별값 {blank_count:,}건",
                    view_type="row_preview",
                    diff_payload=_build_row_preview_payload(
                        base_sheet.frame,
                        base_sheet,
                        self.header_row,
                        blank_positions,
                        self.key,
                        total_count=blank_count,
                        row_label_header="원본 행",
                        highlight_key_mode="blank",
                    ),
                ))
            if duplicates:
                duplicate_text = "; ".join(
                    display_composite_key(self.key, value)
                    for value in sorted(duplicates)[:10]
                )
                dup_positions_by_key: dict[tuple[str, ...], list[int]] = {}
                dup_row_count = 0
                for pos, value in enumerate(raw_keys):
                    if value in duplicates:
                        dup_row_count += 1
                        bucket = dup_positions_by_key.setdefault(value, [])
                        if len(bucket) < _MAX_ISSUE_PREVIEW_ROWS:
                            bucket.append(pos)
                dup_preview_positions: list[int] = []
                for key_val in sorted(dup_positions_by_key):
                    for pos in dup_positions_by_key[key_val]:
                        dup_preview_positions.append(pos)
                        if len(dup_preview_positions) >= _MAX_ISSUE_PREVIEW_ROWS:
                            break
                    if len(dup_preview_positions) >= _MAX_ISSUE_PREVIEW_ROWS:
                        break
                dup_payload = _build_row_preview_payload(
                    base_sheet.frame,
                    base_sheet,
                    self.header_row,
                    dup_preview_positions,
                    self.key,
                    total_count=dup_row_count,
                    row_label_header="원본 행",
                    highlight_key_mode="all",
                )
                dup_payload["unit"] = "행"
                dup_payload["problem_summary"] = f"중복 기준값 {len(duplicates):,}개"
                issues.append(ValidationIssue(
                    "오류", self.base_path.name, "중복 식별값",
                    f"중복값 {len(duplicates):,}개: {duplicate_text}",
                    "원본 파일의 기준 항목 값 조합이 고유하도록 수정하십시오.",
                    sheet_name=base_sheet.sheet_name,
                    cell_address=f"{self.header_row + 1}행 이후 기준 항목",
                    expected_value="고유한 식별값",
                    actual_value=duplicate_text,
                    view_type="row_preview",
                    diff_payload=dup_payload,
                ))
            base_key_set = set(valid_keys)
            base_ok = not any(issue.severity == "오류" and issue.file_name == self.base_path.name for issue in issues)

        written_sources: dict[tuple[str, ...], list[Path]] = {}
        total_steps = max(len(self.files), 1)

        def _preload_file(
            target_path: Path,
        ) -> tuple[FileStamp, SheetData, tuple[str, ...], dict[tuple[int, int], str]]:
            token = _validation_cancel_event.set(self._cancel)
            try:
                self._check_cancel()
                st = file_stamp(target_path)
                self._check_cancel()
                sh = load_sheet(
                    target_path,
                    self.header_row,
                    base_headers,
                    sparse_data_rows=True,
                    stamp=st,
                )
                self._check_cancel()
                merged: tuple[str, ...] = ()
                special: dict[tuple[int, int], str] = {}
                if target_path.suffix.lower() in {".xlsx", ".xlsm"}:
                    merged = _merged_cell_ranges(target_path)
                    if self.mode == "union":
                        special = _special_cell_format_categories(target_path, st)
                return st, sh, merged, special
            finally:
                _validation_cancel_event.reset(token)

        base_key = str(self.base_path.resolve())
        preload_targets = [
            p for p in self.files
            if str(p.resolve()) != base_key and p.suffix.lower() != ".xls"
        ]
        preloaded: dict[
            str,
            tuple[
                FileStamp | None,
                SheetData | None,
                tuple[str, ...] | None,
                dict[tuple[int, int], str] | None,
                Exception | None,
            ],
        ] = {}
        base_special_future = None
        self._check_cancel()
        if preload_targets or (self.mode == "union" and self.base_path.suffix.lower() in {".xlsx", ".xlsm"}):
            if len(preload_targets) > 1:
                self.progress.emit(-1, f"제출 파일 {len(preload_targets)}개 병렬 읽기 및 스캔 중…")
            self._check_cancel()
            pool = ThreadPoolExecutor(max_workers=min(4, max(1, len(preload_targets) + (1 if self.mode == "union" else 0))))
            try:
                if self.mode == "union":
                    def _load_base_special():
                        token = _validation_cancel_event.set(self._cancel)
                        try:
                            return _special_cell_format_categories(self.base_path, stamps[base_key])
                        finally:
                            _validation_cancel_event.reset(token)
                    base_special_future = pool.submit(_load_base_special)
                future_map = {}
                for path in preload_targets:
                    self._check_cancel()
                    future_map[str(path.resolve())] = pool.submit(_preload_file, path)
                for kp, fut in future_map.items():
                    self._check_cancel()
                    try:
                        st, sh, merged, special = fut.result()
                        preloaded[kp] = (st, sh, merged, special, None)
                    except InterruptedError:
                        raise
                    except Exception as exc:
                        preloaded[kp] = (None, None, None, None, exc)
                base_special = base_special_future.result() if base_special_future is not None else {}
            except Exception:
                pool.shutdown(wait=False, cancel_futures=True)
                raise
            else:
                pool.shutdown(wait=True)
        else:
            base_special = (
                _special_cell_format_categories(self.base_path, stamps[base_key])
                if self.mode == "union" else {}
            )
        base_format_samples = (
            _prepare_union_base_format_samples(base_sheet, self.header_row, base_special)
            if self.mode == "union" and base_ok else None
        )
        base_index: dict[tuple[str, ...], int] | None = None
        for index, path in enumerate(self.files, start=1):
            self._check_cancel()
            percent = int((index - 1) / total_steps * 100)
            self.progress.emit(percent or -1, f"제출 파일 검증 중 ({index}/{total_steps})")
            key_path = str(path.resolve())
            result = file_results[key_path]
            try:
                if key_path in preloaded:
                    st, sh, merged_ranges, submitted_special, load_exc = preloaded[key_path]
                    if load_exc is not None:
                        raise load_exc
                    assert st is not None and sh is not None
                    stamps[key_path] = st
                    sheet = sh
                else:
                    sub_stamp = file_stamp(path)
                    stamps[key_path] = sub_stamp
                    sheet = load_sheet(
                        path,
                        self.header_row,
                        base_headers,
                        sparse_data_rows=True,
                        stamp=sub_stamp,
                    )
                    merged_ranges = _merged_cell_ranges(path)
                    submitted_special = None
                sheets[key_path] = sheet
                result.row_count = int(sheet.active_rows().sum())
                result.issues.extend(_merged_cell_issues(
                    path,
                    sheet,
                    merged_ranges if merged_ranges is not None else _merged_cell_ranges(path),
                    self.header_row,
                    sheet.source_max_row,
                    max(len(sheet.headers), len(base_headers)),
                ))
                result.issues.extend(self._compare_structure(path.name, base_sheet, sheet))
                if self.mode == "union" and not result.has_error:
                    result.issues.extend(_union_numeric_format_issues(
                        path.name,
                        base_sheet,
                        sheet,
                        base_path=self.base_path,
                        submitted_path=path,
                        header_row=self.header_row,
                        base_special=base_special,
                        submitted_stamp=stamps[key_path],
                        base_format_samples=base_format_samples,
                        submitted_special=submitted_special,
                    ))
                matched_source_positions = existing_source_positions.get(normalized_text(path.name), [])
                if self.mode == "union" and matched_source_positions:
                    source_col_letter = get_column_letter(base_headers.index(SOURCE_COLUMN) + 1)
                    preview_positions = matched_source_positions[:_MAX_ISSUE_PREVIEW_ROWS]
                    distinct_sources = list(dict.fromkeys(
                        _format_preview_value(base_sheet.frame.at[pos, SOURCE_COLUMN])
                        for pos in matched_source_positions
                    ))
                    result.issues.append(ValidationIssue(
                        "경고",
                        path.name,
                        "이미 병합한 파일",
                        f"원본의 {SOURCE_COLUMN}({source_col_letter}{self.header_row}) 열에 이 파일명이 이미 {len(matched_source_positions):,}행 있습니다.",
                        sheet_name=base_sheet.sheet_name,
                        cell_address=f"{source_col_letter}{self.header_row}",
                        actual_value=", ".join(distinct_sources[:5]),
                        view_type="row_preview",
                        diff_payload=_build_already_merged_payload(
                            base_sheet.frame,
                            base_sheet,
                            self.header_row,
                            preview_positions,
                            source_col_letter,
                            path.name,
                            total_count=len(matched_source_positions),
                        ),
                    ))
                missing_formula, missing_formula_total = _uncached_formula_summary(path)
                if missing_formula:
                    result.issues.append(_build_uncached_formula_issue(
                        path.name,
                        sheet.sheet_name,
                        missing_formula,
                        missing_formula_total,
                    ))

                if self.mode == "left" and not result.has_error:
                    if base_index is None:
                        base_key_cols = [base_sheet.frame[k].tolist() for k in self.key]
                        base_index = {}
                        for idx, key_parts in zip(base_sheet.frame.index, zip(*base_key_cols)):
                            norm_parts = _left_key(key_parts, self.key, numeric_key_columns)
                            if norm_parts is not None:
                                base_index[norm_parts] = idx
                    self._validate_left_file(
                        path, sheet, base_sheet, base_headers, base_key_set,
                        result, written_sources, base_index=base_index,
                        numeric_key_columns=numeric_key_columns,
                    )
            except InterruptedError:
                raise
            except Exception as exc:
                result.issues.append(ValidationIssue(
                    "오류", path.name, "파일 읽기", str(exc),
                    "파일이 손상되었거나 암호화되었는지 확인한 뒤 다시 시도하십시오.",
                    actual_value=str(exc),
                    view_type="text",
                ))

            issues.extend(result.issues)
            if result.has_error:
                result.status = f"오류 {sum(i.severity == '오류' for i in result.issues)}건"
            elif result.has_warning:
                result.status = f"정상(경고 {sum(i.severity == '경고' for i in result.issues)}건)"
            else:
                result.status = "정상"

        self.progress.emit(-1, "검증 결과 확인 중…")
        if self.mode == "left":
            conflicts = {key: paths for key, paths in written_sources.items() if len(paths) > 1}
            if conflicts:
                adjacency: dict[Path, set[Path]] = {}
                for paths in conflicts.values():
                    unique_paths = list(dict.fromkeys(paths))
                    for path in unique_paths:
                        adjacency.setdefault(path, set()).update(
                            other for other in unique_paths if other != path
                        )

                remaining = set(adjacency)
                while remaining:
                    start = min(remaining, key=lambda path: path.name.casefold())
                    component: set[Path] = set()
                    pending = [start]
                    while pending:
                        path = pending.pop()
                        if path in component:
                            continue
                        component.add(path)
                        pending.extend(adjacency.get(path, ()))
                    remaining.difference_update(component)

                    component_conflicts = {
                        key_value: [path for path in paths if path in component]
                        for key_value, paths in conflicts.items()
                        if len([path for path in paths if path in component]) > 1
                    }
                    conflict_counts = {
                        path: sum(
                            path in paths for paths in component_conflicts.values()
                        )
                        for path in component
                    }
                    primary = min(
                        component,
                        key=lambda path: (
                            -conflict_counts[path],
                            -len(adjacency.get(path, ())),
                            path.name.casefold(),
                        ),
                    )
                    all_keys = sorted(component_conflicts)
                    key_label = " + ".join(self.key)

                    def display_key(key_value: tuple[str, ...]) -> str:
                        if len(self.key) == 1:
                            return key_value[0]
                        return display_composite_key(self.key, key_value)

                    def display_key_list(key_values: list[tuple[str, ...]]) -> str:
                        shown = ", ".join(display_key(value) for value in key_values[:10])
                        if len(key_values) > 10:
                            shown += f" 외 {len(key_values) - 10:,}건"
                        return shown

                    duplicate_files = sorted(
                        (path.name for path in component), key=str.casefold
                    )
                    detail_lines = [
                        f"중복된 값 : {display_key_list(all_keys)}",
                        "",
                        f"중복된 파일 : {', '.join(duplicate_files)}",
                    ]

                    issue = ValidationIssue(
                        "오류",
                        primary.name,
                        f"제출 파일 간 기준 항목 중복({key_label})",
                        "\n".join(detail_lines),
                        f"중복된 파일들을 서로 확인하여 {key_label}로 중복된 값이 없도록 "
                        "정리한 후 파일검증을 다시 실행하십시오.",
                        view_type="cross_file_conflict",
                        diff_payload=_build_cross_file_conflict_payload(
                            all_keys,
                            component_conflicts,
                            sheets,
                            self.header_row,
                            self.key,
                            base_headers,
                            numeric_key_columns,
                        ),
                    )
                    issues.append(issue)
                    for path in component:
                        result = file_results[str(path.resolve())]
                        result.issues.append(issue)
                        result.status = (
                            f"오류 {sum(i.severity == '오류' for i in result.issues)}건"
                        )

        rows = (base_data_rows + sum(item.row_count for item in file_results.values()
                                     if not item.has_error and isinstance(item.row_count, int))
                if self.mode == "union" else len(base_sheet.frame))
        if self.mode == "union" and rows == 0 and base_ok and not any(f.has_error for f in file_results.values()):
            base_ok = False
            issues.append(ValidationIssue(
                "오류", self.base_path.name, "데이터 없음",
                "병합할 데이터가 없습니다. 헤더 행을 확인하십시오.",
                view_type="text",
            ))
        if self.mode == "union" and base_merges:
            output_last_row = self.header_row + rows
            if output_last_row > self.header_row:
                merge_issues = list(_merged_cell_issues(
                    self.base_path, base_sheet, base_merges,
                    self.header_row + 1, output_last_row, output_width,
                ))
                issues.extend(merge_issues)
                base_ok = not merge_issues

        if any(file_stamp(Path(path)) != stamp for path, stamp in stamps.items()):
            raise ValueError("검증 중 파일이 변경되었습니다. 다시 검증하십시오.")
        self.progress.emit(100, "검증 완료")
        return ValidationResult(
            self.mode, self.base_path, self.header_row, self.key, self.files,
            base_sheet, sheets, file_results, issues, stamps,
            time.perf_counter() - started, base_ok, self.output_suffix, rows, output_width, last_data_row
        )

    @staticmethod
    def _validate_headers(
        file_name: str,
        sheet: SheetData,
        header_row: int,
        *,
        row_label: str = "제출",
        reference_headers: list[str] | None = None,
    ) -> list[ValidationIssue]:
        issues: list[ValidationIssue] = []
        duplicates = _duplicate_values([value for value in sheet.normalized_headers if value])
        blank_cells = sorted(set(sheet.blank_data_header_cells) | {
            f"{get_column_letter(i + 1)}{header_row}"
            for i, header in enumerate(sheet.normalized_headers) if not header
        }, key=coordinate_to_tuple)
        if blank_cells:
            blank_indices = {coordinate_to_tuple(cell)[1] - 1 for cell in blank_cells}
            if reference_headers is not None:
                has_inside = any(idx < len(reference_headers) for idx in blank_indices)
                has_outside = any(idx >= len(reference_headers) for idx in blank_indices)
                if has_inside and has_outside:
                    blank_action = (
                        "원본 열 위치에는 헤더 이름을 입력하고, "
                        "원본에 없는 오른쪽 열의 데이터는 제거하십시오."
                    )
                elif has_inside:
                    blank_action = "원본과 동일한 헤더 이름을 입력하십시오."
                else:
                    blank_action = "원본에 없는 열에 입력된 데이터를 제거하십시오."
            else:
                blank_action = "해당 열에 헤더 이름을 입력하거나 데이터를 제거하십시오."
            issues.append(ValidationIssue(
                "오류", file_name, "빈 헤더",
                "처리 범위에 이름이 없는 헤더가 있습니다: "
                + ", ".join(blank_cells),
                blank_action,
                sheet_name=sheet.sheet_name,
                cell_address=", ".join(blank_cells),
                expected_value="비어 있지 않은 헤더 이름",
                actual_value="빈 값",
                view_type="header_single",
                diff_payload=_build_header_single_payload(
                    sheet.headers,
                    header_row,
                    row_label,
                    blank_indices,
                    blank_indices=blank_indices,
                    problem_summary=f"빈 헤더 셀: {_summarize_positions(blank_cells)}",
                    reference_headers=reference_headers,
                ),
            ))
        if duplicates:
            duplicate_indices = {
                index for index, value in enumerate(sheet.normalized_headers)
                if value in duplicates
            }
            duplicate_cells = [
                f"{get_column_letter(index + 1)}"
                for index in sorted(duplicate_indices)
            ]
            dup_summary_items = [
                f"{get_column_letter(index + 1)}{header_row}({sheet.headers[index]})"
                for index in sorted(duplicate_indices)
            ]
            issues.append(ValidationIssue(
                "오류", file_name, "중복 헤더", ", ".join(sorted(duplicates)),
                "중복되지 않도록 헤더 이름을 수정하십시오.",
                sheet_name=sheet.sheet_name,
                cell_address=", ".join(
                    f"{column}{header_row}" for column in duplicate_cells
                ),
                expected_value="고유한 헤더 이름",
                actual_value=", ".join(sorted(duplicates)),
                view_type="header_single",
                diff_payload=_build_header_single_payload(
                    sheet.headers,
                    header_row,
                    row_label,
                    duplicate_indices,
                    problem_summary=f"중복 열: {_summarize_positions(dup_summary_items)}",
                    reference_headers=reference_headers,
                ),
            ))
        return issues

    def _compare_structure(self, file_name: str, base: SheetData, submitted: SheetData) -> list[ValidationIssue]:
        if self.mode == "union" and SOURCE_COLUMN in base.headers:
            expected_pairs = [
                (index + 1, header) for index, header in enumerate(base.headers)
                if header != SOURCE_COLUMN
            ]
        else:
            expected_pairs = [(index + 1, header) for index, header in enumerate(base.headers)]
        expected_col_indices = [col_idx for col_idx, _ in expected_pairs]
        expected_headers = [header for _, header in expected_pairs]
        expected_normalized = [normalized_text(header) for header in expected_headers]
        issues = self._validate_headers(
            file_name,
            submitted,
            self.header_row,
            row_label="제출",
            reference_headers=expected_headers,
        )
        if not issues and submitted.normalized_headers != expected_normalized:
            base_set = set(expected_normalized)
            submitted_set = set(submitted.normalized_headers)
            missing = [expected_headers[index] for index, value in enumerate(expected_normalized) if value not in submitted_set]
            extra = [
                submitted.headers[index]
                for index, value in enumerate(submitted.normalized_headers)
                if value and value not in base_set
            ]
            if missing:
                issues.append(ValidationIssue(
                    "오류",
                    file_name,
                    "열 누락",
                    f"검사한 헤더 행: {self.header_row}행 | 누락된 열: {', '.join(missing)}",
                    "원본 파일과 동일한 열을 추가하십시오.",
                    sheet_name=submitted.sheet_name,
                    cell_address=f"{self.header_row}행",
                    expected_value=", ".join(expected_headers),
                    actual_value=", ".join(submitted.headers),
                    view_type="header_align",
                    diff_payload=_build_header_align_payload(
                        expected_headers,
                        expected_col_indices,
                        submitted.headers,
                        self.header_row,
                        highlight_missing=True,
                    ),
                ))
            if extra:
                extra_cells = [
                    f"{get_column_letter(index + 1)}{self.header_row}={submitted.headers[index]}"
                    for index, value in enumerate(submitted.normalized_headers)
                    if value and value not in base_set
                ]
                issues.append(ValidationIssue(
                    "오류",
                    file_name,
                    "추가 열",
                    f"원본 파일에 없는 열: {', '.join(extra_cells)}",
                    "원본 파일에 없는 열을 제거하십시오.",
                    sheet_name=submitted.sheet_name,
                    cell_address=", ".join(
                        cell.split("=", 1)[0] for cell in extra_cells
                    ),
                    expected_value=", ".join(expected_headers),
                    actual_value=", ".join(submitted.headers),
                    view_type="header_align",
                    diff_payload=_build_header_align_payload(
                        expected_headers,
                        expected_col_indices,
                        submitted.headers,
                        self.header_row,
                        highlight_extra=True,
                    ),
                ))
            if not missing and not extra and not issues and not _duplicate_values(expected_normalized):
                issues.append(ValidationIssue(
                    "오류", file_name, "열 순서 불일치",
                    f"기준: {', '.join(expected_headers)} / 제출: {', '.join(submitted.headers)}",
                    "원본 파일과 동일한 열 순서로 수정하십시오.",
                    sheet_name=submitted.sheet_name,
                    cell_address=f"{self.header_row}행",
                    expected_value=", ".join(expected_headers),
                    actual_value=", ".join(submitted.headers),
                    view_type="header_pos",
                    diff_payload=_build_header_pos_payload(
                        expected_headers,
                        submitted.headers,
                        self.header_row,
                    ),
                ))
        if _comparable_title_rows(submitted.title_rows) != _comparable_title_rows(base.title_rows):
            title_end_row = self.header_row - 1
            title_range = "없음" if title_end_row < 1 else (
                "1행" if title_end_row == 1 else f"1~{title_end_row}행"
            )
            issues.append(ValidationIssue(
                "경고",
                file_name,
                "제목 영역 차이",
                f"원본 파일과 제출 파일의 제목 영역({title_range}) 셀 내용이 다릅니다.",
                "병합 시 원본 제목이 유지됩니다. 원본 및 제출 파일의 제목 내용을 확인하십시오.",
                sheet_name=submitted.sheet_name,
                cell_address=title_range,
                expected_value=str(_comparable_title_rows(base.title_rows)),
                actual_value=str(_comparable_title_rows(submitted.title_rows)),
                view_type="title_diff",
                diff_payload=_build_title_diff_payload(
                    base.title_rows,
                    submitted.title_rows,
                ),
            ))
        return issues

    def _validate_left_file(
        self,
        path: Path,
        sheet: SheetData,
        base_sheet: SheetData,
        base_headers: list[str],
        base_key_set: set[tuple[str, ...]],
        result: FileValidation,
        written_sources: dict[tuple[str, ...], list[Path]],
        base_index: dict[tuple[str, ...], int] | None = None,
        numeric_key_columns: frozenset[str] = frozenset(),
    ) -> None:
        missing_keys = [key for key in self.key if key not in sheet.frame.columns]
        if missing_keys:
            result.issues.append(ValidationIssue(
                "오류", path.name, "기준 항목",
                f"기준 항목 열이 없습니다: {', '.join(missing_keys)}",
                "선택한 기준 항목 열을 제출 파일에 추가하십시오.",
                sheet_name=sheet.sheet_name,
                cell_address=f"{self.header_row}행",
                expected_value=", ".join(self.key),
                actual_value=", ".join(sheet.headers),
                view_type="header_align",
                diff_payload=_build_header_align_payload(
                    base_headers,
                    list(range(1, len(base_headers) + 1)),
                    sheet.headers,
                    self.header_row,
                    highlight_keys=set(missing_keys),
                ),
            ))
            return
        value_columns = [column for column in base_headers if column not in self.key]
        active = sheet.frame.loc[sheet.active_rows(value_columns)]
        active_indices = active.index.tolist()
        active_key_cols = [active[k].tolist() for k in self.key]
        active_key_rows = list(zip(*active_key_cols))
        active_keys: list[tuple[str, ...] | None] = []
        for key_parts in active_key_rows:
            active_keys.append(_left_key(key_parts, self.key, numeric_key_columns))
        blank_count = sum(value is None for value in active_keys)
        valid_keys = [value for value in active_keys if value is not None]
        duplicates = _duplicate_values(valid_keys)
        unknown = sorted({value for value in valid_keys if value not in base_key_set})
        if base_index is None:
            base_key_cols = [base_sheet.frame[k].tolist() for k in self.key]
            base_index = {}
            for idx, key_parts in zip(base_sheet.frame.index, zip(*base_key_cols)):
                norm_parts = _left_key(key_parts, self.key, numeric_key_columns)
                if norm_parts is not None:
                    base_index[norm_parts] = idx
        format_difference_count = 0
        format_samples: list[str] = []
        format_preview_rows: list[list[str]] = []
        for row_idx, key_parts, key_value in zip(active_indices, active_key_rows, active_keys):
            if key_value is None or key_value not in base_index:
                continue
            base_row = base_index[key_value]
            for key, submitted_value in zip(self.key, key_parts):
                if key not in numeric_key_columns:
                    continue
                base_value = base_sheet.frame.at[base_row, key]
                if normalized_key(base_value) != normalized_key(submitted_value):
                    format_difference_count += 1
                    if len(format_samples) < _MAX_ISSUE_PREVIEW_ROWS:
                        format_samples.append(f"{key}: 원본 {base_value} / 제출 {submitted_value}")
                        excel_row = _excel_row_number(sheet, int(row_idx), self.header_row)
                        format_preview_rows.append([
                            f"{excel_row:,}행",
                            key,
                            _format_preview_value(base_value),
                            _format_preview_value(submitted_value),
                        ])
        changed_count = 0
        changed_samples: list[str] = []
        changed_preview_rows: list[list[str]] = []
        active_val_cols = [active[col].tolist() for col in value_columns]
        base_val_cols = {col: base_sheet.frame[col].to_dict() for col in value_columns}
        for key_value, row_vals in zip(active_keys, zip(*active_val_cols)):
            if key_value is None:
                continue
            target_index = base_index.get(key_value)
            if target_index is None:
                continue
            for column, submitted_value in zip(value_columns, row_vals):
                base_value = base_val_cols[column][target_index]
                if is_blank(submitted_value) or is_blank(base_value):
                    continue
                if not _same_cell_value(submitted_value, base_value):
                    changed_count += 1
                    if len(changed_samples) < _MAX_ISSUE_PREVIEW_ROWS:
                        changed_samples.append(
                            f"{display_composite_key(self.key, key_value)}/{column}: "
                            f"{base_value} -> {submitted_value}"
                        )
                        key_text = (
                            key_value[0] if len(self.key) == 1
                            else display_composite_key(self.key, key_value)
                        )
                        changed_preview_rows.append([
                            key_text,
                            column,
                            _format_preview_value(base_value),
                            _format_preview_value(submitted_value),
                        ])
        if blank_count:
            blank_positions = [
                int(pos) for pos, value in zip(active_indices, active_keys) if value is None
            ][:_MAX_ISSUE_PREVIEW_ROWS]
            result.issues.append(ValidationIssue(
                "오류", path.name, "작성 행의 빈 식별값", f"{blank_count:,}건",
                "작성한 행의 모든 기준 항목 값을 입력하십시오.",
                sheet_name=sheet.sheet_name,
                cell_address=f"{self.header_row + 1}행 이후 기준 항목",
                expected_value="모든 기준 항목 값 입력",
                actual_value=f"빈 식별값 {blank_count:,}건",
                view_type="row_preview",
                diff_payload=_build_row_preview_payload(
                    sheet.frame,
                    sheet,
                    self.header_row,
                    blank_positions,
                    self.key,
                    total_count=blank_count,
                    row_label_header="제출 행",
                    highlight_key_mode="blank",
                ),
            ))
        if duplicates:
            dup_positions_by_key: dict[tuple[str, ...], list[int]] = {}
            dup_row_count = 0
            for pos, value in zip(active_indices, active_keys):
                if value in duplicates:
                    dup_row_count += 1
                    bucket = dup_positions_by_key.setdefault(value, [])
                    if len(bucket) < _MAX_ISSUE_PREVIEW_ROWS:
                        bucket.append(int(pos))
            dup_preview_positions: list[int] = []
            for key_val in sorted(dup_positions_by_key):
                for pos in dup_positions_by_key[key_val]:
                    dup_preview_positions.append(pos)
                    if len(dup_preview_positions) >= _MAX_ISSUE_PREVIEW_ROWS:
                        break
                if len(dup_preview_positions) >= _MAX_ISSUE_PREVIEW_ROWS:
                    break
            dup_payload = _build_row_preview_payload(
                sheet.frame,
                sheet,
                self.header_row,
                dup_preview_positions,
                self.key,
                total_count=dup_row_count,
                row_label_header="제출 행",
                highlight_key_mode="all",
            )
            dup_payload["unit"] = "행"
            dup_payload["problem_summary"] = f"중복 기준값 {len(duplicates):,}개"
            result.issues.append(ValidationIssue(
                "오류", path.name, "파일 내부 중복 작성",
                "; ".join(
                    display_composite_key(self.key, value)
                    for value in sorted(duplicates)[:10]
                ),
                "한 파일에서 동일한 기준 항목 조합을 한 번만 작성하십시오.",
                sheet_name=sheet.sheet_name,
                cell_address=f"{self.header_row + 1}행 이후 기준 항목",
                expected_value="고유한 작성 식별값",
                actual_value="; ".join(
                    display_composite_key(self.key, value)
                    for value in sorted(duplicates)[:10]
                ),
                view_type="row_preview",
                diff_payload=dup_payload,
            ))
        if unknown:
            unknown_set = set(unknown)
            unknown_positions: list[int] = []
            unknown_row_count = 0
            for pos, value in zip(active_indices, active_keys):
                if value in unknown_set:
                    unknown_row_count += 1
                    if len(unknown_positions) < _MAX_ISSUE_PREVIEW_ROWS:
                        unknown_positions.append(int(pos))
            unknown_values = [
                value[0] if len(self.key) == 1
                else display_composite_key(self.key, value)
                for value in unknown[:10]
            ]
            unknown_text = ", ".join(unknown_values)
            if len(unknown) > 10:
                unknown_text += f" 외 {len(unknown) - 10:,}건"
            key_label = " + ".join(self.key)
            unknown_payload = _build_row_preview_payload(
                sheet.frame,
                sheet,
                self.header_row,
                unknown_positions,
                self.key,
                total_count=unknown_row_count,
                row_label_header="제출 행",
                highlight_key_mode="all",
                status_col_header="원본 존재 여부",
                status_value="없음",
            )
            if unknown_row_count != len(unknown):
                unknown_payload["problem_summary"] = f"고유 미존재 기준값 {len(unknown):,}개"
            result.issues.append(ValidationIssue(
                "오류", path.name, f"원본파일에 없는 기준항목({key_label}) 값 존재",
                f"미존재 기준항목 값 : {unknown_text}\n\n해당 파일 : {path.name}",
                "해당 파일을 확인해서 원본파일에 없는 기준항목 값은 제거한 후 "
                "파일검증을 다시 실행하십시오.",
                sheet_name=sheet.sheet_name,
                cell_address=f"{self.header_row + 1}행 이후 기준 항목",
                expected_value="원본 파일에 존재하는 식별값",
                actual_value="; ".join(
                    display_composite_key(self.key, value) for value in unknown[:10]
                ),
                view_type="row_preview",
                diff_payload=unknown_payload,
            ))
        if format_difference_count:
            result.issues.append(ValidationIssue(
                "경고", path.name, "기준항목 표기 차이",
                f"{format_difference_count:,}셀: {'; '.join(format_samples)}",
                "숫자값이 같아 같은 행으로 매칭했습니다. 기준항목의 표기를 확인하십시오.",
                sheet_name=sheet.sheet_name,
                cell_address=f"{self.header_row + 1}행 이후 기준 항목",
                view_type="value_diff",
                diff_payload={
                    "columns": ["제출 행", "기준 항목 열", "원본 표기", "제출 표기"],
                    "rows": format_preview_rows,
                    "highlights": [(r_idx, 3, "warning") for r_idx in range(len(format_preview_rows))],
                    "total_count": format_difference_count,
                    "shown_count": len(format_preview_rows),
                    "unit": "셀",
                },
            ))
        if changed_count:
            key_label = " + ".join(self.key)
            result.issues.append(ValidationIssue(
                "경고", path.name, "기준값 변경",
                f"{changed_count:,}셀: {'; '.join(changed_samples)}",
                "제출값으로 덮어쓰며 변경 전·후 값을 확인하십시오.",
                sheet_name=sheet.sheet_name,
                cell_address=f"{self.header_row + 1}행 이후 변경 셀",
                expected_value="원본 파일의 기존 값",
                actual_value="; ".join(changed_samples),
                view_type="value_diff",
                diff_payload={
                    "columns": [f"기준 항목 ({key_label})", "열", "원본 기존 값", "제출 덮어쓸 값"],
                    "rows": changed_preview_rows,
                    "highlights": [(r_idx, 3, "warning") for r_idx in range(len(changed_preview_rows))],
                    "total_count": changed_count,
                    "shown_count": len(changed_preview_rows),
                    "unit": "셀",
                },
            ))
        if result.has_error:
            return
        for key_value in valid_keys:
            if key_value in base_key_set:
                written_sources.setdefault(key_value, []).append(path)


def _copy_cell_style(source, destination) -> None:
    if source.has_style:
        destination._style = copy(source._style)
    else:
        # Preserve the previous reset behavior when the source has no style.
        if source.number_format:
            destination.number_format = source.number_format
        destination.alignment = copy(source.alignment)
        destination.protection = copy(source.protection)


def _prepare_template(base_path: Path):
    context = xlsx_compatible_path(base_path)
    template_path = context.__enter__()
    try:
        # 첫 시트 데이터만 값으로 교체하고 다른 시트 수식은 보존한다.
        workbook = load_workbook(template_path, data_only=False, keep_vba=False)
        return workbook, context
    except Exception:
        context.__exit__(*__import__("sys").exc_info())
        raise


def _clear_data_values(sheet, start_row: int, max_column: int) -> None:
    for (row_index, column_index), cell in list(sheet._cells.items()):
        if (
            row_index >= start_row
            and column_index <= max_column
            and not isinstance(cell, MergedCell)
        ):
            cell.value = None


def _bounded_number_formats(
    path: Path,
    scan: WorksheetScan,
    header_row: int,
    unresolved: list[int],
) -> dict[int, str]:
    """데이터 구간과 서식만 있는 뒷부분의 첫 후보로 열의 표시 형식을 찾는다."""
    filled: dict[int, str] = {}
    blanks: dict[int, str] = {}
    workbook = load_workbook(path, data_only=False, read_only=True, keep_links=False)
    try:
        sheet = workbook.worksheets[0]
        first_column = unresolved[0] + 1
        last_column = unresolved[-1] + 1
        rows = sheet.iter_rows(
            min_row=header_row + 1, max_row=scan.max_row,
            min_col=first_column, max_col=last_column,
        )
        try:
            for row in rows:
                for index in unresolved:
                    cell = row[index + 1 - first_column]
                    if index in filled or cell.number_format in (None, "", "General"):
                        continue
                    if is_blank(cell.value):
                        blanks.setdefault(index, cell.number_format)
                    else:
                        filled[index] = cell.number_format
                if len(filled) == len(unresolved):
                    break
        finally:
            rows.close()

        pending = set(unresolved).difference(filled, blanks)
        for (_, style_id), coordinate in scan.trailing_styles.items():
            row_index, column_index = coordinate_to_tuple(coordinate)
            index = column_index - 1
            if index in pending:
                cell = ReadOnlyCell(sheet, row_index, column_index, None, style_id=int(style_id))
                if cell.number_format not in (None, "", "General"):
                    blanks[index] = cell.number_format
                    pending.remove(index)
            if not pending:
                break
        return blanks | filled
    finally:
        workbook.close()


def _source_column_number_formats(
    source_paths: list[Path] | None,
    header_row: int,
    column_count: int,
) -> list[str | None]:
    """제출 파일에서 열별로 실제 데이터에 사용된 명시적 표시 형식을 찾는다."""
    formats: list[str | None] = [None] * column_count
    if not source_paths or column_count <= 0:
        return formats

    for path in source_paths:
        unresolved = [index for index, value in enumerate(formats) if value is None]
        if not unresolved:
            break
        if path.suffix.lower() == ".csv":
            continue
        if path.suffix.lower() in {".xlsx", ".xlsm"}:
            scan = _scan_first_worksheet(path)
            if (
                scan.has_large_xml_with_small_data_range
                and scan.max_row >= header_row
                and all(range_boundaries(ref)[3] <= header_row for ref in scan.merged_ranges)
            ):
                for index, number_format in _bounded_number_formats(
                    path, scan, header_row, unresolved
                ).items():
                    formats[index] = number_format
                continue
        with xlsx_compatible_path(path) as readable:
            source_book = load_workbook(
                readable, data_only=False, read_only=False, keep_links=False
            )
            try:
                source_sheet = source_book.worksheets[0]
                data_start = header_row + 1
                cells_by_column: dict[int, list[object]] = {}
                for (row_index, column_index), cell in source_sheet._cells.items():
                    if row_index >= data_start and column_index <= column_count:
                        cells_by_column.setdefault(column_index, []).append(cell)
                for column_offset in unresolved:
                    column_index = column_offset + 1
                    formatted_blank: str | None = None
                    cells = sorted(
                        cells_by_column.get(column_index, []),
                        key=lambda cell: cell.row,
                    )
                    for cell in cells:
                        number_format = cell.number_format
                        if not number_format or number_format == "General":
                            continue
                        if formatted_blank is None:
                            formatted_blank = number_format
                        if not is_blank(cell.value):
                            formats[column_offset] = number_format
                            break
                    if formats[column_offset] is None and formatted_blank is not None:
                        formats[column_offset] = formatted_blank
            finally:
                source_book.close()
    return formats


def _styles_number_formats(archive: zipfile.ZipFile) -> dict[int, str]:
    try:
        style_xml = archive.read("xl/styles.xml")
    except KeyError:
        return {}
    style_root = ElementTree.fromstring(style_xml)
    ns = f"{{{_SPREADSHEET_NS}}}"
    declared_formats = {
        int(node.attrib["numFmtId"])
        for node in style_root.findall(f"{ns}numFmts/{ns}numFmt")
    }
    # Check original IDs before openpyxl rebases custom IDs to 164+:
    # a dangling ID must not alias a valid format after normalization.
    dangling_styles = {
        index for index, node in enumerate(style_root.findall(f"{ns}cellXfs/{ns}xf"))
        if (number_id := int(node.get("numFmtId", "0"))) >= BUILTIN_FORMATS_MAX_SIZE
        and number_id not in declared_formats
    }
    stylesheet = Stylesheet.from_tree(style_root)
    by_style: dict[int, str] = {}
    for style_id, style in enumerate(stylesheet.cell_styles):
        number_id = style.numFmtId
        custom_index = number_id - BUILTIN_FORMATS_MAX_SIZE
        if style_id in dangling_styles:
            number_format = "General"
        elif number_id < BUILTIN_FORMATS_MAX_SIZE:
            number_format = BUILTIN_FORMATS.get(number_id, "General")
        elif 0 <= custom_index < len(stylesheet.number_formats):
            number_format = stylesheet.number_formats[custom_index]
        else:
            number_format = "General"
        if number_format != "General":
            by_style[style_id] = number_format
    return by_style


def _col_bytes_to_index(col_bytes: bytes, cache: dict[bytes, int]) -> int:
    cached = cache.get(col_bytes)
    if cached is not None:
        return cached
    index = 0
    for byte in col_bytes:
        index = index * 26 + (byte - 64)
    cache[col_bytes] = index
    return index


def _extract_cell_style_values(
    archive: zipfile.ZipFile,
    scan: WorksheetScan,
    target_styles: dict[int, str],
) -> dict[tuple[int, int], str]:
    if not target_styles:
        return {}
    if scan.cell_style_ids is not None:
        return {
            (row, column): value
            for (row, column), style_id in scan.cell_style_ids.items()
            if row <= scan.max_row
            and column <= scan.max_column
            and (value := target_styles.get(style_id)) is not None
        }
    part = _first_worksheet_part(archive)
    if scan.fast_scanned:
        style_alt = "|".join(str(sid) for sid in sorted(target_styles))
        cell_pat = re.compile(rb'<c\b([^>]*\bs=["\'](?:' + style_alt.encode("ascii") + rb')["\'][^>]*)>')
        r_pat = re.compile(rb'\br=["\']([A-Z]+)(\d+)["\']')
        s_pat = re.compile(rb'\bs=["\'](\d+)["\']')
        str_targets = {str(sid).encode("ascii"): val for sid, val in target_styles.items()}
        col_cache: dict[bytes, int] = {}
        formats: dict[tuple[int, int], str] = {}
        tail = b""
        with archive.open(part) as xml:
            while True:
                _check_active_validation_cancel()
                chunk = xml.read(4 * 1024 * 1024)
                if not chunk:
                    break
                buf = tail + chunk
                last_lt = buf.rfind(b"<")
                if last_lt > 0 and buf.find(b">", last_lt) < 0:
                    tail = buf[last_lt:]
                    buf = buf[:last_lt]
                else:
                    tail = b""
                for match in cell_pat.finditer(buf):
                    attrs_bytes = match.group(1)
                    r_match = r_pat.search(attrs_bytes)
                    s_match = s_pat.search(attrs_bytes)
                    if not r_match or not s_match:
                        continue
                    mapped = str_targets.get(s_match.group(1))
                    if mapped is None:
                        continue
                    row = int(r_match.group(2))
                    if row > scan.max_row:
                        continue
                    col = _col_bytes_to_index(r_match.group(1), col_cache)
                    formats[row, col] = mapped
        if tail:
            for match in cell_pat.finditer(tail):
                attrs_bytes = match.group(1)
                r_match = r_pat.search(attrs_bytes)
                s_match = s_pat.search(attrs_bytes)
                if not r_match or not s_match:
                    continue
                mapped = str_targets.get(s_match.group(1))
                if mapped is None:
                    continue
                row = int(r_match.group(2))
                if row <= scan.max_row:
                    formats[row, _col_bytes_to_index(r_match.group(1), col_cache)] = mapped
        return formats

    formats = {}
    cell_tag = f"{_SPREADSHEET_NS}}}c"
    parser = expat.ParserCreate(namespace_separator="}")
    str_targets_text = {str(sid): val for sid, val in target_styles.items()}

    def start(tag, attrs):
        if tag != cell_tag:
            return
        s_val = attrs.get("s")
        if not s_val:
            return
        mapped = str_targets_text.get(s_val)
        coordinate = attrs.get("r")
        if mapped is None or not coordinate:
            return
        row, column = coordinate_to_tuple(coordinate)
        if row > scan.max_row or (not scan.fast_scanned and column > scan.max_column):
            return
        formats[row, column] = mapped

    parser.StartElementHandler = start
    try:
        with archive.open(part) as xml:
            while chunk := xml.read(256 * 1024):
                _check_active_validation_cancel()
                parser.Parse(chunk, False)
            parser.Parse(b"", True)
    finally:
        parser.StartElementHandler = None
    return formats


@lru_cache(maxsize=32)
def _special_cell_format_categories_cached(path: str, stamp: FileStamp) -> dict[tuple[int, int], str]:
    """styles.xml에 백분율·날짜·소수 서식이 있을 때만 해당 스타일 셀 좌표를 조회한다."""
    source = Path(path)
    with xlsx_compatible_path(source) as readable:
        with zipfile.ZipFile(readable) as archive:
            by_style = _styles_number_formats(archive)
            special_styles = {
                sid: category
                for sid, fmt in by_style.items()
                if (category := _cell_format_category(fmt)) != "일반 숫자"
            }
            if not special_styles:
                return {}
            scan = _scan_first_worksheet(readable)
            return _extract_cell_style_values(archive, scan, special_styles)


def _special_cell_format_categories(path: Path, stamp: FileStamp | None = None) -> dict[tuple[int, int], str]:
    if path.suffix.lower() not in {".xlsx", ".xlsm", ".xls"}:
        return {}
    try:
        return _special_cell_format_categories_cached(
            str(path.resolve()),
            stamp if stamp is not None else file_stamp(path),
        )
    except (OSError, RuntimeError, zipfile.BadZipFile, ElementTree.ParseError):
        return {}


@lru_cache(maxsize=32)
def _cell_number_formats_cached(path: str, stamp: FileStamp) -> dict[tuple[int, int], str]:
    # Reading only styles.xml avoids loading the potentially huge sharedStrings
    # table. Use openpyxl's own normalization for custom and built-in formats.
    with xlsx_compatible_path(Path(path)) as readable:
        with zipfile.ZipFile(readable) as archive:
            by_style = _styles_number_formats(archive)
            if not by_style:
                return {}
            scan = _scan_first_worksheet(readable)
            return _extract_cell_style_values(archive, scan, by_style)


def _cell_number_formats(path: Path):
    if path.suffix.lower() == ".csv":
        return {}
    return _cell_number_formats_cached(str(path.resolve()), file_stamp(path))


def _left_date_number_formats(sheet, sources):
    formats = {}
    source_formats = {}
    for (row, column), (path, source_row) in sources.items():
        if is_date_format(sheet.cell(row, column).number_format):
            continue
        try:
            if path not in source_formats:
                source_formats[path] = _cell_number_formats(path)
            number_format = source_formats[path].get((source_row, column), "General")
            if number_format and is_date_format(number_format):
                formats[row, column] = number_format
        except RuntimeError:
            if path.suffix.lower() != ".xls":
                raise
    return formats


def _verify_other_sheets(workbook, saved, cancel):
    if workbook.sheetnames != saved.sheetnames:
        raise ValueError("저장 중 시트 구성이 변경되었습니다.")
    for sheet in workbook.worksheets[1:]:
        _check_cancel(cancel)
        formulas = {cell.coordinate: getattr(cell.value, "text", cell.value)
                    for cell in sheet._cells.values() if cell.data_type == "f"}
        if not formulas:
            continue
        for row in saved[sheet.title].iter_rows():
            _check_cancel(cancel)
            for cell in row:
                if cell.data_type == "f" and formulas.get(cell.coordinate) == getattr(cell.value, "text", cell.value):
                    formulas.pop(cell.coordinate, None)
            if not formulas:
                break
        if formulas:
            raise ValueError(f"저장 후 수식이 달라졌습니다: {sheet.title}!{next(iter(formulas))}")


def _write_frame_to_template(
    base_path: Path,
    output_path: Path,
    frame: pd.DataFrame,
    header_row: int,
    union_mode: bool,
    cancel: threading.Event,
    progress_callback,
    format_source_paths: list[Path] | None = None,
    left_date_sources: dict[tuple[int, int], tuple[Path, int]] | None = None,
    freshness_check=None,
    expected_output=_UNSET,
) -> None:
    if expected_output is _UNSET:
        expected_output = destination_stamp(output_path)
    _check_cancel(cancel)
    _check_excel_limits(header_row, len(frame), len(frame.columns))
    if union_mode and (list(frame.columns).count(SOURCE_COLUMN) != 1 or frame.columns[-1] != SOURCE_COLUMN):
        raise ValueError("출처파일명 열 구조가 올바르지 않습니다.")
    workbook, context = _prepare_template(base_path)
    try:
        sheet = workbook.worksheets[0]
        conflict = next(_intersecting_merged_ranges(
            (merged.coord for merged in sheet.merged_cells.ranges),
            header_row, header_row + len(frame), len(frame.columns),
        ), None)
        if conflict:
            raise ValueError(
                f"{base_path.name} / {sheet.title} / {conflict} 셀 병합을 해제한 뒤 다시 검증하십시오."
            )
        data_start = header_row + 1
        original_max_row = max(sheet.max_row, data_start)
        original_max_col = max(sheet.max_column, len(frame.columns))
        template_data_columns = len(frame.columns) - (1 if union_mode else 0)
        if template_data_columns < 1:
            raise ValueError("데이터 열이 없습니다.")
        style_rows = max(min(original_max_row - data_start + 1, 2), 1)
        union_sources = frame.attrs.get("union_sources", [])
        if union_mode and len(union_sources) != len(frame):
            raise ValueError("셀별 서식을 보존할 원본 행 정보가 없습니다. 병합 데이터를 다시 구성하십시오.")
        source_formats = {}
        if union_mode:
            for path in dict.fromkeys(path for path, _ in union_sources):
                _check_cancel(cancel)
                source_formats[path] = _cell_number_formats(path)

        left_date_formats = _left_date_number_formats(sheet, left_date_sources or {})
        pattern_styles = []
        pattern_heights = []
        if union_mode:
            for pattern_row in range(data_start, data_start + style_rows):
                styles = []
                for column in range(1, template_data_columns + 1):
                    cell = sheet.cell(pattern_row, column)
                    styles.append((copy(cell._style) if cell.has_style else None,
                                   copy(cell.alignment), copy(cell.protection)))
                pattern_styles.append(styles)
                pattern_heights.append(sheet.row_dimensions[pattern_row].height)

        for column_index, header in enumerate(frame.columns, start=1):
            header_cell = sheet.cell(header_row, column_index)
            if header_cell.value is not None:
                continue
            source_header = sheet.cell(header_row, max(1, column_index - 1))
            _copy_cell_style(source_header, header_cell)
            header_cell.value = header
            if isinstance(header, str):
                header_cell.data_type = "s"

        final_row = data_start + len(frame) - 1
        cleanup_start = max(final_row + 1, data_start)
        cleanup_columns = max(original_max_col, len(frame.columns))
        for (row_index, column_index), cell in sheet._cells.items():
            if (
                (row_index >= cleanup_start or (
                    union_mode and row_index >= data_start and column_index > len(frame.columns)
                ))
                and column_index <= cleanup_columns
                and not isinstance(cell, MergedCell)
            ):
                cell.value = None

        # These styles belong only to this write. Non-date values never mutate
        # them; dates receive a private copy before openpyxl's automatic format.
        union_style_cache = {}
        number_format_ids = {"General": 0}
        cell_at = sheet.cell
        total = len(frame)
        last_progress = -1
        last_progress_time = time.monotonic()
        for offset, row in enumerate(frame.itertuples(index=False, name=None)):
            if cancel.is_set():
                raise InterruptedError("사용자가 작업을 취소했습니다.")
            target_row = data_start + offset
            pattern_index = offset % style_rows
            pattern_row = data_start + pattern_index
            if union_mode:
                row_formats = source_formats[union_sources[offset][0]]
                source_row = union_sources[offset][1]
                height = pattern_heights[pattern_index]
                if target_row != pattern_row and height is not None:
                    sheet.row_dimensions[target_row].height = height
            for column_index, value in enumerate(row, start=1):
                target = cell_at(target_row, column_index)
                converted_value = excel_value(value)
                _check_text_length(converted_value, target_row, column_index)
                if union_mode:
                    source_column = min(column_index, template_data_columns)
                    style, alignment, protection = pattern_styles[pattern_index][source_column - 1]
                    copy_style = target_row != pattern_row or column_index > template_data_columns
                    if column_index <= template_data_columns:
                        number_format = row_formats.get((source_row, column_index), "General")
                        number_id = number_format_ids.get(number_format)
                        if number_id is None:
                            number_id = BUILTIN_FORMATS_REVERSE.get(number_format)
                            if number_id is None:
                                number_id = workbook._number_formats.add(number_format) + BUILTIN_FORMATS_MAX_SIZE
                            number_format_ids[number_format] = number_id
                    else:
                        number_id = style.numFmtId if style is not None else 0
                    if copy_style and (style is not None or not target.has_style):
                        style_key = (pattern_index, source_column, number_id)
                        final_style = union_style_cache.get(style_key)
                        if final_style is None:
                            final_style = copy(style) if style is not None else StyleArray()
                            final_style.numFmtId = number_id
                            union_style_cache[style_key] = final_style
                        target._style = copy(final_style) if isinstance(converted_value, _TEMPORAL) else final_style
                    else:
                        # Preserve font/fill/border on existing destinations when
                        # the pattern is unstyled, matching _copy_cell_style.
                        if copy_style:
                            target.alignment = alignment
                            target.protection = protection
                        if target._style is None:
                            if number_id:
                                target._style = StyleArray()
                                target._style.numFmtId = number_id
                        else:
                            target._style.numFmtId = number_id
                original_number_format = (target.number_format or "General") if not union_mode else None
                target.value = converted_value
                if isinstance(value, str) and target.value is not None:
                    target.data_type = "e" if isinstance(value, ExcelCellError) else "s"
                if original_number_format is not None:
                    date_format = left_date_formats.get((target_row, column_index))
                    if date_format is not None:
                        target.number_format = date_format
                    elif isinstance(converted_value, (int, float)) and is_date_format(original_number_format):
                        target.number_format = "General"
            written = offset + 1
            if written % 256 and written != total:
                continue
            # Reserve 100% for a successfully committed output file.
            value = min(99, int(written / total * 100))
            now = time.monotonic()
            if written == total or (value != last_progress and now - last_progress_time >= 0.1):
                progress_callback(value or -1, f"결과 작성 {written:,}/{total:,}행")
                last_progress, last_progress_time = value, now

        if sheet.auto_filter.ref:
            last_col = get_column_letter(len(frame.columns))
            sheet.auto_filter.ref = f"A{header_row}:{last_col}{max(final_row, header_row)}"

        output_path.parent.mkdir(parents=True, exist_ok=True)
        handle, temporary_name = tempfile.mkstemp(
            prefix=f".{output_path.stem}_", suffix=".xlsx", dir=output_path.parent
        )
        os.close(handle)
        temporary_path = Path(temporary_name)
        try:
            progress_callback(-1, "결과 파일 저장 중…")
            workbook.save(temporary_path)
            progress_callback(-1, "저장 파일 검사 중…")
            with zipfile.ZipFile(temporary_path, "r") as archive:
                corrupt = archive.testzip()
                if corrupt:
                    raise RuntimeError(f"생성된 Excel 파일이 손상되었습니다: {corrupt}")
            check_book = load_workbook(temporary_path, read_only=True, data_only=False)
            try:
                _verify_other_sheets(workbook, check_book, cancel)
            finally:
                check_book.close()
            if cancel.is_set():
                raise InterruptedError("사용자가 작업을 취소했습니다.")
            progress_callback(-1, "결과 파일 교체 중…")
            _commit_output(temporary_path, output_path, expected_output, cancel, freshness_check)
        finally:
            if temporary_path.exists():
                temporary_path.unlink(missing_ok=True)
    finally:
        workbook.close()
        context.__exit__(None, None, None)


def _write_frame_to_original_excel(
    result: ValidationResult,
    frame: pd.DataFrame,
    cancel: threading.Event,
    progress_callback,
    date_sources: dict[tuple[int, int], tuple[Path, int]],
    output_path: Path | None = None,
    expected_output=_UNSET,
) -> None:
    """Excel로 원본의 다른 시트와 매크로를 유지하며 .xls/.xlsm으로 저장한다."""
    base_path = result.base_path
    output_path = output_path or base_path
    if expected_output is _UNSET:
        expected_output = destination_stamp(output_path)
    suffix = output_path.suffix.lower()
    if suffix not in {".xls", ".xlsm"}:
        raise ValueError("Excel 원본 저장 방식은 .xls 또는 .xlsm에만 사용합니다.")
    _check_output_limits(result.header_row, len(frame), len(frame.columns), suffix)
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError(".xls/.xlsm 원본 저장에는 Microsoft Excel 자동화 모듈이 필요합니다.") from exc

    with tempfile.TemporaryDirectory(prefix="excelmerge_result_", dir=output_path.parent) as temp_dir:
        generated = Path(temp_dir) / "merged.xlsx"
        temporary_original = Path(temp_dir) / f"merged{suffix}"
        _write_frame_to_template(
            base_path, generated, frame, result.header_row, result.mode == "union",
            cancel, progress_callback, format_source_paths=result.normal_paths,
            left_date_sources=date_sources,
            freshness_check=lambda: validation_files_current(result),
        )
        _check_cancel(cancel)
        progress_callback(-1, "Excel 형식 변환 중…")
        with _ExcelComSession() as session:
            original_book = generated_book = check_book = None
            try:
                original_book = session.open_workbook(
                    generated if base_path.suffix.lower() == ".csv" else base_path,
                    UpdateLinks=0, ReadOnly=True, IgnoreReadOnlyRecommended=True,
                )
                if base_path.suffix.lower() != ".csv":
                    generated_book = session.open_workbook(
                        generated, UpdateLinks=0, ReadOnly=True,
                        IgnoreReadOnlyRecommended=True,
                    )
                    last_row = result.header_row + len(frame)
                    last_column = get_column_letter(len(frame.columns))
                    address = f"A{result.header_row}:{last_column}{last_row}"
                    generated_book.Worksheets(1).Range(address).Copy(
                        Destination=original_book.Worksheets(1).Range(address)
                    )
                    base_mask = result.base_sheet.active_rows()
                    if base_mask.any():
                        previous_last_row = int(base_mask[base_mask].index[-1]) + result.header_row + 1
                        if previous_last_row > last_row:
                            original_book.Worksheets(1).Range(
                                f"A{last_row + 1}:{last_column}{previous_last_row}"
                            ).ClearContents()
                _check_cancel(cancel)
                if not validation_files_current(result):
                    raise ValueError("병합 중 파일이 변경되었습니다. 다시 검증하십시오.")
                progress_callback(-1, "Excel 파일 저장 중…")
                original_book.SaveAs(
                    str(temporary_original.resolve()), FileFormat=56 if suffix == ".xls" else 52
                )
                if generated_book is not None:
                    session.close_workbook(generated_book)
                    generated_book = None
                session.close_workbook(original_book)
                original_book = None
                progress_callback(-1, "저장 파일 검사 중…")
                check_book = session.open_workbook(
                    temporary_original, UpdateLinks=0, ReadOnly=True,
                    IgnoreReadOnlyRecommended=True,
                )
                if check_book.FileFormat != (56 if suffix == ".xls" else 52):
                    raise RuntimeError("임시 결과 파일의 Excel 형식이 원본과 다릅니다.")
                session.close_workbook(check_book)
                check_book = None
            finally:
                original_book = generated_book = check_book = None
        _check_cancel(cancel)
        progress_callback(-1, "결과 파일 교체 중…")
        _commit_output(temporary_original, output_path, expected_output, cancel,
                       lambda: validation_files_current(result))


def _stream_csv_batches(
    result: ValidationResult,
    output_path: Path,
    total: int,
    extra_headers: list[str],
    batches: Iterable[tuple[Iterator[tuple[object, ...]], str | None]],
    cancel: threading.Event,
    progress_callback,
    expected_output=_UNSET,
) -> None:
    """첫 시트의 제목·헤더와 행 배치를 UTF-8 CSV로 원자적으로 스트리밍 저장한다."""
    if expected_output is _UNSET:
        expected_output = destination_stamp(output_path)
    _check_cancel(cancel)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    handle, temporary_name = tempfile.mkstemp(
        prefix=f".{output_path.stem}_", suffix=".csv", dir=output_path.parent,
    )
    temporary_path = Path(temporary_name)
    try:
        with os.fdopen(handle, "w", encoding="utf-8-sig", newline="") as stream:
            writer = csv.writer(stream)
            for title_row in result.base_sheet.title_rows:
                writer.writerow(title_row)
            writer.writerow([*result.base_sheet.raw_headers, *extra_headers])
            last_progress = time.monotonic()
            offset = 0
            for rows_iter, append_value in batches:
                for row in rows_iter:
                    offset += 1
                    checkpoint = offset % 256 == 0
                    if checkpoint:
                        _check_cancel(cancel)
                    if append_value is None:
                        writer.writerow([excel_value(value) for value in row])
                    else:
                        writer.writerow([*(excel_value(value) for value in row), append_value])
                    if not checkpoint and offset != total:
                        continue
                    now = time.monotonic()
                    if offset == total or now - last_progress >= 0.1:
                        value = min(99, int(offset / total * 100)) if total else 99
                        progress_callback(value or -1, f"CSV 저장 {offset:,}/{total:,}행")
                        last_progress = now
        _check_cancel(cancel)
        progress_callback(-1, "CSV 파일 교체 중…")
        _commit_output(temporary_path, output_path, expected_output, cancel,
                       lambda: validation_files_current(result))
    finally:
        temporary_path.unlink(missing_ok=True)


def _write_frame_to_csv(
    result: ValidationResult,
    output_path: Path,
    frame: pd.DataFrame,
    cancel: threading.Event,
    progress_callback,
    expected_output=_UNSET,
) -> None:
    """첫 시트의 제목·헤더·병합 데이터를 UTF-8 CSV로 원자적으로 저장한다."""
    headers = result.base_sheet.raw_headers
    extra_headers = list(frame.columns[len(headers):])
    _stream_csv_batches(
        result,
        output_path,
        len(frame),
        extra_headers,
        [(frame.itertuples(index=False, name=None), None)],
        cancel,
        progress_callback,
        expected_output,
    )


def _write_union_to_csv(
    result: ValidationResult,
    paths: list[Path],
    output_path: Path,
    cancel: threading.Event,
    progress_callback,
    expected_output=_UNSET,
) -> int:
    """상하 병합 시 전체 DataFrame을 합치지 않고 시트별로 바로 CSV 스트리밍 저장한다."""
    base = result.base_sheet
    if SOURCE_COLUMN in base.headers and base.headers[-1] != SOURCE_COLUMN:
        raise ValueError(f"{SOURCE_COLUMN} 열은 마지막 열에 있어야 합니다.")
    data_columns = [header for header in base.headers if header != SOURCE_COLUMN]
    base_mask = base.active_rows(data_columns)
    base_active = base.frame if base_mask.all() else base.frame.loc[base_mask]
    total = len(base_active)
    _check_output_limits(result.header_row, total, len(data_columns) + 1, result.output_suffix)

    sub_entries: list[tuple[pd.DataFrame, str]] = []
    for path in paths:
        _check_cancel(cancel)
        submission = result.sheets[str(path.resolve())]
        if any(normalized_text(h) == normalized_text(SOURCE_COLUMN) for h in submission.headers):
            raise ValueError(f"기존 열과 {SOURCE_COLUMN} 열이 충돌합니다.")
        sub_mask = submission.active_rows()
        active = submission.frame if sub_mask.all() else submission.frame.loc[sub_mask]
        if list(active.columns) != data_columns:
            active = active[data_columns]
        total += len(active)
        _check_output_limits(result.header_row, total, len(data_columns) + 1, result.output_suffix)
        sub_entries.append((active, path.name))

    has_source_col = SOURCE_COLUMN in base_active.columns

    def _base_rows() -> Iterator[tuple[object, ...]]:
        if not has_source_col:
            yield from base_active[data_columns].itertuples(index=False, name=None)
            return
        base_name = result.base_path.name
        for row in base_active[[*data_columns, SOURCE_COLUMN]].itertuples(index=False, name=None):
            yield (*row[:-1], base_name if is_blank(row[-1]) else row[-1])

    batches: list[tuple[Iterator[tuple[object, ...]], str | None]] = [
        (_base_rows(), None if has_source_col else result.base_path.name),
    ]
    for active, file_name in sub_entries:
        batches.append((active.itertuples(index=False, name=None), file_name))

    extra_headers = [] if SOURCE_COLUMN in base.headers else [SOURCE_COLUMN]
    _stream_csv_batches(
        result,
        output_path,
        total,
        extra_headers,
        batches,
        cancel,
        progress_callback,
        expected_output,
    )
    return total


def _build_union(result: ValidationResult, paths: list[Path], cancel: threading.Event | None = None) -> pd.DataFrame:
    base = result.base_sheet
    if SOURCE_COLUMN in base.headers and base.headers[-1] != SOURCE_COLUMN:
        raise ValueError(f"{SOURCE_COLUMN} 열은 마지막 열에 있어야 합니다.")
    data_columns = [header for header in base.headers if header != SOURCE_COLUMN]
    base_active = base.frame.loc[base.active_rows(data_columns)].copy()
    sources = [
        (result.base_path, base.source_row_numbers[index] if base.source_row_numbers is not None
         else index + result.header_row + 1)
        for index in base_active.index
    ]
    if SOURCE_COLUMN not in base_active.columns:
        base_active[SOURCE_COLUMN] = result.base_path.name
    else:
        base_active[SOURCE_COLUMN] = base_active[SOURCE_COLUMN].map(
            lambda value: result.base_path.name if is_blank(value) else value
        )
    frames = [base_active]
    count = len(base_active)
    _check_output_limits(result.header_row, count, len(data_columns) + 1, result.output_suffix)
    for path in paths:
        _check_cancel(cancel)
        submission = result.sheets[str(path.resolve())]
        if any(normalized_text(h) == normalized_text(SOURCE_COLUMN) for h in submission.headers):
            raise ValueError(f"기존 열과 {SOURCE_COLUMN} 열이 충돌합니다.")
        active = submission.frame.loc[submission.active_rows()].copy()
        for offset, index in enumerate(active.index):
            if offset % 256 == 0:
                _check_cancel(cancel)
            source_row = (submission.source_row_numbers[index] if submission.source_row_numbers is not None
                          else index + result.header_row + 1)
            sources.append((path, source_row))
        count += len(active)
        _check_output_limits(result.header_row, count, len(data_columns) + 1, result.output_suffix)
        active[SOURCE_COLUMN] = path.name
        frames.append(active)
    frame = (pd.concat(frames, ignore_index=True) if frames
             else pd.DataFrame(columns=data_columns + [SOURCE_COLUMN]))
    frame.attrs["union_sources"] = sources
    return frame


def _build_left(
    result: ValidationResult,
    paths: list[Path],
    date_sources: dict[tuple[int, int], tuple[Path, int]] | None = None,
    cancel: threading.Event | None = None,
) -> tuple[pd.DataFrame, int]:
    _check_cancel(cancel)
    _check_output_limits(
        result.header_row, len(result.base_sheet.frame), len(result.base_sheet.headers),
        result.output_suffix,
    )
    base = result.base_sheet.frame.copy()
    keys = result.key
    numeric_key_columns = _numeric_key_columns(base, keys)
    value_columns = [column for column in base.columns if column not in keys]
    if not value_columns:
        raise ValueError("값 열이 없습니다. 기준 항목을 줄이십시오.")
    column_numbers = {column: index for index, column in enumerate(base.columns, 1)}
    data_start = result.header_row + 1
    key_to_index = {}
    key_rows = base.loc[:, list(keys)].itertuples(index=False, name=None)
    for offset, (index, row) in enumerate(zip(base.index, key_rows)):
        if offset % 256 == 0:
            _check_cancel(cancel)
        normalized = _left_key(row, keys, numeric_key_columns)
        if normalized is not None:
            key_to_index[normalized] = index
    change_count = 0
    for path in paths:
        _check_cancel(cancel)
        submission = result.sheets[str(path.resolve())]
        submitted = submission.frame
        active = submitted.loc[submission.active_rows(value_columns)]
        key_positions = [active.columns.get_loc(key) for key in keys]
        value_positions = [(column, active.columns.get_loc(column)) for column in value_columns]
        for offset, (source_index, row) in enumerate(zip(active.index, active.itertuples(index=False, name=None))):
            if offset % 256 == 0:
                _check_cancel(cancel)
            key_value = _left_key((row[position] for position in key_positions), keys, numeric_key_columns)
            if key_value is None:
                continue
            target_index = key_to_index.get(key_value)
            if target_index is None:
                continue
            for column, position in value_positions:
                value = row[position]
                if is_blank(value):
                    continue
                old_value = base.at[target_index, column]
                if (not is_blank(old_value) and (_is_number(old_value) or _is_number(value))
                        and _same_cell_value(old_value, value)
                        and (type(old_value) is not type(value) or str(old_value) != str(value))):
                    continue
                if not is_blank(old_value) and (
                    not _same_cell_value(old_value, value)
                ):
                    change_count += 1
                base.at[target_index, column] = value
                if date_sources is not None:
                    destination = (target_index + data_start, column_numbers[column])
                    if isinstance(value, _TEMPORAL):
                        source_rows = submission.source_row_numbers
                        source_row = source_rows[source_index] if source_rows is not None else source_index + data_start
                        date_sources[destination] = (path, source_row)
                    else:
                        date_sources.pop(destination, None)
    return base, change_count


def validation_files_current(result: ValidationResult) -> bool:
    required = {str(p.resolve()) for p in [result.base_path, *result.files]}
    if not required.issubset(result.stamps):
        return False
    try:
        return all(file_stamp(Path(path)) == stamp for path, stamp in result.stamps.items())
    except OSError:
        return False


class MergeWorker(QObject):
    progress = Signal(int, str)
    completed = Signal(object)
    failed = Signal(str)
    finished = Signal()

    def __init__(self, result: ValidationResult, paths: list[Path], output_path: Path, expected_output=_UNSET):
        super().__init__()
        self.result = result
        self.paths = paths
        self.output_path = output_path
        self.expected_output = destination_stamp(output_path) if expected_output is _UNSET else expected_output
        self._cancel = threading.Event()
        self.was_cancelled = False
        self.was_completed = False

    def cancel(self) -> None:
        self._cancel.set()

    @Slot()
    def run(self) -> None:
        started = time.perf_counter()
        token = _validation_cancel_event.set(self._cancel)
        try:
            if not self.result.base_ok or self.result.error_paths or set(self.paths) != set(self.result.files):
                raise ValueError("검증 오류를 확인한 뒤 다시 시도하십시오.")
            _check_cancel(self._cancel)
            if not validation_files_current(self.result):
                raise ValueError("검증 후 파일이 변경되었습니다. 다시 검증하십시오.")
            suffix = self.output_path.suffix.lower()
            if self.result.mode == "union" and suffix == ".csv":
                self.progress.emit(-1, "CSV 병합 및 저장 중…")
                changes = 0
                row_count = _write_union_to_csv(
                    self.result, self.paths, self.output_path, self._cancel, self.progress.emit, self.expected_output,
                )
            else:
                self.progress.emit(-1, "데이터 병합 중…")
                date_sources: dict[tuple[int, int], tuple[Path, int]] = {}
                if self.result.mode == "union":
                    frame = _build_union(self.result, self.paths, self._cancel)
                    changes = 0
                else:
                    frame, changes = _build_left(self.result, self.paths, date_sources, self._cancel)
                if self._cancel.is_set():
                    raise InterruptedError("사용자가 작업을 취소했습니다.")
                row_count = len(frame)
                _check_output_limits(self.result.header_row, row_count, len(frame.columns), suffix)
                self.progress.emit(-1, "CSV 저장 준비 중…" if suffix == ".csv" else "Excel 저장 준비 중…")
                if suffix == ".csv":
                    _write_frame_to_csv(
                        self.result, self.output_path, frame, self._cancel, self.progress.emit, self.expected_output,
                    )
                elif suffix in {".xls", ".xlsm"}:
                    _write_frame_to_original_excel(
                        self.result, frame, self._cancel, self.progress.emit, date_sources,
                        self.output_path, self.expected_output,
                    )
                else:
                    _write_frame_to_template(
                        self.result.base_path,
                        self.output_path,
                        frame,
                        self.result.header_row,
                        self.result.mode == "union",
                        self._cancel,
                        self.progress.emit,
                        format_source_paths=self.paths,
                        left_date_sources=date_sources,
                        freshness_check=lambda: validation_files_current(self.result),
                        expected_output=self.expected_output,
                    )
            self.progress.emit(100, "병합 완료")
            self.was_completed = True
            self.completed.emit(MergeSummary(
                self.output_path, row_count, len(self.paths), changes,
                time.perf_counter() - started,
                csv_total_rows=(len(self.result.base_sheet.title_rows) + 1 + row_count
                                if suffix == ".csv" else None),
            ))
        except InterruptedError as exc:
            self.was_cancelled = True
            self.failed.emit(str(exc))
        except PermissionError:
            self.failed.emit(
                "병합결과 파일을 교체할 수 없습니다. Excel 등에서 병합결과 파일을 닫은 후 다시 시도하십시오. "
                "기존 병합결과 파일은 변경하지 않았습니다."
            )
        except Exception as exc:
            self.failed.emit(f"병합 또는 저장 중 오류가 발생했습니다.\n{exc}")
        finally:
            _validation_cancel_event.reset(token)
            self.finished.emit()
