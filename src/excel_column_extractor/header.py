"""表头定位、多行表头展平和合并单元格填充。"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Sequence

from .errors import ExcelExtractionError
from .extractor import normalize_header
from .sources import SheetReader

AUTO_HEADER_SCAN_ROWS = 30


@dataclass(frozen=True)
class HeaderOptions:
    """表头读取选项。auto 为真时自动寻找表头起始行。"""

    auto: bool = False
    header_row: int = 1
    header_rows: int = 1
    fill_merged: bool = False
    separator: str = " / "


@dataclass(frozen=True)
class HeaderPlan:
    """解析后的表头信息。行列编号均从 1 开始。"""

    start_row: int
    row_count: int
    total_columns: int
    headers: tuple[Any, ...]
    raw_rows: tuple[tuple[Any, ...], ...]
    merged_ranges: tuple[tuple[int, int, int, int], ...] = ()
    auto_detected: bool = False

    @property
    def data_start_row(self) -> int:
        return self.start_row + self.row_count

    @property
    def end_row(self) -> int:
        return self.start_row + self.row_count - 1


def _padded_row(row: Sequence[Any], total_columns: int) -> list[Any]:
    values = list(row)
    if len(values) < total_columns:
        values.extend([None] * (total_columns - len(values)))
    return values[:total_columns]


def _make_header_grid(
    sheet: SheetReader,
    start_row: int,
    row_count: int,
    fill_merged: bool,
) -> tuple[tuple[Any, ...], ...]:
    grid = [
        _padded_row(sheet.rows[index], sheet.total_columns)
        for index in range(start_row - 1, start_row - 1 + row_count)
    ]
    if not fill_merged:
        return tuple(tuple(row) for row in grid)

    end_row = start_row + row_count - 1
    for min_row, min_col, max_row, max_col in sheet.merged_ranges:
        if max_row < start_row or min_row > end_row:
            continue
        top_left = None
        if 1 <= min_row <= len(sheet.rows):
            source_row = sheet.rows[min_row - 1]
            if 1 <= min_col <= len(source_row):
                top_left = source_row[min_col - 1]
        first_row = max(start_row, min_row)
        last_row = min(end_row, max_row)
        for row_number in range(first_row, last_row + 1):
            for column_number in range(max(1, min_col), min(len(grid[row_number - start_row]), max_col) + 1):
                grid[row_number - start_row][column_number - 1] = top_left
    return tuple(tuple(row) for row in grid)


def _flatten_header_grid(
    grid: Sequence[Sequence[Any]],
    separator: str,
) -> tuple[Any, ...]:
    if not grid:
        return ()
    if len(grid) == 1:
        return tuple(grid[0])

    total_columns = max((len(row) for row in grid), default=0)
    headers: list[Any] = []
    for column in range(total_columns):
        parts: list[str] = []
        for row in grid:
            value = normalize_header(row[column] if column < len(row) else None)
            if value is None:
                continue
            if parts and parts[-1] == value:
                continue
            parts.append(value)
        headers.append(separator.join(parts) if parts else None)
    return tuple(headers)


def _candidate_score(
    grid: Sequence[Sequence[Any]],
    total_columns: int,
    has_next_row: bool,
    *,
    merged_ranges: Sequence[tuple[int, int, int, int]] = (),
    start_row: int = 1,
) -> float:
    labels = _flatten_header_grid(grid, " / ")
    normalized_labels = [
        name for name in (normalize_header(value) for value in labels) if name
    ]
    if not normalized_labels or total_columns <= 0:
        return float("-inf")

    coverage = len(normalized_labels) / total_columns
    uniqueness = len(set(normalized_labels)) / len(normalized_labels)

    raw_values = [
        value
        for row in grid
        for value in row
        if normalize_header(value) is not None
    ]
    if raw_values:
        string_ratio = sum(isinstance(value, str) for value in raw_values) / len(
            raw_values
        )
        # 表头通常是短标签；包含大段说明/问答文本或数值的行更可能是数据行。
        long_ratio = sum(
            1
            for value in raw_values
            if isinstance(value, str) and len(value.strip()) > 60
        ) / len(raw_values)
        numeric_ratio = 1.0 - string_ratio
    else:
        string_ratio = 0.0
        long_ratio = 0.0
        numeric_ratio = 0.0
    next_bonus = 0.2 if has_next_row else 0.0
    end_row = start_row + len(grid) - 1
    contained_merges = sum(
        1
        for min_row, _min_col, max_row, _max_col in merged_ranges
        if min_row >= start_row and max_row <= end_row
    )
    merge_bonus = (
        min(contained_merges, total_columns) / total_columns * 1.5
        if total_columns > 0
        else 0.0
    )
    return (
        coverage * 3.0
        + string_ratio * 2.0
        + uniqueness * 2.0
        + next_bonus
        + merge_bonus
        - long_ratio * 3.0
        - numeric_ratio * 2.0
    )


def _detect_header_row(
    sheet: SheetReader,
    row_count: int,
    fill_merged: bool,
) -> int:
    total_rows = len(sheet.rows)
    if total_rows == 0:
        raise ExcelExtractionError("工作表为空，无法寻找表头。")
    if row_count > total_rows:
        raise ExcelExtractionError(
            f"表头行数 {row_count} 超过了工作表行数 {total_rows}。"
        )

    max_start = min(AUTO_HEADER_SCAN_ROWS, total_rows - row_count + 1)
    best_start = 1
    best_score = float("-inf")
    for start_row in range(1, max_start + 1):
        grid = _make_header_grid(sheet, start_row, row_count, fill_merged)
        has_next_row = start_row + row_count <= total_rows
        score = _candidate_score(
            grid,
            sheet.total_columns,
            has_next_row,
            merged_ranges=sheet.merged_ranges,
            start_row=start_row,
        )
        if score > best_score:
            best_score = score
            best_start = start_row
    if best_score == float("-inf"):
        raise ExcelExtractionError("无法自动识别表头行。")
    return best_start


def build_header_plan(
    sheet: SheetReader,
    options: HeaderOptions,
) -> HeaderPlan:
    """根据选项解析表头；多行表头会按“/”等分隔符拼接为列名。"""
    if options.header_row < 1:
        raise ExcelExtractionError("表头行号必须是从 1 开始的整数。")
    if options.header_rows < 1:
        raise ExcelExtractionError("表头行数必须是从 1 开始的整数。")
    if not isinstance(options.separator, str):
        raise ExcelExtractionError("表头分隔符必须是文本。")

    total_rows = len(sheet.rows)
    if total_rows == 0:
        raise ExcelExtractionError("工作表为空。")
    if sheet.total_columns <= 0:
        raise ExcelExtractionError("工作表没有可用的列。")

    if options.auto:
        start_row = _detect_header_row(
            sheet,
            options.header_rows,
            options.fill_merged,
        )
    else:
        start_row = options.header_row

    end_row = start_row + options.header_rows - 1
    if start_row < 1 or end_row > total_rows:
        raise ExcelExtractionError(
            f"表头行 {start_row}-{end_row} 超出了工作表范围"
            f"（当前共 {total_rows} 行）。"
        )

    raw_rows = tuple(
        _padded_row(sheet.rows[row_index], sheet.total_columns)
        for row_index in range(start_row - 1, end_row)
    )
    grid = _make_header_grid(
        sheet,
        start_row,
        options.header_rows,
        options.fill_merged,
    )
    headers = _flatten_header_grid(grid, options.separator)
    return HeaderPlan(
        start_row=start_row,
        row_count=options.header_rows,
        total_columns=sheet.total_columns,
        headers=headers,
        raw_rows=raw_rows,
        merged_ranges=sheet.merged_ranges,
        auto_detected=options.auto,
    )
