"""列选择规则和流式提取。"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any, Iterator, Sequence

from .errors import ExcelExtractionError
from .sources import SheetReader

_INDEX_SELECTOR = re.compile(r"^#(\d+)$")


@dataclass(frozen=True)
class ColumnSelection:
    """已解析的列选择：1 开始的列索引及对应原始表头。"""

    indices: tuple[int, ...]
    headers: tuple[Any, ...]


def normalize_header(value: Any) -> str | None:
    """将表头转为去除首尾空白的文本；纯空白视为空表头。"""
    if value is None:
        return None
    text = str(value).strip()
    return text or None


def display_header(value: Any) -> str:
    """生成用于命令行/GUI 的单行表头显示文本。"""
    name = normalize_header(value)
    if name is None:
        return "(空)"
    return (
        name.replace("\r\n", " ")
        .replace("\r", " ")
        .replace("\n", " ")
        .replace("\t", " ")
    )


def has_named_headers(header_values: Sequence[Any]) -> bool:
    """表头行中是否存在至少一个非空列名。"""
    return any(normalize_header(value) is not None for value in header_values)


def _index_named_headers(header_values: Sequence[Any]) -> dict[str, list[int]]:
    named: dict[str, list[int]] = {}
    for index, value in enumerate(header_values, start=1):
        name = normalize_header(value)
        if name is not None:
            named.setdefault(name, []).append(index)
    return named


def plan_columns(
    header_values: Sequence[Any],
    selectors: Sequence[str] | None = None,
) -> ColumnSelection:
    """解析列名/#N 选择器。selectors 为 None 时提取全部具名列。"""
    headers = tuple(header_values)
    if not headers:
        raise ExcelExtractionError("表头行没有可用的列。")

    named = _index_named_headers(headers)

    if selectors is None:
        indices = tuple(
            index
            for index, value in enumerate(headers, start=1)
            if normalize_header(value) is not None
        )
        if not indices:
            raise ExcelExtractionError(
                "表头行没有非空列名。请使用 --list-columns 查看，"
                "或通过 --columns '#N' 按列号选择。"
            )
        return ColumnSelection(
            indices=indices,
            headers=tuple(headers[index - 1] for index in indices),
        )

    if not selectors:
        raise ExcelExtractionError(
            "请至少指定一个列选择器，或省略 --columns 以提取全部具名列。"
        )

    selected: list[int] = []
    seen: set[int] = set()
    for raw_selector in selectors:
        selector = raw_selector.strip()
        if not selector:
            raise ExcelExtractionError("列选择器不能为空。")

        index_match = _INDEX_SELECTOR.fullmatch(selector)
        if index_match:
            index = int(index_match.group(1))
            if index < 1:
                raise ExcelExtractionError(f"列号必须从 1 开始：{selector}")
            if index > len(headers):
                raise ExcelExtractionError(
                    f"列号 {selector} 超出了工作表范围（共 {len(headers)} 列）。"
                )
        else:
            matches = named.get(selector)
            if not matches:
                raise ExcelExtractionError(
                    f"找不到列名“{selector}”。"
                    "可用 --list-columns 查看当前工作表的列。"
                )
            if len(matches) > 1:
                locations = "、".join(f"#{item}" for item in matches)
                raise ExcelExtractionError(
                    f"列名“{selector}”对应多个列（{locations}）。"
                    f"请改用列号选择，例如 --columns '#{matches[0]}'。"
                )
            index = matches[0]

        if index in seen:
            raise ExcelExtractionError(f"列 #{index} 被重复选择。")
        seen.add(index)
        selected.append(index)

    return ColumnSelection(
        indices=tuple(selected),
        headers=tuple(headers[index - 1] for index in selected),
    )


def has_value(value: Any) -> bool:
    """判断单元格是否算作有效数据；空字符串视为空。"""
    return value is not None and not (isinstance(value, str) and value == "")


def _selected_values(row: Sequence[Any], indices: Sequence[int]) -> list[Any]:
    return [row[index - 1] if index <= len(row) else None for index in indices]


def iter_extracted_rows(
    reader: SheetReader,
    data_start_row: int,
    selection: ColumnSelection,
) -> Iterator[list[Any]]:
    """产出表头和提取后的数据行；保留区间空行，去掉末尾空行。"""
    yield list(selection.headers)

    pending_blank_rows = 0
    blank_row = [None] * len(selection.indices)
    for row in reader.iter_data_rows(data_start_row):
        values = _selected_values(row, selection.indices)
        if any(has_value(value) for value in values):
            if pending_blank_rows:
                for _ in range(pending_blank_rows):
                    yield list(blank_row)
                pending_blank_rows = 0
            yield values
        else:
            pending_blank_rows += 1
