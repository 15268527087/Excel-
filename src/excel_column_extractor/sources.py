"""输入适配层：.xlsx/.xlsm/.xlsb/.xls/.ods/.csv。"""

from __future__ import annotations

import codecs
import csv
import io
import re
import struct
import zipfile
from dataclasses import dataclass
from datetime import date, datetime, time
from pathlib import Path
from typing import Any, Iterator, Sequence
from xml.etree import ElementTree

from .errors import ExcelExtractionError

SUPPORTED_INPUT_SUFFIXES = (
    ".xlsx",
    ".xlsm",
    ".xlsb",
    ".xls",
    ".ods",
    ".csv",
)

_INVALID_SHEET_CHARS = re.compile(r"[\[\]:*?/\\]")
_ODS_TABLE_NS = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
_MAX_ODS_MERGE_SCAN_ROWS = 10000


@dataclass(frozen=True)
class SheetInfo:
    """一个工作表。index 从 1 开始，仅按工作表的顺序编号。"""

    title: str
    index: int
    hidden: bool = False


class SheetReader:
    """把一个工作表的数据读入内存后的轻量视图。"""

    def __init__(
        self,
        info: SheetInfo,
        rows: Sequence[Sequence[Any]],
        merged_ranges: Sequence[tuple[int, int, int, int]] = (),
    ) -> None:
        self.info = info
        self.rows = tuple(tuple(row) for row in rows)
        # (min_row, min_col, max_row, max_col)，全部从 1 开始，闭区间。
        self.merged_ranges = tuple(merged_ranges)

    @property
    def total_columns(self) -> int:
        return max((len(row) for row in self.rows), default=0)

    def iter_data_rows(self, data_start_row: int) -> Iterator[tuple[Any, ...]]:
        for row in self.rows[data_start_row - 1 :]:
            yield row


class InputSource:
    path: Path

    def sheets(self) -> tuple[SheetInfo, ...]:
        raise NotImplementedError

    def get_sheet(self, info: SheetInfo) -> SheetReader:
        raise NotImplementedError

    def close(self) -> None:
        raise NotImplementedError

    def __enter__(self) -> "InputSource":
        return self

    def __exit__(self, exc_type: Any, exc: Any, traceback: Any) -> None:
        self.close()


def validate_input_path(path: Path) -> None:
    if path.suffix.lower() not in SUPPORTED_INPUT_SUFFIXES:
        suffix = path.suffix or "无扩展名"
        raise ExcelExtractionError(
            f"不支持的文件类型“{suffix}”。本工具支持 "
            ".xlsx、.xlsm、.xlsb、.xls、.ods 和 .csv。"
        )
    if not path.exists():
        raise ExcelExtractionError(f"输入文件不存在：{path}")
    if not path.is_file():
        raise ExcelExtractionError(f"输入路径不是文件：{path}")


def open_source(
    path: Path,
    *,
    csv_encoding: str | None = None,
    csv_delimiter: str | None = None,
) -> InputSource:
    validate_input_path(path)
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return CsvSource(path, encoding=csv_encoding, delimiter=csv_delimiter)
    return CalamineSource(path)


# ---------------------------------------------------------------------------
# 二进制工作簿：xlsx / xlsm / xlsb / xls / ods


def _normalize_calamine_value(value: Any) -> Any:
    if value is None:
        return None
    if isinstance(value, str):
        return None if value == "" else value
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, time.min)
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def _normalize_merged_ranges(ranges: Any) -> tuple[tuple[int, int, int, int], ...]:
    if not ranges:
        return ()
    normalized: list[tuple[int, int, int, int]] = []
    for start, end in ranges:
        normalized.append(
            (
                int(start[0]) + 1,
                int(start[1]) + 1,
                int(end[0]) + 1,
                int(end[1]) + 1,
            )
        )
    return tuple(normalized)


def _read_biff12_varint(data: bytes, position: int) -> tuple[int, int]:
    value = 0
    shift = 0
    while True:
        if position >= len(data) or shift > 35:
            raise ValueError("invalid BIFF12 record header")
        byte = data[position]
        position += 1
        value |= (byte & 0x7F) << shift
        if not (byte & 0x80):
            return value, position
        shift += 7


def _parse_xlsb_merges(data: bytes) -> tuple[tuple[int, int, int, int], ...]:
    merges: list[tuple[int, int, int, int]] = []
    position = 0
    while position < len(data):
        record_id, position = _read_biff12_varint(data, position)
        length, position = _read_biff12_varint(data, position)
        if position + length > len(data):
            raise ValueError("truncated BIFF12 record")
        if record_id == 0x00B0 and length >= 16:
            row_first, row_last, col_first, col_last = struct.unpack(
                "<IIII", data[position : position + 16]
            )
            merges.append(
                (row_first + 1, col_first + 1, row_last + 1, col_last + 1)
            )
        position += length
        if record_id == 0x0182:  # BrtEndSheet
            break
    return tuple(merges)


def _read_xlsb_merges(path: Path) -> dict[str, tuple[tuple[int, int, int, int], ...]]:
    try:
        import pyxlsb
    except ImportError as exc:
        raise ExcelExtractionError(
            "读取 .xlsb 需要安装 pyxlsb。请先安装项目依赖。"
        ) from exc

    result: dict[str, tuple[tuple[int, int, int, int], ...]] = {}
    try:
        with pyxlsb.open_workbook(str(path)) as workbook:
            for name, target in workbook._sheets:  # noqa: SLF001
                with workbook._zf.open(f"xl/{target}") as handle:  # noqa: SLF001
                    result[name] = _parse_xlsb_merges(handle.read())
    except Exception as exc:
        raise ExcelExtractionError(
            f"读取 .xlsb 合并单元格信息失败：{path.name}"
        ) from exc
    return result


def _iter_ods_table_rows(table: ElementTree.Element) -> Iterator[ElementTree.Element]:
    """按表内顺序遍历行，进入表头/行组容器但不进入嵌套表。"""
    for child in table:
        tag = child.tag
        if tag == f"{_ODS_TABLE_NS}table-row":
            yield child
        elif tag in {
            f"{_ODS_TABLE_NS}table-header-rows",
            f"{_ODS_TABLE_NS}table-row-group",
            f"{_ODS_TABLE_NS}table-rows",
        }:
            yield from _iter_ods_table_rows(child)


def _read_ods_merges(path: Path) -> dict[str, tuple[tuple[int, int, int, int], ...]]:
    result: dict[str, tuple[tuple[int, int, int, int], ...]] = {}
    try:
        with zipfile.ZipFile(path) as archive:
            root = ElementTree.fromstring(archive.read("content.xml"))
    except Exception as exc:
        raise ExcelExtractionError(
            f"读取 ODS 合并单元格信息失败：{path.name}"
        ) from exc

    for table in root.iter(f"{_ODS_TABLE_NS}table"):
        name = table.get(f"{_ODS_TABLE_NS}name")
        if name is None:
            continue
        merges: list[tuple[int, int, int, int]] = []
        row_index = 0
        for row_element in _iter_ods_table_rows(table):
            row_repeat = int(
                row_element.get(f"{_ODS_TABLE_NS}number-rows-repeated", "1")
            )
            col_index = 0
            for cell in list(row_element):
                tag = cell.tag
                if tag not in {
                    f"{_ODS_TABLE_NS}table-cell",
                    f"{_ODS_TABLE_NS}covered-table-cell",
                }:
                    continue
                col_repeat = int(
                    cell.get(f"{_ODS_TABLE_NS}number-columns-repeated", "1")
                )
                row_span = int(
                    cell.get(f"{_ODS_TABLE_NS}number-rows-spanned", "1")
                )
                col_span = int(
                    cell.get(f"{_ODS_TABLE_NS}number-columns-spanned", "1")
                )
                if col_span > 1 or row_span > 1:
                    merges.append(
                        (
                            row_index + 1,
                            col_index + 1,
                            row_index + row_span,
                            col_index + col_span,
                        )
                    )
                col_index += col_repeat
            row_index += row_repeat
            if row_index >= _MAX_ODS_MERGE_SCAN_ROWS:
                break
        result[name] = tuple(merges)
    return result


class CalamineSource(InputSource):
    def __init__(self, path: Path) -> None:
        self.path = path
        try:
            from python_calamine import CalamineWorkbook, SheetTypeEnum
        except ImportError as exc:
            raise ExcelExtractionError(
                "读取该工作簿需要安装 python-calamine。请先安装项目依赖。"
            ) from exc

        self._suffix = path.suffix.lower()
        self._sheet_type_worksheet = SheetTypeEnum.WorkSheet
        try:
            self._workbook = CalamineWorkbook.from_path(str(path))
        except Exception as exc:
            raise ExcelExtractionError(
                f"无法读取工作簿“{path.name}”。"
                "请确认文件格式正确、未损坏且未加密。"
            ) from exc

        self._merges_by_sheet: dict[
            str, tuple[tuple[int, int, int, int], ...]
        ] = {}
        try:
            if self._suffix == ".xlsb":
                self._merges_by_sheet = _read_xlsb_merges(path)
            elif self._suffix == ".ods":
                self._merges_by_sheet = _read_ods_merges(path)
        except Exception:
            self._workbook.close()
            raise

    def sheets(self) -> tuple[SheetInfo, ...]:
        try:
            from python_calamine import SheetVisibleEnum
        except ImportError as exc:
            raise ExcelExtractionError(
                "python-calamine 版本过旧，无法读取工作表可见性。"
            ) from exc

        result: list[SheetInfo] = []
        index = 0
        for metadata in self._workbook.sheets_metadata:
            if metadata.typ != self._sheet_type_worksheet:
                continue
            index += 1
            result.append(
                SheetInfo(
                    title=metadata.name,
                    index=index,
                    hidden=metadata.visible != SheetVisibleEnum.Visible,
                )
            )
        return tuple(result)

    def get_sheet(self, info: SheetInfo) -> SheetReader:
        try:
            worksheet = self._workbook.get_sheet_by_name(info.title)
            raw_rows = worksheet.to_python(skip_empty_area=False)
        except Exception as exc:
            raise ExcelExtractionError(
                f"读取工作表“{info.title}”失败。请确认文件未损坏。"
            ) from exc

        rows = tuple(
            tuple(_normalize_calamine_value(value) for value in row)
            for row in raw_rows
        )

        if self._suffix in {".xlsb", ".ods"}:
            merged_ranges = self._merges_by_sheet.get(info.title, ())
        else:
            merged_ranges = _normalize_merged_ranges(
                getattr(worksheet, "merged_cell_ranges", None)
            )
        return SheetReader(info, rows, merged_ranges)

    def close(self) -> None:
        self._workbook.close()


# ---------------------------------------------------------------------------
# .csv


def _csv_sheet_title(path: Path) -> str:
    title = _INVALID_SHEET_CHARS.sub("_", path.stem)
    title = "".join(character for character in title if ord(character) >= 32)
    title = title.strip().strip("'")
    return (title or "CSV")[:31]


def _decode_csv(path: Path, encoding: str | None = None) -> str:
    raw = path.read_bytes()
    if encoding is not None and encoding.lower() == "auto":
        encoding = None
    if encoding is not None:
        candidates: tuple[str, ...] = (encoding,)
    elif raw.startswith(codecs.BOM_UTF8):
        candidates = ("utf-8-sig",)
    elif raw.startswith(codecs.BOM_UTF16_LE) or raw.startswith(codecs.BOM_UTF16_BE):
        candidates = ("utf-16",)
    else:
        candidates = ("utf-8-sig", "gb18030")

    last_error: Exception | None = None
    for candidate in candidates:
        try:
            return raw.decode(candidate)
        except (LookupError, UnicodeDecodeError) as exc:
            last_error = exc
    raise ExcelExtractionError(
        f"无法识别 CSV 文件“{path.name}”的编码。"
        "请将文件另存为 UTF-8 或 GB18030，或使用 --csv-encoding 指定编码。"
    ) from last_error


def _detect_csv_delimiter(text: str, delimiter: str | None = None) -> str:
    if delimiter is not None and delimiter != "auto":
        if delimiter in {"tab", "\\t"}:
            return "\t"
        if delimiter in {"comma", ","}:
            return ","
        if delimiter in {"semicolon", ";"}:
            return ";"
        if delimiter in {"pipe", "|"}:
            return "|"
        if len(delimiter) == 1:
            return delimiter
        raise ExcelExtractionError(
            "CSV 分隔符必须是一个字符，或 comma/semicolon/tab/pipe/auto。"
        )
    sample = "\n".join(text.splitlines()[:60])
    if not sample.strip():
        return ","
    try:
        return csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        return ","


class CsvSource(InputSource):
    def __init__(
        self,
        path: Path,
        *,
        encoding: str | None = None,
        delimiter: str | None = None,
    ) -> None:
        self.path = path
        text = _decode_csv(path, encoding)
        actual_delimiter = _detect_csv_delimiter(text, delimiter)
        try:
            reader = csv.reader(
                io.StringIO(text, newline=""),
                delimiter=actual_delimiter,
            )
            rows = [tuple(row) for row in reader]
        except csv.Error as exc:
            raise ExcelExtractionError(
                f"解析 CSV 文件“{path.name}”失败。"
            ) from exc
        if not rows:
            raise ExcelExtractionError(f"CSV 文件为空：{path.name}")

        self._info = SheetInfo(
            title=_csv_sheet_title(path),
            index=1,
            hidden=False,
        )
        self._sheet = SheetReader(self._info, rows)

    def sheets(self) -> tuple[SheetInfo, ...]:
        return (self._info,)

    def get_sheet(self, info: SheetInfo) -> SheetReader:
        return self._sheet

    def close(self) -> None:
        return None


# ---------------------------------------------------------------------------
# 工作表选择


def default_visible_sheet(sheets: Sequence[SheetInfo]) -> SheetInfo:
    for sheet in sheets:
        if not sheet.hidden:
            return sheet
    raise ExcelExtractionError(
        "工作簿中没有可见工作表，请使用 --sheet 或 --sheet-index 指定工作表。"
    )


def find_sheet_by_name(sheets: Sequence[SheetInfo], name: str) -> SheetInfo:
    for sheet in sheets:
        if sheet.title == name:
            return sheet
    folded_name = name.casefold()
    for sheet in sheets:
        if sheet.title.casefold() == folded_name:
            return sheet

    available = "、".join(sheet.title for sheet in sheets)
    raise ExcelExtractionError(
        f"找不到工作表“{name}”。可用工作表：{available}。"
    )


def find_sheet_by_index(sheets: Sequence[SheetInfo], index: int) -> SheetInfo:
    if index < 1 or index > len(sheets):
        raise ExcelExtractionError(
            f"工作表序号必须在 1 到 {len(sheets)} 之间。"
        )
    return sheets[index - 1]


def select_all_sheets(
    sheets: Sequence[SheetInfo],
    include_hidden: bool = False,
) -> tuple[SheetInfo, ...]:
    selected = tuple(sheet for sheet in sheets if include_hidden or not sheet.hidden)
    if not selected:
        raise ExcelExtractionError(
            "没有可处理的工作表。请使用 --include-hidden 包含隐藏工作表。"
        )
    return selected
