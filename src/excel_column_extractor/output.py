"""输出写入：xlsx、csv 和 txt。"""

from __future__ import annotations

import csv
import re
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Sequence

from openpyxl import Workbook

from .errors import ExcelExtractionError
from .extractor import ColumnSelection, iter_extracted_rows
from .sources import SheetReader

OUTPUT_FORMATS = ("xlsx", "xls", "ods", "csv", "txt")
TABULAR_FORMATS = ("xlsx", "xls", "ods")
FORMAT_SUFFIXES = {
    ".xlsx": "xlsx",
    ".xls": "xls",
    ".ods": "ods",
    ".csv": "csv",
    ".txt": "txt",
}
DELIMITERS = {"csv": ",", "txt": "\t"}
TEXT_ENCODING = "utf-8-sig"
_INVALID_SHEET_CHARS = re.compile(r"[\[\]:*?/\\]")


@dataclass(frozen=True)
class OutputTable:
    """一个要写入的工作表及其已解析的列选择。"""

    reader: SheetReader
    data_start_row: int
    selection: ColumnSelection


def _unique_sheet_titles(tables: Sequence[OutputTable]) -> list[str]:
    titles: list[str] = []
    used: set[str] = set()
    for table in tables:
        base = _INVALID_SHEET_CHARS.sub("_", table.reader.info.title)
        base = (base.strip() or "Sheet")[:31]
        candidate = base
        counter = 2
        while candidate.casefold() in used:
            suffix = f"_{counter}"
            candidate = base[: 31 - len(suffix)] + suffix
            counter += 1
        used.add(candidate.casefold())
        titles.append(candidate)
    return titles


def _append_table_rows(output_sheet: Any, table: OutputTable) -> int:
    written_rows = 0
    for index, row in enumerate(
        iter_extracted_rows(table.reader, table.data_start_row, table.selection)
    ):
        output_sheet.append(list(row))
        if index > 0:
            written_rows += 1
    return written_rows


def write_xlsx_file(
    path: Path,
    tables: Sequence[OutputTable],
) -> list[int]:
    """将所有表写入一个写只读工作簿，返回每个表的数据行数。"""
    if not tables:
        raise ExcelExtractionError("没有可写入的工作表。")

    output_workbook = Workbook(write_only=True)
    try:
        counts: list[int] = []
        try:
            for table, title in zip(tables, _unique_sheet_titles(tables)):
                output_sheet = output_workbook.create_sheet(title=title)
                counts.append(_append_table_rows(output_sheet, table))
        except ExcelExtractionError:
            raise
        except Exception as exc:
            raise ExcelExtractionError(
                "写入 Excel 结果失败。请检查工作表名、单元格内容和磁盘空间。"
            ) from exc

        try:
            output_workbook.save(path)
        except Exception as exc:
            raise ExcelExtractionError(
                "保存 Excel 结果文件失败。请检查输出目录权限和磁盘空间。"
            ) from exc
        return counts
    finally:
        try:
            output_workbook.close()
        except Exception:
            pass


def _all_rows(table: OutputTable) -> list[list[Any]]:
    return list(
        iter_extracted_rows(
            table.reader,
            table.data_start_row,
            table.selection,
        )
    )


def write_xls_file(
    path: Path,
    tables: Sequence[OutputTable],
) -> list[int]:
    """写入旧版 .xls，返回每个工作表的数据行数。"""
    try:
        import xlwt
    except ImportError as exc:
        raise ExcelExtractionError(
            "导出 .xls 需要安装 xlwt。请先安装项目依赖。"
        ) from exc
    if not tables:
        raise ExcelExtractionError("没有可写入的工作表。")

    try:
        output_workbook = xlwt.Workbook(encoding="utf-8")
        date_style = xlwt.easyxf(num_format_str="yyyy-mm-dd hh:mm:ss")
        counts: list[int] = []
        for table, title in zip(tables, _unique_sheet_titles(tables)):
            rows = _all_rows(table)
            if len(rows) > 65536:
                raise ExcelExtractionError(
                    f"工作表“{table.reader.info.title}”超过 .xls 的 65536 行限制。"
                )
            if rows and max(len(row) for row in rows) > 256:
                raise ExcelExtractionError(
                    f"工作表“{table.reader.info.title}”超过 .xls 的 256 列限制。"
                )
            output_sheet = output_workbook.add_sheet(title)
            for row_index, row in enumerate(rows):
                for column_index, value in enumerate(row):
                    if value is None:
                        continue
                    if isinstance(value, (date, datetime)):
                        output_sheet.write(
                            row_index,
                            column_index,
                            value,
                            date_style,
                        )
                    else:
                        output_sheet.write(row_index, column_index, value)
            counts.append(max(0, len(rows) - 1))
        output_workbook.save(str(path))
        return counts
    except ExcelExtractionError:
        raise
    except Exception as exc:
        raise ExcelExtractionError(
            "保存 .xls 文件失败。请检查工作表名、单元格内容和磁盘空间。"
        ) from exc


def _ods_cell(odf_table: Any, value: Any) -> Any:
    if value is None:
        return odf_table.TableCell()
    if isinstance(value, bool):
        cell = odf_table.TableCell(
            valuetype="boolean",
            booleanvalue="true" if value else "false",
        )
        cell.addElement(odf_table.P(text="TRUE" if value else "FALSE"))
        return cell
    if isinstance(value, (date, datetime)):
        cell = odf_table.TableCell(
            valuetype="date",
            datevalue=value.isoformat(),
        )
        cell.addElement(odf_table.P(text=str(value)))
        return cell
    if isinstance(value, (int, float)):
        cell = odf_table.TableCell(
            valuetype="float",
            value=str(value),
        )
        cell.addElement(odf_table.P(text=str(value)))
        return cell
    cell = odf_table.TableCell(valuetype="string")
    cell.addElement(odf_table.P(text=str(value)))
    return cell


def write_ods_file(
    path: Path,
    tables: Sequence[OutputTable],
) -> list[int]:
    """写入 ODS，返回每个工作表的数据行数。"""
    try:
        from odf.opendocument import OpenDocumentSpreadsheet
        from odf.table import Table, TableCell, TableRow
        from odf.text import P
    except ImportError as exc:
        raise ExcelExtractionError(
            "导出 .ods 需要安装 odfpy。请先安装项目依赖。"
        ) from exc
    if not tables:
        raise ExcelExtractionError("没有可写入的工作表。")

    from types import SimpleNamespace

    odf_cells = SimpleNamespace(TableCell=TableCell, P=P)
    try:
        document = OpenDocumentSpreadsheet()
        counts: list[int] = []
        for table, title in zip(tables, _unique_sheet_titles(tables)):
            output_table = Table(name=title)
            rows = _all_rows(table)
            for row in rows:
                output_row = TableRow()
                for value in row:
                    output_row.addElement(_ods_cell(odf_cells, value))
                output_table.addElement(output_row)
            document.spreadsheet.addElement(output_table)
            counts.append(max(0, len(rows) - 1))
        document.save(str(path))
        return counts
    except ExcelExtractionError:
        raise
    except Exception as exc:
        raise ExcelExtractionError(
            "保存 .ods 文件失败。请检查工作表名、单元格内容和磁盘空间。"
        ) from exc


def _fixed_width_text(value: Any) -> str:
    text = "" if value is None else str(value)
    return (
        text.replace("\r\n", "\n")
        .replace("\r", "\n")
        .replace("\t", "\\t")
        .replace("\n", "\\n")
    )


def _display_width(text: str) -> int:
    width = 0
    for character in text:
        if unicodedata.combining(character):
            continue
        width += 2 if unicodedata.east_asian_width(character) in {"W", "F"} else 1
    return width


def _write_fixed_width(handle: Any, rows: Sequence[Sequence[Any]]) -> None:
    text_rows = [
        [_fixed_width_text(value) for value in row]
        for row in rows
    ]
    widths = [
        max((_display_width(row[column]) for row in text_rows), default=0)
        for column in range(len(text_rows[0]) if text_rows else 0)
    ]
    for row in text_rows:
        parts = [
            cell + " " * (widths[column] - _display_width(cell))
            for column, cell in enumerate(row)
        ]
        handle.write("  ".join(parts).rstrip() + "\n")


def _write_text_rows(
    path: Path,
    rows: Sequence[Sequence[Any]],
    delimiter: str,
    encoding: str,
    fixed_width: bool,
) -> None:
    with path.open("w", encoding=encoding, newline="") as handle:
        if fixed_width:
            _write_fixed_width(handle, rows)
            return
        writer = csv.writer(
            handle,
            delimiter=delimiter,
            lineterminator="\n",
        )
        writer.writerows(rows)


def write_delimited_file(
    path: Path,
    table: OutputTable,
    delimiter: str,
    *,
    encoding: str = TEXT_ENCODING,
    fixed_width: bool = False,
) -> int:
    """将一个表写成分隔文本或固定宽度文本，返回数据行数。"""
    rows = list(
        iter_extracted_rows(
            table.reader,
            table.data_start_row,
            table.selection,
        )
    )
    try:
        _write_text_rows(path, rows, delimiter, encoding, fixed_width)
    except ExcelExtractionError:
        raise
    except Exception as exc:
        raise ExcelExtractionError(
            "写入 CSV/TXT 结果文件失败。"
            "请检查输出目录权限、磁盘空间、编码和单元格内容。"
        ) from exc
    return max(0, len(rows) - 1)


def write_delimited_tables(
    path: Path,
    tables: Sequence[OutputTable],
    delimiter: str,
    *,
    encoding: str = TEXT_ENCODING,
    fixed_width: bool = False,
    include_sheet_name: bool = False,
    sheet_header: str = "工作表",
) -> list[int]:
    """将多个表写入同一个分隔文本文件。

    include_sheet_name 为真时在首列增加来源工作表列。各表表头需要一致，
    一致性由调用方校验；这里只写入第一个表的表头一次。
    """
    if not tables:
        raise ExcelExtractionError("没有可写入的工作表。")

    output_rows: list[list[Any]] = []
    counts: list[int] = []
    for table_index, table in enumerate(tables):
        rows = list(
            iter_extracted_rows(
                table.reader,
                table.data_start_row,
                table.selection,
            )
        )
        if not rows:
            rows = [[]]
        counts.append(max(0, len(rows) - 1))
        if include_sheet_name:
            if table_index == 0:
                output_rows.append([sheet_header, *rows[0]])
            for row in rows[1:]:
                output_rows.append([table.reader.info.title, *row])
        elif table_index == 0:
            output_rows.extend(rows)
        else:
            output_rows.extend(rows[1:])

    try:
        _write_text_rows(path, output_rows, delimiter, encoding, fixed_width)
    except ExcelExtractionError:
        raise
    except Exception as exc:
        raise ExcelExtractionError(
            "写入合并 CSV/TXT 结果文件失败。"
            "请检查输出目录权限、磁盘空间、编码和单元格内容。"
        ) from exc
    return counts
