"""保留单元格样式和/或公式的 xlsx 专用写出器。"""

from __future__ import annotations

from copy import copy
from dataclasses import dataclass
import os
from pathlib import Path
import re
import tempfile
from typing import Any, Sequence
import warnings
import zipfile

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

from .errors import ExcelExtractionError
from .extractor import ColumnSelection, has_value
from .header import HeaderPlan
from .sources import SheetReader

RICH_INPUT_SUFFIXES = (".xlsx", ".xlsm")
_EMPTY_FILL = re.compile(r"<fill\s*/>|<fill>\s*</fill>")
_NO_DEFAULT_STYLE_WARNING = "Workbook contains no default style.*"


@dataclass(frozen=True)
class RichTable:
    reader: SheetReader
    header_plan: HeaderPlan
    selection: ColumnSelection


def _copy_cell_style(target: Any, source: Any) -> None:
    if not source.has_style:
        return
    target.font = copy(source.font)
    target.fill = copy(source.fill)
    target.border = copy(source.border)
    target.alignment = copy(source.alignment)
    target.number_format = source.number_format
    target.protection = copy(source.protection)


def _copy_with_compatible_styles(source_path: Path) -> Path:
    """复制工作簿并把空 <fill/> 换成 openpyxl 可解析的“无填充”。"""
    handle, name = tempfile.mkstemp(
        prefix="excel-extract-style-",
        suffix=source_path.suffix,
    )
    os.close(handle)
    target = Path(name)
    try:
        with zipfile.ZipFile(source_path, "r") as source_zip:
            with zipfile.ZipFile(
                target,
                "w",
                zipfile.ZIP_DEFLATED,
            ) as target_zip:
                for item in source_zip.infolist():
                    data = source_zip.read(item.filename)
                    if item.filename == "xl/styles.xml":
                        text = data.decode("utf-8")
                        compatible = _EMPTY_FILL.sub(
                            '<fill><patternFill patternType="none"/></fill>',
                            text,
                        )
                        if compatible != text:
                            data = compatible.encode("utf-8")
                    target_zip.writestr(item, data)
        return target
    except Exception:
        try:
            target.unlink()
        except OSError:
            pass
        raise


def _load_source_workbook(
    source_path: Path,
    *,
    keep_formulas: bool,
) -> tuple[Any, Path | None]:
    def load(path: Path) -> Any:
        with warnings.catch_warnings():
            warnings.filterwarnings(
                "ignore",
                message=_NO_DEFAULT_STYLE_WARNING,
                category=UserWarning,
            )
            return load_workbook(
                filename=path,
                read_only=False,
                data_only=not keep_formulas,
                keep_links=False,
            )

    try:
        return load(source_path), None
    except Exception as first_error:
        compatible_path = None
        try:
            compatible_path = _copy_with_compatible_styles(source_path)
            return load(compatible_path), compatible_path
        except Exception:
            if compatible_path is not None:
                try:
                    compatible_path.unlink()
                except OSError:
                    pass
            raise ExcelExtractionError(
                "无法解析源文件的样式或公式信息；该文件可能由其他工具生成。"
                "可改用普通只读提取。"
            ) from first_error


def write_rich_xlsx_file(
    path: Path,
    source_path: Path,
    tables: Sequence[RichTable],
    *,
    preserve_styles: bool,
    keep_formulas: bool,
) -> list[int]:
    """按所选列构造新的 xlsx，可选择复制样式和保留公式文本。"""
    if not tables:
        raise ExcelExtractionError("没有可写入的工作表。")

    source_workbook = None
    output_workbook = None
    source_copy: Path | None = None
    try:
        source_workbook, source_copy = _load_source_workbook(
            source_path,
            keep_formulas=keep_formulas,
        )
        output_workbook = Workbook()
        default_sheet = output_workbook.active
        output_workbook.remove(default_sheet)

        counts: list[int] = []
        for table in tables:
            source_worksheet = source_workbook[table.reader.info.title]
            output_worksheet = output_workbook.create_sheet(
                title=table.reader.info.title
            )
            selection = table.selection
            header_plan = table.header_plan

            if preserve_styles:
                style_row = header_plan.end_row
                for output_column, source_column in enumerate(
                    selection.indices,
                    start=1,
                ):
                    source_cell = source_worksheet.cell(
                        row=style_row,
                        column=source_column,
                    )
                    target_cell = output_worksheet.cell(
                        row=1,
                        column=output_column,
                    )
                    _copy_cell_style(target_cell, source_cell)
                    source_letter = get_column_letter(source_column)
                    target_letter = get_column_letter(output_column)
                    dimension = source_worksheet.column_dimensions[source_letter]
                    if dimension.width is not None:
                        output_worksheet.column_dimensions[target_letter].width = (
                            dimension.width
                        )
                header_height = source_worksheet.row_dimensions[style_row].height
                if header_height is not None:
                    output_worksheet.row_dimensions[1].height = header_height
            for output_column, header_value in enumerate(
                selection.headers,
                start=1,
            ):
                output_worksheet.cell(
                    row=1,
                    column=output_column,
                    value=header_value,
                )

            if not preserve_styles and keep_formulas:
                # 仍需保留公式文本时已经用 data_only=False 打开；样式为空。
                pass

            data_start = header_plan.data_start_row
            last_source_row = source_worksheet.max_row
            pending_blank_rows: list[int] = []
            output_row = 2
            written_rows = 0
            for source_row in range(data_start, last_source_row + 1):
                selected_values = [
                    source_worksheet.cell(
                        row=source_row,
                        column=source_column,
                    ).value
                    for source_column in selection.indices
                ]
                if any(has_value(value) for value in selected_values):
                    for blank_source_row in pending_blank_rows:
                        if preserve_styles:
                            height = source_worksheet.row_dimensions[
                                blank_source_row
                            ].height
                            if height is not None:
                                output_worksheet.row_dimensions[
                                    output_row
                                ].height = height
                        output_row += 1
                    pending_blank_rows.clear()

                    if preserve_styles:
                        height = source_worksheet.row_dimensions[source_row].height
                        if height is not None:
                            output_worksheet.row_dimensions[
                                output_row
                            ].height = height
                    for output_column, source_column in enumerate(
                        selection.indices,
                        start=1,
                    ):
                        source_cell = source_worksheet.cell(
                            row=source_row,
                            column=source_column,
                        )
                        target_cell = output_worksheet.cell(
                            row=output_row,
                            column=output_column,
                            value=source_cell.value,
                        )
                        if preserve_styles:
                            _copy_cell_style(target_cell, source_cell)
                    output_row += 1
                    written_rows += 1
                else:
                    pending_blank_rows.append(source_row)
            counts.append(written_rows)

        output_workbook.save(path)
        return counts
    except ExcelExtractionError:
        raise
    except Exception as exc:
        raise ExcelExtractionError(
            "写入保留样式/公式的 .xlsx 失败。"
            "请检查源文件、输出目录权限和单元格内容。"
        ) from exc
    finally:
        if source_workbook is not None:
            try:
                source_workbook.close()
            except Exception:
                pass
        if output_workbook is not None:
            try:
                output_workbook.close()
            except Exception:
                pass
        if source_copy is not None:
            try:
                source_copy.unlink()
            except OSError:
                pass
