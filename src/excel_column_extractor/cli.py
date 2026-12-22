"""命令行入口。"""

from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path
from typing import Any, Sequence

from . import __version__
from .errors import ExcelExtractionError
from .extractor import display_header
from .header import HeaderOptions, build_header_plan
from .output import FORMAT_SUFFIXES, OUTPUT_FORMATS, TABULAR_FORMATS
from .service import (
    ExtractionRequest,
    ExtractionResult,
    run_extraction,
)
from .sources import (
    InputSource,
    SheetInfo,
    default_visible_sheet,
    find_sheet_by_index,
    find_sheet_by_name,
    open_source,
    select_all_sheets,
    validate_input_path,
)

EPILOG = """示例：
  excel-extract 员工表.xlsx
  excel-extract 员工表.xlsx --columns 姓名 部门 --output 结果.xlsx
  excel-extract 员工表.xlsx --columns 姓名 '#3' --output 结果.csv
  excel-extract 员工表.xlsx --auto-header --header-rows 2 --fill-merged-headers
  excel-extract 员工表.xlsx --format txt --fixed-width --output 结果.txt
  excel-extract 员工表.xlsx --all-sheets --format xlsx --output 汇总结果.xlsx
  excel-extract 员工表.xlsx --all-sheets --sheet-output separate --format xlsx --output 导出目录
  excel-extract 员工表.xlsx --all-sheets --sheet-output merge --format csv --output 合并.csv
  excel-extract 旧表.xls --sheet 汇总 --auto-header --list-columns
  excel-extract 数据.csv --format xlsx
  excel-extract 样式.xlsx --preserve-styles --keep-formulas

图形界面：excel-extract-gui

在 Windows PowerShell 中，请给 # 开头的参数加引号。
"""


def _positive_int(value: str) -> int:
    try:
        number = int(value)
    except ValueError as exc:
        raise argparse.ArgumentTypeError("必须是正整数") from exc
    if number < 1:
        raise argparse.ArgumentTypeError("必须是从 1 开始的整数")
    return number


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="excel-extract",
        description=(
            "按表头从 Excel/CSV/ODS 提取列，输出为 xlsx、xls、ods、csv 或 txt。"
        ),
        epilog=EPILOG,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "input",
        type=Path,
        help="输入的 .xlsx、.xlsm、.xlsb、.xls、.ods 或 .csv 文件路径",
    )
    parser.add_argument(
        "-c",
        "--columns",
        nargs="+",
        metavar="列名|#N",
        help=(
            "按列名或 #N 列号提取，输出顺序与给出顺序一致；"
            "省略时提取所有表头非空的列"
        ),
    )

    worksheet_group = parser.add_mutually_exclusive_group()
    worksheet_group.add_argument(
        "-s",
        "--sheet",
        metavar="NAME",
        help="工作表名称，不区分大小写；默认第一个可见工作表",
    )
    worksheet_group.add_argument(
        "--sheet-index",
        type=_positive_int,
        metavar="N",
        help="从 1 开始的工作表序号",
    )
    worksheet_group.add_argument(
        "--all-sheets",
        action="store_true",
        help=(
            "处理所有可见工作表；具体合并或拆分由 --sheet-output 决定"
        ),
    )

    parser.add_argument(
        "--include-hidden",
        action="store_true",
        help="与 --all-sheets 配合，包含隐藏工作表",
    )
    parser.add_argument(
        "-r",
        "--header-row",
        type=_positive_int,
        default=None,
        metavar="N",
        help="表头起始行号，默认 1；与 --auto-header 互斥",
    )
    parser.add_argument(
        "--auto-header",
        action="store_true",
        help="自动寻找表头起始行（默认单行表头，可配合 --header-rows）",
    )
    parser.add_argument(
        "--header-rows",
        type=_positive_int,
        default=1,
        metavar="N",
        help="表头占用行数，默认 1；多行时列名按分隔符拼接",
    )
    parser.add_argument(
        "--fill-merged-headers",
        action="store_true",
        help="将合并表头单元格的内容填充到其覆盖的列",
    )
    parser.add_argument(
        "--header-separator",
        default=" / ",
        metavar="TEXT",
        help="多行表头拼接分隔符，默认“ / ”",
    )
    parser.add_argument(
        "-f",
        "--format",
        dest="output_format",
        choices=OUTPUT_FORMATS,
        metavar="FORMAT",
        help=(
            "输出格式：xlsx、xls、ods、csv 或 txt。"
            "省略时按 --output 后缀推断，没有 --output 时默认为 xlsx"
        ),
    )
    parser.add_argument(
        "--sheet-output",
        choices=("auto", "merge", "separate"),
        default="auto",
        help=(
            "多工作表输出方式：auto（xlsx 合并，CSV/TXT 拆分）、"
            "merge（合并为一个文件）或 separate（每表一个文件）"
        ),
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        metavar="PATH",
        help=(
            "输出路径。合并/单工作表时为文件；拆分多文件时为目录。"
            "省略时写入源文件同目录"
        ),
    )
    parser.add_argument(
        "--csv-encoding",
        metavar="ENCODING",
        help="CSV 输入编码；默认自动识别 UTF-8/BOM/GB18030/UTF-16",
    )
    parser.add_argument(
        "--csv-delimiter",
        metavar="DELIMITER",
        help=(
            "CSV 输入分隔符：auto、comma、semicolon、tab、pipe，或单个字符"
        ),
    )
    parser.add_argument(
        "--output-encoding",
        default="utf-8-sig",
        metavar="ENCODING",
        help="CSV/TXT 输出编码，默认 utf-8-sig",
    )
    parser.add_argument(
        "--output-delimiter",
        metavar="DELIMITER",
        help=(
            "CSV/TXT 输出分隔符：comma、semicolon、tab、pipe，或单个字符；"
            "默认 CSV 为逗号、TXT 为制表符"
        ),
    )
    parser.add_argument(
        "--fixed-width",
        action="store_true",
        help="TXT 使用固定宽度列对齐输出（替换默认的制表符分隔）",
    )
    parser.add_argument(
        "--preserve-styles",
        action="store_true",
        help=(
            "保留单元格字体/填充/边框/数字格式、列宽和行高"
            "（仅 .xlsx/.xlsm 输入，输出 .xlsx；不保留图片/图表/合并区域）"
        ),
    )
    parser.add_argument(
        "--keep-formulas",
        action="store_true",
        help=(
            "保留公式文本而不是缓存结果（仅 .xlsx/.xlsm 输入，"
            "输出 .xlsx；不重算公式）"
        ),
    )
    parser.add_argument(
        "--list-columns",
        action="store_true",
        help=(
            "只显示列号和列名，不生成结果文件；不能与 --columns、"
            "--output、--force 或 --format 同时使用"
        ),
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="覆盖已存在的输出文件",
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"%(prog)s {__version__}",
    )
    return parser


def _validate_mode(parser: argparse.ArgumentParser, args: argparse.Namespace) -> None:
    if args.include_hidden and not args.all_sheets:
        parser.error("--include-hidden 只能与 --all-sheets 同时使用。")
    if args.auto_header and args.header_row is not None:
        parser.error("--auto-header 与 --header-row 不能同时使用。")
    if args.list_columns and (
        args.columns is not None
        or args.output is not None
        or args.force
        or args.output_format is not None
    ):
        parser.error(
            "--list-columns 不能与 --columns、--output、--force 或 "
            "--format 同时使用。"
        )


def _select_sheets(
    source: InputSource,
    args: argparse.Namespace,
) -> tuple[SheetInfo, ...]:
    sheets = source.sheets()
    if not sheets:
        raise ExcelExtractionError("输入文件中没有可处理的工作表。")
    if args.all_sheets:
        return select_all_sheets(sheets, include_hidden=args.include_hidden)
    if args.sheet_index is not None:
        return (find_sheet_by_index(sheets, args.sheet_index),)
    if args.sheet is not None:
        return (find_sheet_by_name(sheets, args.sheet),)
    return (default_visible_sheet(sheets),)


def _header_options(args: argparse.Namespace) -> HeaderOptions:
    return HeaderOptions(
        auto=args.auto_header,
        header_row=args.header_row if args.header_row is not None else 1,
        header_rows=args.header_rows,
        fill_merged=args.fill_merged_headers,
        separator=args.header_separator,
    )


def _print_columns(sheet_title: str, header_plan: Any) -> None:
    if header_plan.start_row == header_plan.end_row:
        row_text = f"{header_plan.start_row}"
    else:
        row_text = f"{header_plan.start_row}-{header_plan.end_row}"
    print(f"工作表：{sheet_title}（表头第 {row_text} 行）")
    if not header_plan.headers:
        print("（空工作表）")
        return
    print("列号\t列名")
    for index, value in enumerate(header_plan.headers, start=1):
        print(f"{index}\t{display_header(value)}")


def _list_columns(
    source: InputSource,
    sheets: Sequence[SheetInfo],
    header_options: HeaderOptions,
) -> None:
    for index, info in enumerate(sheets):
        if index:
            print()
        reader = source.get_sheet(info)
        if not reader.rows or reader.total_columns <= 0:
            print(f"工作表：{info.title}（空工作表）")
            continue
        header_plan = build_header_plan(reader, header_options)
        _print_columns(info.title, header_plan)


def _resolve_output_format(
    requested: str | None,
    output: Path | None,
) -> str:
    if requested is not None:
        output_format = requested
    elif output is None:
        output_format = "xlsx"
    else:
        output_format = FORMAT_SUFFIXES.get(output.suffix.lower())
        if output_format is None:
            raise ExcelExtractionError(
                "无法从输出路径推断输出格式。"
                "请使用 --format xlsx、xls、ods、csv 或 txt。"
            )

    if output is not None:
        suffix_format = FORMAT_SUFFIXES.get(output.suffix.lower())
        if (
            suffix_format is not None
            and suffix_format != output_format
            and not (output.exists() and output.is_dir())
        ):
            raise ExcelExtractionError(
                f"输出文件扩展名与 --format {output_format} 不一致：{output}"
            )
    return output_format


def _report_result(
    result: ExtractionResult,
    single_sheet: bool,
    output_format: str,
) -> int:
    failures = 0
    successes = 0
    skipped = 0
    multiple_files = len(result.output_paths) > 1

    for outcome in result.outcomes:
        if outcome.status == "success":
            successes += 1
            if single_sheet and outcome.output_paths:
                print(
                    f"已提取 {outcome.columns} 列，"
                    f"写入 {outcome.rows} 行数据：{outcome.output_paths[0]}"
                )
            elif output_format in TABULAR_FORMATS and not multiple_files:
                print(
                    f"工作表“{outcome.sheet_name}”："
                    f"提取 {outcome.columns} 列，写入 {outcome.rows} 行数据"
                )
            elif outcome.output_paths:
                print(
                    f"工作表“{outcome.sheet_name}”："
                    f"提取 {outcome.columns} 列，写入 {outcome.rows} 行数据"
                    f" → {outcome.output_paths[0]}"
                )
        elif outcome.status == "skipped":
            skipped += 1
            print(f"跳过工作表“{outcome.sheet_name}”：{outcome.message}")
        else:
            failures += 1
            if single_sheet:
                print(f"错误：{outcome.message}", file=sys.stderr)
            else:
                print(
                    f"错误：工作表“{outcome.sheet_name}”：{outcome.message}",
                    file=sys.stderr,
                )

    if (
        output_format in TABULAR_FORMATS
        and not single_sheet
        and len(result.output_paths) == 1
    ):
        print(f"已生成工作簿：{result.output_paths[0]}")

    if successes == 0:
        if not single_sheet:
            print("错误：没有提取到任何工作表。", file=sys.stderr)
        return 1
    return 1 if failures else 0


def _run(args: argparse.Namespace, parser: argparse.ArgumentParser) -> int:
    _validate_mode(parser, args)

    source_path = args.input.expanduser()
    validate_input_path(source_path)
    header_options = _header_options(args)

    with open_source(
        source_path,
        csv_encoding=args.csv_encoding,
        csv_delimiter=args.csv_delimiter,
    ) as source:
        sheets = _select_sheets(source, args)
        if args.list_columns:
            _list_columns(source, sheets, header_options)
            return 0
        sheet_names = tuple(info.title for info in sheets)

    output = args.output.expanduser() if args.output is not None else None
    output_format = _resolve_output_format(args.output_format, output)
    request = ExtractionRequest(
        input_path=source_path,
        sheet_names=sheet_names,
        header=header_options,
        selectors=tuple(args.columns) if args.columns is not None else None,
        output_format=output_format,
        output=output,
        force=args.force,
        csv_encoding=args.csv_encoding,
        csv_delimiter=args.csv_delimiter,
        output_encoding=args.output_encoding,
        output_delimiter=args.output_delimiter,
        fixed_width=args.fixed_width,
        sheet_output=args.sheet_output,
        preserve_styles=args.preserve_styles,
        keep_formulas=args.keep_formulas,
    )
    result = run_extraction(request)
    return _report_result(
        result,
        single_sheet=len(sheet_names) == 1,
        output_format=output_format,
    )


def main(argv: Sequence[str] | None = None) -> int:
    parser = _build_parser()
    args = parser.parse_args(argv)
    try:
        return _run(args, parser)
    except ExcelExtractionError as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("已取消。", file=sys.stderr)
        return 130
    except Exception:
        if os.environ.get("EXCEL_EXTRACTOR_DEBUG") == "1":
            raise
        print(
            "错误：处理失败。请确认输入文件可读、输出目录可写；"
            "如需排查，可设置环境变量 EXCEL_EXTRACTOR_DEBUG=1 后重试。",
            file=sys.stderr,
        )
        return 1
