"""提取服务层：供命令行和图形界面共用。"""

from __future__ import annotations

import codecs
import os
import re
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Mapping, Sequence

from .errors import ExcelExtractionError
from .extractor import (
    ColumnSelection,
    has_named_headers,
    normalize_header,
    plan_columns,
)
from .header import HeaderOptions, HeaderPlan, build_header_plan
from .output import (
    DELIMITERS,
    OUTPUT_FORMATS,
    TABULAR_FORMATS,
    OutputTable,
    write_delimited_file,
    write_delimited_tables,
    write_ods_file,
    write_xls_file,
    write_xlsx_file,
)
from .rich_output import (
    RICH_INPUT_SUFFIXES,
    RichTable,
    write_rich_xlsx_file,
)
from .sources import (
    SheetInfo,
    SheetReader,
    find_sheet_by_name,
    open_source,
)

_INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


@dataclass(frozen=True)
class ExtractionRequest:
    """一次提取请求。"""

    input_path: Path
    sheet_names: tuple[str, ...]
    header: HeaderOptions = HeaderOptions()
    selectors: tuple[str, ...] | None = None
    selectors_by_sheet: Mapping[str, tuple[str, ...] | None] | None = None
    output_format: str = "xlsx"
    output: Path | None = None
    force: bool = False
    csv_encoding: str | None = None
    csv_delimiter: str | None = None
    output_encoding: str = "utf-8-sig"
    output_delimiter: str | None = None
    fixed_width: bool = False
    sheet_output: str = "auto"
    preserve_styles: bool = False
    keep_formulas: bool = False


@dataclass(frozen=True)
class SheetOutcome:
    """单个工作表的处理结果。status 为 success / skipped / error。"""

    sheet_name: str
    status: str
    message: str = ""
    columns: int = 0
    rows: int = 0
    output_paths: tuple[Path, ...] = ()


@dataclass(frozen=True)
class ExtractionResult:
    outcomes: tuple[SheetOutcome, ...]
    output_paths: tuple[Path, ...]

    @property
    def has_errors(self) -> bool:
        return any(outcome.status == "error" for outcome in self.outcomes)

    @property
    def has_success(self) -> bool:
        return any(outcome.status == "success" for outcome in self.outcomes)


@dataclass(frozen=True)
class _PlannedSheet:
    info: SheetInfo
    reader: SheetReader
    header_plan: HeaderPlan
    selection: ColumnSelection


def inspect_sheets(path: Path) -> tuple[SheetInfo, ...]:
    """返回输入文件中的全部工作表信息（含隐藏工作表）。"""
    with open_source(path) as source:
        return source.sheets()


def inspect_header(
    path: Path,
    sheet_name: str,
    header: HeaderOptions,
) -> HeaderPlan:
    """按表头选项读取指定工作表的表头信息。"""
    with open_source(path) as source:
        sheets = source.sheets()
        info = find_sheet_by_name(sheets, sheet_name)
        reader = source.get_sheet(info)
        return build_header_plan(reader, header)


def resolve_sheet_output_mode(
    output_format: str,
    sheet_count: int,
    requested: str,
) -> str:
    """解析多工作表输出方式；单表始终返回 single。"""
    if requested not in {"auto", "merge", "separate"}:
        raise ExcelExtractionError(
            "工作表输出方式必须是 auto、merge 或 separate。"
        )
    if sheet_count <= 1:
        return "single"
    if requested == "auto":
        return "merge" if output_format in TABULAR_FORMATS else "separate"
    return requested


def default_output_target(
    input_path: Path,
    output_format: str,
    sheet_count: int,
    output_dir: Path | None = None,
    sheet_output: str = "auto",
) -> Path:
    """计算默认输出目标；拆分为多文件时返回目录。"""
    if output_format not in OUTPUT_FORMATS:
        raise ExcelExtractionError(f"不支持的输出格式：{output_format}")
    mode = resolve_sheet_output_mode(
        output_format,
        sheet_count,
        sheet_output,
    )
    directory = output_dir if output_dir is not None else input_path.parent
    if mode in {"single", "merge"}:
        return directory / f"{input_path.stem}_columns.{output_format}"
    return directory


def _same_file(source: Path, target: Path) -> bool:
    try:
        if source.exists() and target.exists():
            return os.path.samefile(source, target)
    except OSError:
        pass
    return os.path.normcase(os.path.abspath(source)) == os.path.normcase(
        os.path.abspath(target)
    )


def _validate_output_file(
    source: Path,
    target: Path,
    output_format: str,
    force: bool,
) -> None:
    if _same_file(source, target):
        raise ExcelExtractionError("输出路径不能与源文件相同，以免修改源文件。")
    expected_suffix = f".{output_format}"
    if target.suffix.lower() != expected_suffix:
        raise ExcelExtractionError(
            f"输出文件必须使用 {expected_suffix} 扩展名：{target}"
        )
    if not target.parent.exists():
        raise ExcelExtractionError(f"输出目录不存在：{target.parent}")
    if not target.parent.is_dir():
        raise ExcelExtractionError(f"输出目录不是文件夹：{target.parent}")
    if target.exists():
        if target.is_dir():
            raise ExcelExtractionError(f"输出路径是一个文件夹：{target}")
        if not force:
            raise ExcelExtractionError(
                f"输出文件已存在：{target}。如需覆盖，请加 --force。"
            )


def _validate_output_directory(source: Path, directory: Path) -> None:
    if _same_file(source, directory):
        raise ExcelExtractionError("输出路径不能与源文件相同，以免修改源文件。")
    if not directory.exists():
        raise ExcelExtractionError(f"输出目录不存在：{directory}")
    if not directory.is_dir():
        raise ExcelExtractionError(
            f"批量 CSV/TXT 模式的输出路径必须是文件夹：{directory}"
        )


def _sanitize_filename_part(value: str) -> str:
    cleaned = _INVALID_FILENAME_CHARS.sub("_", value).strip(" .")[:80]
    return cleaned.rstrip(" .") or "Sheet"


def _batch_targets(
    directory: Path,
    input_stem: str,
    output_format: str,
    sheet_titles: Sequence[str],
) -> list[Path]:
    targets: list[Path] = []
    used_names: set[str] = set()
    for title in sheet_titles:
        part = _sanitize_filename_part(title)
        base = f"{input_stem}_{part}_columns"
        candidate = f"{base}.{output_format}"
        counter = 2
        while candidate.casefold() in used_names:
            candidate = f"{base}_{counter}.{output_format}"
            counter += 1
        used_names.add(candidate.casefold())
        targets.append(directory / candidate)
    return targets


def _temporary_path(target: Path) -> Path:
    try:
        descriptor, name = tempfile.mkstemp(
            prefix=f".{target.stem}.",
            suffix=target.suffix,
            dir=target.parent,
        )
    except OSError as exc:
        raise ExcelExtractionError(
            f"无法在输出目录创建临时文件：{target.parent}"
        ) from exc
    os.close(descriptor)
    return Path(name)


def _publish_file(temporary: Path, target: Path, force: bool) -> None:
    if not force and target.exists():
        raise ExcelExtractionError(
            f"输出文件已存在：{target}。如需覆盖，请加 --force。"
        )
    os.replace(temporary, target)


def _write_tabular_atomic(
    target: Path,
    tables: Sequence[OutputTable],
    output_format: str,
    force: bool,
) -> list[int]:
    temporary: Path | None = _temporary_path(target)
    try:
        if output_format == "xlsx":
            counts = write_xlsx_file(temporary, tables)
        elif output_format == "xls":
            counts = write_xls_file(temporary, tables)
        elif output_format == "ods":
            counts = write_ods_file(temporary, tables)
        else:
            raise ExcelExtractionError(
                f"不支持的表格输出格式：{output_format}"
            )
        _publish_file(temporary, target, force)
        temporary = None
        return counts
    except ExcelExtractionError:
        raise
    except OSError as exc:
        raise ExcelExtractionError(
            f"无法保存结果文件：{target}。"
            "请检查输出目录权限以及文件是否被占用。"
        ) from exc
    finally:
        if temporary is not None:
            try:
                temporary.unlink()
            except OSError:
                pass


def _write_delimited_atomic(
    jobs: Sequence[tuple[Path, OutputTable]],
    output_format: str,
    force: bool,
    *,
    encoding: str,
    delimiter: str,
    fixed_width: bool,
) -> list[int]:
    staged: list[tuple[Path, Path, int]] = []
    try:
        try:
            for target, table in jobs:
                temporary = _temporary_path(target)
                count = write_delimited_file(
                    temporary,
                    table,
                    delimiter,
                    encoding=encoding,
                    fixed_width=fixed_width,
                )
                staged.append((temporary, target, count))
        except ExcelExtractionError:
            raise
        except OSError as exc:
            raise ExcelExtractionError(
                "保存 CSV/TXT 结果文件失败。"
                "请检查输出目录权限以及文件是否被占用。"
            ) from exc

        resolved_counts: list[int] = []
        for temporary, target, count in staged:
            _publish_file(temporary, target, force)
            resolved_counts.append(count)
        return resolved_counts
    finally:
        for temporary, _, _ in staged:
            if temporary.exists():
                try:
                    temporary.unlink()
                except OSError:
                    pass


def _normalized_headers(selection: ColumnSelection) -> tuple[str | None, ...]:
    return tuple(normalize_header(value) for value in selection.headers)


def _source_sheet_header(selection: ColumnSelection) -> str:
    existing = {
        name
        for name in _normalized_headers(selection)
        if name is not None
    }
    candidate = "工作表"
    counter = 2
    while candidate in existing:
        candidate = f"工作表_{counter}"
        counter += 1
    return candidate


def _write_rich_xlsx_atomic(
    target: Path,
    source_path: Path,
    tables: Sequence[RichTable],
    *,
    preserve_styles: bool,
    keep_formulas: bool,
    force: bool,
) -> list[int]:
    temporary: Path | None = _temporary_path(target)
    try:
        counts = write_rich_xlsx_file(
            temporary,
            source_path,
            tables,
            preserve_styles=preserve_styles,
            keep_formulas=keep_formulas,
        )
        _publish_file(temporary, target, force)
        temporary = None
        return counts
    except ExcelExtractionError:
        raise
    except OSError as exc:
        raise ExcelExtractionError(
            f"无法保存结果文件：{target}。"
            "请检查输出目录权限以及文件是否被占用。"
        ) from exc
    finally:
        if temporary is not None:
            try:
                temporary.unlink()
            except OSError:
                pass


def _write_merged_delimited_atomic(
    target: Path,
    tables: Sequence[OutputTable],
    delimiter: str,
    *,
    encoding: str,
    fixed_width: bool,
    sheet_header: str,
    force: bool,
) -> list[int]:
    temporary: Path | None = _temporary_path(target)
    try:
        counts = write_delimited_tables(
            temporary,
            tables,
            delimiter,
            encoding=encoding,
            fixed_width=fixed_width,
            include_sheet_name=True,
            sheet_header=sheet_header,
        )
        _publish_file(temporary, target, force)
        temporary = None
        return counts
    except ExcelExtractionError:
        raise
    except OSError as exc:
        raise ExcelExtractionError(
            f"无法保存结果文件：{target}。"
            "请检查输出目录权限以及文件是否被占用。"
        ) from exc
    finally:
        if temporary is not None:
            try:
                temporary.unlink()
            except OSError:
                pass


def _resolve_delimiter(value: str | None, output_format: str) -> str:
    if value is None:
        return DELIMITERS[output_format]
    if value in {"tab", "\\t"}:
        return "\t"
    if value in {"comma", ","}:
        return ","
    if value in {"semicolon", ";"}:
        return ";"
    if value in {"pipe", "|"}:
        return "|"
    if len(value) == 1 and value not in {"\n", "\r", '"'}:
        return value
    raise ExcelExtractionError(
        "输出分隔符必须是一个字符，或 comma/semicolon/tab/pipe。"
    )


def _error_outcome(sheet_name: str, exc: Exception) -> SheetOutcome:
    return SheetOutcome(
        sheet_name=sheet_name,
        status="error",
        message=str(exc),
    )


def _finalize_result(
    selected_infos: Sequence[SheetInfo],
    pending_outcomes: Mapping[str, SheetOutcome],
    success_outcomes: Mapping[str, SheetOutcome],
    output_paths: tuple[Path, ...],
) -> ExtractionResult:
    outcomes: list[SheetOutcome] = []
    for info in selected_infos:
        if info.title in pending_outcomes:
            outcomes.append(pending_outcomes[info.title])
        else:
            outcomes.append(success_outcomes[info.title])
    return ExtractionResult(
        outcomes=tuple(outcomes),
        output_paths=output_paths,
    )


def run_extraction(request: ExtractionRequest) -> ExtractionResult:
    """执行一次或一批提取，返回每个工作表的结果和最终输出路径。"""
    if not request.sheet_names:
        raise ExcelExtractionError("没有选择工作表。")
    if len(set(request.sheet_names)) != len(request.sheet_names):
        raise ExcelExtractionError("工作表选择中存在重复项。")
    if request.output_format not in OUTPUT_FORMATS:
        raise ExcelExtractionError(
            f"不支持的输出格式：{request.output_format}"
        )
    if request.sheet_output not in {"auto", "merge", "separate"}:
        raise ExcelExtractionError(
            "工作表输出方式必须是 auto、merge 或 separate。"
        )
    if request.fixed_width and request.output_format != "txt":
        raise ExcelExtractionError("固定宽度输出仅适用于 TXT 格式。")
    if request.preserve_styles or request.keep_formulas:
        if request.input_path.suffix.lower() not in RICH_INPUT_SUFFIXES:
            raise ExcelExtractionError(
                "保留样式/公式模式仅支持 .xlsx 和 .xlsm 输入。"
            )
        if request.output_format != "xlsx":
            raise ExcelExtractionError(
                "保留样式/公式模式仅支持输出 .xlsx。"
            )
    if request.output_format in {"csv", "txt"}:
        try:
            codecs.lookup(request.output_encoding)
        except LookupError as exc:
            raise ExcelExtractionError(
                f"不支持的输出编码：{request.output_encoding}"
            ) from exc

    with open_source(
        request.input_path,
        csv_encoding=request.csv_encoding,
        csv_delimiter=request.csv_delimiter,
    ) as source:
        available_sheets = source.sheets()
        if not available_sheets:
            raise ExcelExtractionError("输入文件中没有可处理的工作表。")

        selected_infos: list[SheetInfo] = []
        seen_titles: set[str] = set()
        for requested_name in request.sheet_names:
            info = find_sheet_by_name(available_sheets, requested_name)
            if info.title in seen_titles:
                raise ExcelExtractionError("工作表选择中存在重复项。")
            seen_titles.add(info.title)
            selected_infos.append(info)

        multi_sheet = len(selected_infos) > 1
        pending_outcomes: dict[str, SheetOutcome] = {}
        planned: list[_PlannedSheet] = []

        for info in selected_infos:
            try:
                selectors = request.selectors
                if (
                    request.selectors_by_sheet is not None
                    and info.title in request.selectors_by_sheet
                ):
                    selectors = request.selectors_by_sheet[info.title]

                reader = source.get_sheet(info)
                if (
                    selectors is None
                    and multi_sheet
                    and (not reader.rows or reader.total_columns <= 0)
                ):
                    pending_outcomes[info.title] = SheetOutcome(
                        sheet_name=info.title,
                        status="skipped",
                        message="没有非空表头，已跳过。",
                    )
                    continue
                header_plan = build_header_plan(reader, request.header)
                headers = header_plan.headers

                if (
                    selectors is None
                    and multi_sheet
                    and (not headers or not has_named_headers(headers))
                ):
                    pending_outcomes[info.title] = SheetOutcome(
                        sheet_name=info.title,
                        status="skipped",
                        message="没有非空表头，已跳过。",
                    )
                    continue

                selection = plan_columns(headers, selectors)
                planned.append(
                    _PlannedSheet(info, reader, header_plan, selection)
                )
            except ExcelExtractionError as exc:
                pending_outcomes[info.title] = _error_outcome(info.title, exc)

        if not planned:
            return ExtractionResult(
                outcomes=tuple(
                    pending_outcomes[info.title]
                    for info in selected_infos
                    if info.title in pending_outcomes
                ),
                output_paths=(),
            )

        mode = resolve_sheet_output_mode(
            request.output_format,
            len(selected_infos),
            request.sheet_output,
        )
        delimiter = (
            _resolve_delimiter(request.output_delimiter, request.output_format)
            if request.output_format in {"csv", "txt"}
            else None
        )

        if request.preserve_styles or request.keep_formulas:
            rich_tables = [
                RichTable(
                    reader=item.reader,
                    header_plan=item.header_plan,
                    selection=item.selection,
                )
                for item in planned
            ]
            if mode == "separate":
                output_dir = (
                    request.output
                    if request.output is not None
                    else request.input_path.parent
                )
                _validate_output_directory(request.input_path, output_dir)
                titles = [item.info.title for item in planned]
                targets = _batch_targets(
                    output_dir,
                    request.input_path.stem,
                    "xlsx",
                    titles,
                )
                for target in targets:
                    _validate_output_file(
                        request.input_path,
                        target,
                        "xlsx",
                        request.force,
                    )
                counts: list[int] = []
                for target, rich_table in zip(targets, rich_tables):
                    counts.extend(
                        _write_rich_xlsx_atomic(
                            target,
                            request.input_path,
                            [rich_table],
                            preserve_styles=request.preserve_styles,
                            keep_formulas=request.keep_formulas,
                            force=request.force,
                        )
                    )
                success_outcomes = {
                    item.info.title: SheetOutcome(
                        sheet_name=item.info.title,
                        status="success",
                        columns=len(item.selection.indices),
                        rows=count,
                        output_paths=(target,),
                    )
                    for item, target, count in zip(planned, targets, counts)
                }
                all_output_paths = tuple(targets)
            else:
                target = (
                    request.output
                    if request.output is not None
                    else default_output_target(
                        request.input_path,
                        "xlsx",
                        len(selected_infos),
                        sheet_output=request.sheet_output,
                    )
                )
                _validate_output_file(
                    request.input_path,
                    target,
                    "xlsx",
                    request.force,
                )
                counts = _write_rich_xlsx_atomic(
                    target,
                    request.input_path,
                    rich_tables,
                    preserve_styles=request.preserve_styles,
                    keep_formulas=request.keep_formulas,
                    force=request.force,
                )
                success_outcomes = {
                    item.info.title: SheetOutcome(
                        sheet_name=item.info.title,
                        status="success",
                        columns=len(item.selection.indices),
                        rows=count,
                        output_paths=(target,),
                    )
                    for item, count in zip(planned, counts)
                }
                all_output_paths = (target,)
            return _finalize_result(
                selected_infos,
                pending_outcomes,
                success_outcomes,
                all_output_paths,
            )

        if request.output_format in TABULAR_FORMATS:
            if mode == "separate":
                output_dir = (
                    request.output
                    if request.output is not None
                    else request.input_path.parent
                )
                _validate_output_directory(request.input_path, output_dir)
                titles = [item.info.title for item in planned]
                targets = _batch_targets(
                    output_dir,
                    request.input_path.stem,
                    request.output_format,
                    titles,
                )
                for target in targets:
                    _validate_output_file(
                        request.input_path,
                        target,
                        request.output_format,
                        request.force,
                    )
                counts: list[int] = []
                for target, item in zip(targets, planned):
                    table = OutputTable(
                        reader=item.reader,
                        data_start_row=item.header_plan.data_start_row,
                        selection=item.selection,
                    )
                    counts.extend(
                        _write_tabular_atomic(
                            target,
                            [table],
                            request.output_format,
                            request.force,
                        )
                    )
                success_outcomes = {
                    item.info.title: SheetOutcome(
                        sheet_name=item.info.title,
                        status="success",
                        columns=len(item.selection.indices),
                        rows=count,
                        output_paths=(target,),
                    )
                    for item, target, count in zip(planned, targets, counts)
                }
                all_output_paths = tuple(targets)
            else:
                target = (
                    request.output
                    if request.output is not None
                    else default_output_target(
                        request.input_path,
                        request.output_format,
                        len(selected_infos),
                        sheet_output=request.sheet_output,
                    )
                )
                _validate_output_file(
                    request.input_path,
                    target,
                    request.output_format,
                    request.force,
                )
                tables = [
                    OutputTable(
                        reader=item.reader,
                        data_start_row=item.header_plan.data_start_row,
                        selection=item.selection,
                    )
                    for item in planned
                ]
                counts = _write_tabular_atomic(
                    target,
                    tables,
                    request.output_format,
                    request.force,
                )
                success_outcomes = {
                    item.info.title: SheetOutcome(
                        sheet_name=item.info.title,
                        status="success",
                        columns=len(item.selection.indices),
                        rows=count,
                        output_paths=(target,),
                    )
                    for item, count in zip(planned, counts)
                }
                all_output_paths = (target,)
        else:
            assert delimiter is not None
            if mode == "separate" and multi_sheet:
                output_dir = (
                    request.output
                    if request.output is not None
                    else request.input_path.parent
                )
                _validate_output_directory(request.input_path, output_dir)
                titles = [item.info.title for item in planned]
                targets = _batch_targets(
                    output_dir,
                    request.input_path.stem,
                    request.output_format,
                    titles,
                )
                for target in targets:
                    _validate_output_file(
                        request.input_path,
                        target,
                        request.output_format,
                        request.force,
                    )
                jobs = [
                    (
                        target,
                        OutputTable(
                            reader=item.reader,
                            data_start_row=item.header_plan.data_start_row,
                            selection=item.selection,
                        ),
                    )
                    for target, item in zip(targets, planned)
                ]
                counts = _write_delimited_atomic(
                    jobs,
                    request.output_format,
                    request.force,
                    encoding=request.output_encoding,
                    delimiter=delimiter,
                    fixed_width=request.fixed_width,
                )
                success_outcomes = {
                    item.info.title: SheetOutcome(
                        sheet_name=item.info.title,
                        status="success",
                        columns=len(item.selection.indices),
                        rows=count,
                        output_paths=(target,),
                    )
                    for item, target, count in zip(planned, targets, counts)
                }
                all_output_paths = tuple(targets)
            elif mode == "merge":
                target = (
                    request.output
                    if request.output is not None
                    else default_output_target(
                        request.input_path,
                        request.output_format,
                        len(selected_infos),
                        sheet_output="merge",
                    )
                )
                _validate_output_file(
                    request.input_path,
                    target,
                    request.output_format,
                    request.force,
                )
                reference_headers = _normalized_headers(planned[0].selection)
                for item in planned[1:]:
                    if _normalized_headers(item.selection) != reference_headers:
                        raise ExcelExtractionError(
                            "合并 CSV/TXT 时，各工作表所选列名必须一致。"
                        )
                tables = [
                    OutputTable(
                        reader=item.reader,
                        data_start_row=item.header_plan.data_start_row,
                        selection=item.selection,
                    )
                    for item in planned
                ]
                sheet_header = _source_sheet_header(planned[0].selection)
                counts = _write_merged_delimited_atomic(
                    target,
                    tables,
                    delimiter,
                    encoding=request.output_encoding,
                    fixed_width=request.fixed_width,
                    sheet_header=sheet_header,
                    force=request.force,
                )
                success_outcomes = {
                    item.info.title: SheetOutcome(
                        sheet_name=item.info.title,
                        status="success",
                        columns=len(item.selection.indices),
                        rows=count,
                        output_paths=(target,),
                    )
                    for item, count in zip(planned, counts)
                }
                all_output_paths = (target,)
            else:
                item = planned[0]
                target = (
                    request.output
                    if request.output is not None
                    else default_output_target(
                        request.input_path,
                        request.output_format,
                        1,
                    )
                )
                _validate_output_file(
                    request.input_path,
                    target,
                    request.output_format,
                    request.force,
                )
                table = OutputTable(
                    reader=item.reader,
                    data_start_row=item.header_plan.data_start_row,
                    selection=item.selection,
                )
                counts = _write_delimited_atomic(
                    [(target, table)],
                    request.output_format,
                    request.force,
                    encoding=request.output_encoding,
                    delimiter=delimiter,
                    fixed_width=request.fixed_width,
                )
                success_outcomes = {
                    item.info.title: SheetOutcome(
                        sheet_name=item.info.title,
                        status="success",
                        columns=len(item.selection.indices),
                        rows=counts[0],
                        output_paths=(target,),
                    )
                }
                all_output_paths = (target,)

        final_outcomes: list[SheetOutcome] = []
        for info in selected_infos:
            if info.title in pending_outcomes:
                final_outcomes.append(pending_outcomes[info.title])
            else:
                final_outcomes.append(success_outcomes[info.title])

        return ExtractionResult(
            outcomes=tuple(final_outcomes),
            output_paths=all_output_paths,
        )
