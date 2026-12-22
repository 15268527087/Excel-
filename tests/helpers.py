"""测试辅助函数。"""

from __future__ import annotations

import csv
import hashlib
import os
import re
import shutil
import zipfile
from contextlib import redirect_stderr, redirect_stdout
from io import StringIO
from pathlib import Path
from typing import Any, Sequence

from openpyxl import Workbook, load_workbook

from excel_column_extractor.cli import main

FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"


def make_workbook(
    path: Path,
    rows: Sequence[Sequence[Any]],
    title: str = "数据",
    hidden: bool = False,
) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = title
    for row in rows:
        worksheet.append(list(row))
    if hidden:
        worksheet.sheet_state = "hidden"
    workbook.save(path)
    workbook.close()


def make_multi_sheet_workbook(
    path: Path,
    sheets: Sequence[tuple[str, Sequence[Sequence[Any]]]],
    hidden_titles: Sequence[str] = (),
) -> None:
    workbook = Workbook()
    default_sheet = workbook.active
    for index, (title, rows) in enumerate(sheets):
        worksheet = default_sheet if index == 0 else workbook.create_sheet(title=title)
        if index == 0:
            worksheet.title = title
        for row in rows:
            worksheet.append(list(row))
        if title in hidden_titles:
            worksheet.sheet_state = "hidden"
    workbook.save(path)
    workbook.close()


def copy_fixture(name: str, destination: Path) -> Path:
    source = FIXTURES_DIR / name
    if not source.is_file():
        raise AssertionError(f"缺少测试样本：{source}")
    shutil.copyfile(source, destination)
    return destination


def read_csv_rows(path: Path, delimiter: str = ",") -> list[list[str]]:
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        return list(csv.reader(handle, delimiter=delimiter))


def run_cli(*arguments: str) -> tuple[int, str, str]:
    stdout = StringIO()
    stderr = StringIO()
    with redirect_stdout(stdout), redirect_stderr(stderr):
        try:
            code = main(list(arguments))
        except SystemExit as exc:
            code = exc.code if isinstance(exc.code, int) else 1
    return code, stdout.getvalue(), stderr.getvalue()


def read_rows(path: Path, sheet: str | None = None) -> list[list[Any]]:
    # 使用普通模式读取，让完全空白的数据行呈现为 (None, ...)，
    # 便于直接断言空行仍占据一行。
    workbook = load_workbook(path, read_only=False, data_only=True)
    try:
        worksheet = workbook[sheet] if sheet is not None else workbook.active
        return [list(row) for row in worksheet.iter_rows(values_only=True)]
    finally:
        workbook.close()


def read_calamine_rows(path: Path, sheet: str | None = None) -> list[list[Any]]:
    from python_calamine import CalamineWorkbook

    workbook = CalamineWorkbook.from_path(str(path))
    try:
        name = sheet if sheet is not None else workbook.sheet_names[0]
        return workbook.get_sheet_by_name(name).to_python(skip_empty_area=False)
    finally:
        workbook.close()


def read_calamine_sheet_names(path: Path) -> list[str]:
    from python_calamine import CalamineWorkbook

    workbook = CalamineWorkbook.from_path(str(path))
    try:
        return list(workbook.sheet_names)
    finally:
        workbook.close()


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def add_cached_formula_value(
    path: Path,
    cell: str,
    formula: str,
    cached_value: str,
) -> None:
    """在 openpyxl 生成的 xlsx 中给公式补上缓存结果，用于测试 data_only 读取。"""
    with zipfile.ZipFile(path, "r") as archive:
        entries = {name: archive.read(name) for name in archive.namelist()}

    sheet_name = "xl/worksheets/sheet1.xml"
    xml = entries[sheet_name].decode("utf-8")
    pattern = re.compile(
        rf'<c r="{re.escape(cell)}">\s*<f>{re.escape(formula)}</f>'
        r"\s*(?:<v\s*/>|<v></v>)\s*</c>"
    )
    after = f'<c r="{cell}"><f>{formula}</f><v>{cached_value}</v></c>'
    xml, replaced = pattern.subn(after, xml, count=1)
    if replaced != 1:
        raise AssertionError(f"未找到预期的公式 XML：{cell} / {formula}")
    entries[sheet_name] = xml.encode("utf-8")

    temporary_path = path.with_name(f"{path.stem}.cached{path.suffix}")
    with zipfile.ZipFile(temporary_path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in entries.items():
            archive.writestr(name, data)
    os.replace(temporary_path, path)
