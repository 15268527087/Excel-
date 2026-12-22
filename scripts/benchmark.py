"""生成大批量 .xlsx 文件并测量提取耗时。"""

from __future__ import annotations

import argparse
import sys
import tempfile
import time
from pathlib import Path

from openpyxl import Workbook

PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT / "src") not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT / "src"))

from excel_column_extractor.service import ExtractionRequest, run_extraction


def _positive_int(value: str) -> int:
    number = int(value)
    if number < 1:
        raise argparse.ArgumentTypeError("必须为正整数")
    return number


def build_workbook(path: Path, rows: int, columns: int) -> None:
    workbook = Workbook(write_only=True)
    worksheet = workbook.create_sheet("数据")
    headers = ["列名" + str(index) for index in range(1, columns + 1)]
    worksheet.append(headers)
    for row_index in range(1, rows + 1):
        worksheet.append(
            [
                f"值{column_index}-{row_index}"
                for column_index in range(1, columns + 1)
            ]
        )
    workbook.save(path)
    workbook.close()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Excel 列提取性能基准")
    parser.add_argument("--files", type=_positive_int, default=1)
    parser.add_argument("--rows", type=_positive_int, default=20000)
    parser.add_argument("--columns", type=_positive_int, default=10)
    parser.add_argument("--format", choices=("xlsx", "csv"), default="csv")
    args = parser.parse_args(argv)

    with tempfile.TemporaryDirectory(prefix="excel-extract-bench-") as temporary:
        root = Path(temporary)
        sources: list[Path] = []
        for index in range(args.files):
            source = root / f"bench-{index}.xlsx"
            started = time.perf_counter()
            build_workbook(source, args.rows, args.columns)
            print(
                f"生成 {source.name}: {args.rows} 行 x {args.columns} 列，"
                f"{time.perf_counter() - started:.2f}s"
            )
            sources.append(source)

        total_started = time.perf_counter()
        total_rows = 0
        for index, source in enumerate(sources):
            target = root / f"result-{index}.{args.format}"
            started = time.perf_counter()
            result = run_extraction(
                ExtractionRequest(
                    input_path=source,
                    sheet_names=("数据",),
                    output_format=args.format,
                    output=target,
                )
            )
            elapsed = time.perf_counter() - started
            rows = sum(outcome.rows for outcome in result.outcomes)
            total_rows += rows
            print(
                f"提取 {source.name}: 写入 {rows} 行到 {target.name}，"
                f"{elapsed:.2f}s"
            )
        elapsed = time.perf_counter() - total_started
        print(
            f"总计: {len(sources)} 个文件，{total_rows} 行，"
            f"耗时 {elapsed:.2f}s"
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
