"""输出格式、编码、合并/拆分模式测试。"""

from __future__ import annotations

import csv
import io
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

from tests.helpers import (
    make_multi_sheet_workbook,
    make_workbook,
    read_calamine_rows,
    read_calamine_sheet_names,
    read_rows,
    run_cli,
)


class TabularOutputTests(unittest.TestCase):
    def setUp(self) -> None:
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.tmp = Path(temporary.name)
        self.source = self.tmp / "多表.xlsx"
        make_multi_sheet_workbook(
            self.source,
            [
                (
                    "员工",
                    [
                        ["姓名", "入职日期", "在职"],
                        ["张三", datetime(2024, 1, 2, 3, 4, 5), True],
                    ],
                ),
                (
                    "汇总",
                    [
                        ["部门", "人数"],
                        ["技术部", 10],
                    ],
                ),
            ],
        )

    def test_xls_output_multiple_sheets(self) -> None:
        output = self.tmp / "结果.xls"

        code, _, stderr = run_cli(
            str(self.source),
            "--all-sheets",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_calamine_sheet_names(output),
            ["员工", "汇总"],
        )
        self.assertEqual(
            read_calamine_rows(output, "员工"),
            [
                ["姓名", "入职日期", "在职"],
                ["张三", datetime(2024, 1, 2, 3, 4, 5), True],
            ],
        )

    def test_ods_output_multiple_sheets(self) -> None:
        output = self.tmp / "结果.ods"

        code, _, stderr = run_cli(
            str(self.source),
            "--all-sheets",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_calamine_sheet_names(output),
            ["员工", "汇总"],
        )
        self.assertEqual(
            read_calamine_rows(output, "汇总"),
            [["部门", "人数"], ["技术部", 10]],
        )

    def test_xlsx_separate_output(self) -> None:
        output_dir = self.tmp / "拆分"
        output_dir.mkdir()

        code, _, stderr = run_cli(
            str(self.source),
            "--all-sheets",
            "--sheet-output",
            "separate",
            "--format",
            "xlsx",
            "--output",
            str(output_dir),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            {path.name for path in output_dir.iterdir()},
            {"多表_员工_columns.xlsx", "多表_汇总_columns.xlsx"},
        )


class DelimitedOptionTests(unittest.TestCase):
    def setUp(self) -> None:
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.tmp = Path(temporary.name)

    def test_csv_output_encoding_and_delimiter(self) -> None:
        source = self.tmp / "员工.xlsx"
        make_workbook(source, [["姓名", "部门"], ["张三", "技术部"]])
        output = self.tmp / "结果.csv"

        code, _, stderr = run_cli(
            str(source),
            "--format",
            "csv",
            "--output-encoding",
            "gb18030",
            "--output-delimiter",
            "semicolon",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertFalse(output.read_bytes().startswith(b"\xef\xbb\xbf"))
        rows = list(
            csv.reader(
                io.StringIO(output.read_text(encoding="gb18030")),
                delimiter=";",
            )
        )
        self.assertEqual(
            rows,
            [["姓名", "部门"], ["张三", "技术部"]],
        )

    def test_txt_fixed_width(self) -> None:
        source = self.tmp / "员工.xlsx"
        make_workbook(
            source,
            [["姓名", "部门"], ["张三", "技术部"], ["李四", "市场部"]],
        )
        output = self.tmp / "结果.txt"

        code, _, stderr = run_cli(
            str(source),
            "--format",
            "txt",
            "--fixed-width",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            output.read_text(encoding="utf-8-sig").splitlines(),
            ["姓名  部门", "张三  技术部", "李四  市场部"],
        )

    def test_fixed_width_requires_txt(self) -> None:
        source = self.tmp / "员工.xlsx"
        make_workbook(source, [["姓名"], ["张三"]])
        output = self.tmp / "结果.csv"

        code, _, stderr = run_cli(
            str(source),
            "--format",
            "csv",
            "--fixed-width",
            "--output",
            str(output),
        )

        self.assertEqual(code, 1)
        self.assertIn("固定宽度输出仅适用于 TXT", stderr)
        self.assertFalse(output.exists())

    def test_csv_input_encoding_and_delimiter_override(self) -> None:
        source = self.tmp / "员工.csv"
        source.write_bytes(
            "name|dept|note\nAlice|Sales|café\n".encode("cp1252")
        )
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--csv-encoding",
            "cp1252",
            "--csv-delimiter",
            "pipe",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(output, "员工"),
            [["name", "dept", "note"], ["Alice", "Sales", "café"]],
        )


class SheetOutputModeTests(unittest.TestCase):
    def setUp(self) -> None:
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.tmp = Path(temporary.name)

    def _make_same_header_source(self) -> Path:
        source = self.tmp / "同表头.xlsx"
        make_multi_sheet_workbook(
            source,
            [
                (
                    "甲",
                    [["姓名", "工号"], ["张三", 1001]],
                ),
                (
                    "乙",
                    [["姓名", "工号"], ["李四", 1002]],
                ),
            ],
        )
        return source

    def test_csv_merge_adds_sheet_column(self) -> None:
        source = self._make_same_header_source()
        output = self.tmp / "合并.csv"

        code, _, stderr = run_cli(
            str(source),
            "--all-sheets",
            "--sheet-output",
            "merge",
            "--format",
            "csv",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        rows = list(csv.reader(io.StringIO(output.read_text(encoding="utf-8-sig"))))
        self.assertEqual(
            rows,
            [
                ["工作表", "姓名", "工号"],
                ["甲", "张三", "1001"],
                ["乙", "李四", "1002"],
            ],
        )

    def test_csv_merge_rejects_different_headers(self) -> None:
        source = self.tmp / "不同表头.xlsx"
        make_multi_sheet_workbook(
            source,
            [
                ("甲", [["姓名", "工号"], ["张三", 1001]]),
                ("乙", [["姓名", "人数"], ["李四", 2]]),
            ],
        )
        output = self.tmp / "合并.csv"

        code, _, stderr = run_cli(
            str(source),
            "--all-sheets",
            "--sheet-output",
            "merge",
            "--format",
            "csv",
            "--output",
            str(output),
        )

        self.assertEqual(code, 1)
        self.assertIn("列名必须一致", stderr)
        self.assertFalse(output.exists())


if __name__ == "__main__":
    unittest.main()
