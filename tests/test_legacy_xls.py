"""旧版 .xls 输入测试。"""

from __future__ import annotations

import tempfile
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

from tests.helpers import (
    copy_fixture,
    read_csv_rows,
    read_rows,
    run_cli,
    sha256_file,
)


class LegacyXlsTests(unittest.TestCase):
    def setUp(self) -> None:
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.tmp = Path(temporary.name)
        self.source = copy_fixture("legacy.xls", self.tmp / "legacy.xls")

    def test_xls_to_xlsx_preserves_values_and_hidden_row(self) -> None:
        source_hash = sha256_file(self.source)
        output = self.tmp / "legacy.xlsx"

        code, stdout, stderr = run_cli(
            str(self.source),
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertIn("已提取 5 列，写入 3 行数据", stdout)
        self.assertEqual(
            read_rows(output),
            [
                ["姓名", "部门", "入职日期", "在职", "工号"],
                ["张三", "技术部", datetime(2024, 1, 2, 3, 4, 5), True, 1001],
                ["李四", "市场部", datetime(2024, 2, 3), False, 1002],
                ["王五", "隐藏行", datetime(2024, 3, 4), True, 1003],
            ],
        )
        self.assertEqual(sha256_file(self.source), source_hash)
        workbook = load_workbook(output)
        self.addCleanup(workbook.close)
        self.assertEqual(workbook.sheetnames, ["员工"])

    def test_xls_all_visible_sheets_merge_into_xlsx(self) -> None:
        output = self.tmp / "汇总.xlsx"

        code, stdout, stderr = run_cli(
            str(self.source),
            "--all-sheets",
            "--format",
            "xlsx",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertIn("工作表“员工”", stdout)
        self.assertIn("工作表“汇总”", stdout)
        workbook = load_workbook(output)
        self.addCleanup(workbook.close)
        self.assertEqual(workbook.sheetnames, ["员工", "汇总"])

    def test_xls_all_sheets_include_hidden(self) -> None:
        output = self.tmp / "全部.xlsx"

        code, _, stderr = run_cli(
            str(self.source),
            "--all-sheets",
            "--include-hidden",
            "--format",
            "xlsx",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        workbook = load_workbook(output)
        self.addCleanup(workbook.close)
        self.assertEqual(workbook.sheetnames, ["员工", "汇总", "隐藏表"])

    def test_xls_all_sheets_to_csv_directory(self) -> None:
        output_dir = self.tmp / "导出"
        output_dir.mkdir()

        code, _, stderr = run_cli(
            str(self.source),
            "--all-sheets",
            "--format",
            "csv",
            "--output",
            str(output_dir),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            {path.name for path in output_dir.iterdir()},
            {"legacy_汇总_columns.csv", "legacy_员工_columns.csv"},
        )
        self.assertEqual(
            read_csv_rows(output_dir / "legacy_汇总_columns.csv"),
            [["部门", "人数"], ["技术部", "10"], ["市场部", "20"]],
        )

    def test_xls_hidden_sheet_can_be_listed(self) -> None:
        code, stdout, stderr = run_cli(
            str(self.source),
            "--sheet",
            "隐藏表",
            "--list-columns",
        )

        self.assertEqual(code, 0, stderr)
        self.assertIn("工作表：隐藏表（表头第 1 行）", stdout)
        self.assertIn("1\t姓名", stdout)
        self.assertIn("2\t备注", stdout)


if __name__ == "__main__":
    unittest.main()
