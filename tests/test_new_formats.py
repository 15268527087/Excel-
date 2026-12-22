"""xlsm / xlsb / ods 输入测试。"""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from tests.helpers import (
    copy_fixture,
    read_csv_rows,
    read_rows,
    run_cli,
)


class NewFormatTests(unittest.TestCase):
    def setUp(self) -> None:
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.tmp = Path(temporary.name)
        self.fixtures = [
            ("merged_header.xlsm", "员工"),
            ("merged_header.xlsb", "员工"),
            ("merged_header.xls", "员工"),
            ("merged_header.ods", "员工"),
        ]

    def test_merged_header_extract_from_new_formats(self) -> None:
        for filename, _ in self.fixtures:
            with self.subTest(filename=filename):
                source = copy_fixture(filename, self.tmp / filename)
                output = self.tmp / f"{Path(filename).stem}_{Path(filename).suffix[1:]}.csv"

                code, _, stderr = run_cli(
                    str(source),
                    "--sheet",
                    "员工",
                    "--auto-header",
                    "--header-rows",
                    "2",
                    "--fill-merged-headers",
                    "--columns",
                    "基本信息 / 姓名",
                    "基本信息 / 工号",
                    "--output",
                    str(output),
                )

                self.assertEqual(code, 0, stderr)
                self.assertEqual(
                    read_csv_rows(output),
                    [
                        ["基本信息 / 姓名", "基本信息 / 工号"],
                        ["张三", "1001"],
                        ["李四", "1002"],
                    ],
                )

    def test_hidden_sheet_excluded_from_all_sheets_by_default(self) -> None:
        for filename, _ in self.fixtures:
            with self.subTest(filename=filename):
                source = copy_fixture(filename, self.tmp / filename)

                code, stdout, stderr = run_cli(
                    str(source),
                    "--all-sheets",
                    "--header-row",
                    "2",
                    "--list-columns",
                )
                self.assertEqual(code, 0, stderr)
                self.assertNotIn("工作表：隐藏表", stdout)

                code, stdout, stderr = run_cli(
                    str(source),
                    "--all-sheets",
                    "--include-hidden",
                    "--header-row",
                    "2",
                    "--list-columns",
                )
                self.assertEqual(code, 0, stderr)
                self.assertIn("工作表：隐藏表", stdout)

    def test_new_formats_combine_visible_sheets(self) -> None:
        for filename, expected_sheets in [
            ("merged_header.xlsm", ["员工", "汇总"]),
            ("merged_header.xlsb", ["员工", "汇总"]),
            ("merged_header.xls", ["员工", "汇总"]),
            ("merged_header.ods", ["员工"]),
        ]:
            with self.subTest(filename=filename):
                source = copy_fixture(filename, self.tmp / filename)
                output = self.tmp / f"{Path(filename).stem}_{Path(filename).suffix[1:]}.xlsx"

                code, _, stderr = run_cli(
                    str(source),
                    "--all-sheets",
                    "--header-row",
                    "2",
                    "--output",
                    str(output),
                )

                self.assertEqual(code, 0, stderr)
                self.assertEqual(read_rows(output), [
                    ["姓名", "部门", "工号"],
                    ["张三", "技术部", 1001],
                    ["李四", "市场部", 1002],
                ])
                # 该断言只用于确认 visible 过滤后的工作表集合。
                workbook = load_workbook(output)
                self.addCleanup(workbook.close)
                self.assertEqual(workbook.sheetnames, expected_sheets)


if __name__ == "__main__":
    unittest.main()
