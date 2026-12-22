"""多工作表批量处理测试。"""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from tests.helpers import (
    make_multi_sheet_workbook,
    make_workbook,
    read_csv_rows,
    run_cli,
)


class BatchTests(unittest.TestCase):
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
                        ["姓名", "部门", "工号"],
                        ["张三", "技术部", 1001],
                        ["李四", "市场部", 1002],
                    ],
                ),
                (
                    "汇总",
                    [
                        ["部门", "人数"],
                        ["技术部", 10],
                        ["市场部", 20],
                    ],
                ),
                ("空表", []),
                (
                    "隐藏表",
                    [
                        ["姓名", "备注"],
                        ["保密", "内部"],
                    ],
                ),
            ],
            hidden_titles=("隐藏表",),
        )

    def test_all_visible_sheets_merge_into_one_xlsx(self) -> None:
        output = self.tmp / "合并.xlsx"

        code, stdout, stderr = run_cli(
            str(self.source),
            "--all-sheets",
            "--format",
            "xlsx",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertIn("跳过工作表“空表”", stdout)
        workbook = load_workbook(output)
        self.addCleanup(workbook.close)
        self.assertEqual(workbook.sheetnames, ["员工", "汇总"])

    def test_include_hidden_sheets_in_combined_workbook(self) -> None:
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

    def test_batch_csv_creates_one_file_per_sheet(self) -> None:
        output_dir = self.tmp / "导出"
        output_dir.mkdir()

        code, stdout, stderr = run_cli(
            str(self.source),
            "--all-sheets",
            "--format",
            "csv",
            "--output",
            str(output_dir),
        )

        self.assertEqual(code, 0, stderr)
        self.assertIn("跳过工作表“空表”", stdout)
        self.assertEqual(
            {path.name for path in output_dir.iterdir()},
            {"多表_汇总_columns.csv", "多表_员工_columns.csv"},
        )
        self.assertEqual(
            read_csv_rows(output_dir / "多表_员工_columns.csv"),
            [
                ["姓名", "部门", "工号"],
                ["张三", "技术部", "1001"],
                ["李四", "市场部", "1002"],
            ],
        )

    def test_batch_txt_creates_one_file_per_sheet(self) -> None:
        output_dir = self.tmp / "导出"
        output_dir.mkdir()

        code, _, stderr = run_cli(
            str(self.source),
            "--all-sheets",
            "--format",
            "txt",
            "--output",
            str(output_dir),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            {path.name for path in output_dir.iterdir()},
            {"多表_汇总_columns.txt", "多表_员工_columns.txt"},
        )
        self.assertEqual(
            read_csv_rows(output_dir / "多表_汇总_columns.txt", delimiter="\t"),
            [["部门", "人数"], ["技术部", "10"], ["市场部", "20"]],
        )

    def test_all_sheets_with_missing_column_keeps_successful_sheets(self) -> None:
        output = self.tmp / "部分.xlsx"

        code, _, stderr = run_cli(
            str(self.source),
            "--all-sheets",
            "--columns",
            "姓名",
            "--format",
            "xlsx",
            "--output",
            str(output),
        )

        self.assertEqual(code, 1)
        self.assertIn("汇总", stderr)
        self.assertIn("找不到列名", stderr)
        self.assertTrue(output.is_file())
        workbook = load_workbook(output)
        self.addCleanup(workbook.close)
        self.assertEqual(workbook.sheetnames, ["员工"])

    def test_batch_csv_checks_existing_targets_before_writing(self) -> None:
        output_dir = self.tmp / "导出"
        output_dir.mkdir()
        existing = output_dir / "多表_员工_columns.csv"
        existing.write_text("旧内容", encoding="utf-8")

        code, _, stderr = run_cli(
            str(self.source),
            "--all-sheets",
            "--format",
            "csv",
            "--output",
            str(output_dir),
        )

        self.assertEqual(code, 1)
        self.assertIn("已存在", stderr)
        self.assertEqual(existing.read_text(encoding="utf-8"), "旧内容")
        self.assertFalse((output_dir / "多表_汇总_columns.csv").exists())

    def test_all_sheets_csv_output_for_one_sheet_is_a_file(self) -> None:
        source = self.tmp / "单表.xlsx"
        make_workbook(source, [["姓名", "部门"], ["张三", "技术部"]])
        output = self.tmp / "结果.csv"

        code, _, stderr = run_cli(
            str(source),
            "--all-sheets",
            "--format",
            "csv",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertTrue(output.is_file())
        self.assertEqual(
            read_csv_rows(output),
            [["姓名", "部门"], ["张三", "技术部"]],
        )

    def test_list_columns_for_all_visible_sheets(self) -> None:
        code, stdout, stderr = run_cli(
            str(self.source),
            "--all-sheets",
            "--list-columns",
        )

        self.assertEqual(code, 0, stderr)
        self.assertIn("工作表：员工", stdout)
        self.assertIn("工作表：汇总", stdout)
        self.assertIn("工作表：空表", stdout)
        self.assertIn("（空工作表）", stdout)
        self.assertNotIn("工作表：隐藏表", stdout)


if __name__ == "__main__":
    unittest.main()
