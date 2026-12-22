"""自动表头、多行表头和合并表头测试。"""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from tests.helpers import read_rows, run_cli


class HeaderTests(unittest.TestCase):
    def setUp(self) -> None:
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.tmp = Path(temporary.name)

    def _make_merged_workbook(self) -> Path:
        path = self.tmp / "合并表头.xlsx"
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "数据"
        worksheet.append(["基本信息", None, None])
        worksheet.append(["姓名", "部门", "工号"])
        worksheet.append(["张三", "技术部", 1001])
        worksheet.append(["李四", "市场部", 1002])
        worksheet.merge_cells("A1:C1")
        workbook.save(path)
        workbook.close()
        return path

    def test_auto_header_skips_title_row(self) -> None:
        source = self.tmp / "带标题.xlsx"
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "数据"
        worksheet.append(["2024 年员工表"])
        worksheet.append(["姓名", "部门", "工号"])
        worksheet.append(["张三", "技术部", 1001])
        workbook.save(source)
        workbook.close()
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--auto-header",
            "--columns",
            "姓名",
            "部门",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(output),
            [["姓名", "部门"], ["张三", "技术部"]],
        )

    def test_auto_header_with_two_rows_and_merged_fill(self) -> None:
        source = self._make_merged_workbook()
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--auto-header",
            "--header-rows",
            "2",
            "--fill-merged-headers",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(output),
            [
                ["基本信息 / 姓名", "基本信息 / 部门", "基本信息 / 工号"],
                ["张三", "技术部", 1001],
                ["李四", "市场部", 1002],
            ],
        )

    def test_merged_header_fill_is_optional(self) -> None:
        source = self._make_merged_workbook()
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--header-row",
            "1",
            "--header-rows",
            "2",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(output)[0],
            ["基本信息 / 姓名", "部门", "工号"],
        )

    def test_header_separator_can_be_changed(self) -> None:
        source = self._make_merged_workbook()
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--auto-header",
            "--header-rows",
            "2",
            "--fill-merged-headers",
            "--header-separator",
            " - ",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(output)[0],
            ["基本信息 - 姓名", "基本信息 - 部门", "基本信息 - 工号"],
        )

    def test_list_columns_shows_multi_row_header_range(self) -> None:
        source = self._make_merged_workbook()

        code, stdout, stderr = run_cli(
            str(source),
            "--header-row",
            "1",
            "--header-rows",
            "2",
            "--fill-merged-headers",
            "--list-columns",
        )

        self.assertEqual(code, 0, stderr)
        self.assertIn("工作表：数据（表头第 1-2 行）", stdout)
        self.assertIn("1\t基本信息 / 姓名", stdout)
        self.assertIn("2\t基本信息 / 部门", stdout)
        self.assertIn("3\t基本信息 / 工号", stdout)

    def test_auto_header_and_header_row_are_mutually_exclusive(self) -> None:
        code, _, _ = run_cli(
            "example.xlsx",
            "--auto-header",
            "--header-row",
            "2",
        )
        self.assertEqual(code, 2)

    def test_auto_header_prefers_vertical_merged_header_over_long_data(self) -> None:
        source = self.tmp / "纵向合并表头.xlsx"
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "数据"
        worksheet.append(
            ["编号", "姓名", "公司名称", None, None, None, "城市", "面试问题", None, None]
        )
        worksheet.append([None] * 10)
        worksheet.append(
            [
                1,
                "张三",
                "杭州寰马智能科技有限公司",
                "线上视频",
                None,
                None,
                "杭州",
                None,
                None,
                None,
            ]
        )
        worksheet.append(
            [
                2,
                "曹嘉林",
                "嘉兴九州文化传媒",
                "线上视频",
                None,
                "技术一面",
                "杭州",
                "1. 请先做一下自我介绍。\n2. 介绍一下你最熟悉的项目。" * 6,
                None,
                None,
            ]
        )
        for merge_range in (
            "A1:A2",
            "B1:B2",
            "C1:C2",
            "D1:D2",
            "E1:E2",
            "G1:G2",
            "H1:H2",
        ):
            worksheet.merge_cells(merge_range)
        workbook.save(source)
        workbook.close()

        code, stdout, stderr = run_cli(
            str(source),
            "--auto-header",
            "--header-rows",
            "2",
            "--fill-merged-headers",
            "--list-columns",
        )

        self.assertEqual(code, 0, stderr)
        self.assertIn("表头第 1-2 行", stdout)
        self.assertIn("1\t编号", stdout)
        self.assertIn("2\t姓名", stdout)
        self.assertNotIn("曹嘉林", stdout)

    def test_header_rows_beyond_sheet_fails(self) -> None:
        source = self.tmp / "太短.xlsx"
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "数据"
        worksheet.append(["姓名", "部门"])
        workbook.save(source)
        workbook.close()
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--header-rows",
            "2",
            "--output",
            str(output),
        )

        self.assertEqual(code, 1)
        self.assertIn("表头行", stderr)
        self.assertFalse(output.exists())


if __name__ == "__main__":
    unittest.main()
