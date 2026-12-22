"""CSV/TXT 导出和 .csv 输入测试。"""

from __future__ import annotations

import tempfile
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

from tests.helpers import (
    make_workbook,
    read_csv_rows,
    read_rows,
    run_cli,
)


class DelimitedOutputTests(unittest.TestCase):
    def setUp(self) -> None:
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.tmp = Path(temporary.name)

    def test_csv_export_is_utf8_with_bom_and_inferred_from_suffix(self) -> None:
        source = self.tmp / "员工表.xlsx"
        make_workbook(
            source,
            [
                ["姓名", "入职日期", "在职", "工号"],
                ["张三", datetime(2024, 1, 2, 3, 4, 5), True, 1001],
            ],
        )
        output = self.tmp / "结果.csv"

        code, _, stderr = run_cli(str(source), "--output", str(output))

        self.assertEqual(code, 0, stderr)
        self.assertTrue(output.read_bytes().startswith(b"\xef\xbb\xbf"))
        self.assertEqual(
            read_csv_rows(output),
            [
                ["姓名", "入职日期", "在职", "工号"],
                ["张三", "2024-01-02 03:04:05", "True", "1001"],
            ],
        )

    def test_txt_export_uses_tab_delimiter(self) -> None:
        source = self.tmp / "员工表.xlsx"
        make_workbook(
            source,
            [
                ["姓名", "备注"],
                ["张三", "含,逗号"],
            ],
        )
        output = self.tmp / "结果.txt"

        code, _, stderr = run_cli(
            str(source),
            "--format",
            "txt",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_csv_rows(output, delimiter="\t"),
            [["姓名", "备注"], ["张三", "含,逗号"]],
        )

    def test_csv_export_quotes_delimiters_and_newlines(self) -> None:
        source = self.tmp / "员工表.xlsx"
        make_workbook(
            source,
            [
                ["姓名", "备注"],
                ["张三", "含,逗号"],
                ["李四", "第一行\n第二行"],
            ],
        )
        output = self.tmp / "结果.csv"

        code, _, stderr = run_cli(str(source), "--output", str(output))

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_csv_rows(output),
            [
                ["姓名", "备注"],
                ["张三", "含,逗号"],
                ["李四", "第一行\n第二行"],
            ],
        )

    def test_existing_csv_requires_force(self) -> None:
        source = self.tmp / "员工表.xlsx"
        make_workbook(source, [["姓名"], ["张三"]])
        output = self.tmp / "结果.csv"
        output.write_text("旧内容", encoding="utf-8")

        code, _, stderr = run_cli(str(source), "--output", str(output))
        self.assertEqual(code, 1)
        self.assertIn("已存在", stderr)
        self.assertEqual(output.read_text(encoding="utf-8"), "旧内容")

        code, _, stderr = run_cli(
            str(source),
            "--output",
            str(output),
            "--force",
        )
        self.assertEqual(code, 0, stderr)
        self.assertEqual(read_csv_rows(output), [["姓名"], ["张三"]])


class CsvInputTests(unittest.TestCase):
    def setUp(self) -> None:
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.tmp = Path(temporary.name)

    def test_utf8_bom_csv_to_xlsx(self) -> None:
        source = self.tmp / "员工.csv"
        source.write_text(
            "姓名,部门,工号\n张三,技术部,1001\n李四,市场部,1002\n",
            encoding="utf-8-sig",
        )
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--columns",
            "姓名",
            "#3",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(output),
            [["姓名", "工号"], ["张三", "1001"], ["李四", "1002"]],
        )
        workbook = load_workbook(output)
        self.addCleanup(workbook.close)
        self.assertEqual(workbook.sheetnames, ["员工"])

    def test_gb18030_csv_with_semicolon(self) -> None:
        source = self.tmp / "员工.csv"
        source.write_bytes(
            "姓名;部门;工号\n张三;技术部;1001\n".encode("gb18030")
        )
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(str(source), "--output", str(output))

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(output),
            [["姓名", "部门", "工号"], ["张三", "技术部", "1001"]],
        )

    def test_utf16_csv_with_bom(self) -> None:
        source = self.tmp / "员工.csv"
        source.write_text(
            "姓名,部门\n张三,技术部\n",
            encoding="utf-16",
        )
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(str(source), "--output", str(output))

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(output),
            [["姓名", "部门"], ["张三", "技术部"]],
        )

    def test_csv_header_row_can_be_configured(self) -> None:
        source = self.tmp / "员工.csv"
        source.write_text(
            "2024 年员工表,,\n姓名,部门,工号\n张三,技术部,1001\n",
            encoding="utf-8-sig",
        )
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--header-row",
            "2",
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

    def test_csv_sheet_title_is_sanitized(self) -> None:
        source = self.tmp / "a[b]c.csv"
        source.write_text("姓名\n张三\n", encoding="utf-8-sig")
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(str(source), "--output", str(output))

        self.assertEqual(code, 0, stderr)
        workbook = load_workbook(output)
        self.addCleanup(workbook.close)
        self.assertEqual(workbook.sheetnames, ["a_b_c"])

    def test_empty_csv_fails(self) -> None:
        source = self.tmp / "空.csv"
        source.write_text("", encoding="utf-8")
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(str(source), "--output", str(output))

        self.assertEqual(code, 1)
        self.assertIn("CSV 文件为空", stderr)
        self.assertFalse(output.exists())

    def test_csv_list_columns(self) -> None:
        source = self.tmp / "员工.csv"
        source.write_text(
            "姓名,,工号\n张三,忽略,1001\n",
            encoding="utf-8-sig",
        )

        code, stdout, stderr = run_cli(str(source), "--list-columns")

        self.assertEqual(code, 0, stderr)
        self.assertIn("工作表：员工（表头第 1 行）", stdout)
        self.assertIn("1\t姓名", stdout)
        self.assertIn("2\t(空)", stdout)
        self.assertIn("3\t工号", stdout)


if __name__ == "__main__":
    unittest.main()
