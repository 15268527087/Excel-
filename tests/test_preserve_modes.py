"""保留样式、保留公式的专用输出模式测试。"""

from __future__ import annotations

import re
import tempfile
import unittest
import zipfile
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from tests.helpers import copy_fixture, run_cli


class PreserveModeTests(unittest.TestCase):
    def setUp(self) -> None:
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.tmp = Path(temporary.name)
        self.source = self.tmp / "样式.xlsx"
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "数据"
        worksheet.append(["姓名", "金额", "合计"])
        worksheet.append(["张三", 10, "=B2*2"])
        for cell in worksheet[1]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="FFFF00")
        worksheet["A2"].font = Font(italic=True)
        worksheet["B2"].number_format = "0.00"
        worksheet["C2"].number_format = "0.00"
        worksheet.column_dimensions["A"].width = 24
        worksheet.column_dimensions["B"].width = 18
        worksheet.row_dimensions[2].height = 27
        workbook.save(self.source)
        workbook.close()

    def _read_output(self, target: Path) -> Workbook:
        workbook = load_workbook(target)
        self.addCleanup(workbook.close)
        return workbook

    def test_preserve_styles_and_formulas(self) -> None:
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(self.source),
            "--columns",
            "姓名",
            "合计",
            "--preserve-styles",
            "--keep-formulas",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        workbook = self._read_output(output)
        worksheet = workbook["数据"]
        self.assertEqual(worksheet["A1"].value, "姓名")
        self.assertEqual(worksheet["B1"].value, "合计")
        self.assertTrue(worksheet["A1"].font.bold)
        self.assertTrue(worksheet["B1"].font.bold)
        self.assertEqual(worksheet["A1"].fill.fgColor.rgb[-6:], "FFFF00")
        self.assertTrue(worksheet["A2"].font.italic)
        self.assertEqual(worksheet["A2"].value, "张三")
        self.assertEqual(worksheet["B2"].value, "=B2*2")
        self.assertEqual(worksheet["B2"].number_format, "0.00")
        self.assertEqual(worksheet.column_dimensions["A"].width, 24)
        self.assertEqual(worksheet.row_dimensions[2].height, 27)

    def test_keep_formulas_without_styles(self) -> None:
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(self.source),
            "--columns",
            "姓名",
            "合计",
            "--keep-formulas",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        workbook = self._read_output(output)
        worksheet = workbook["数据"]
        self.assertEqual(worksheet["B2"].value, "=B2*2")
        self.assertFalse(worksheet["A1"].font.bold)
        self.assertFalse(worksheet["A2"].font.italic)

    def test_style_mode_tolerates_empty_fill_element(self) -> None:
        source = self.tmp / "空fill.xlsx"
        with zipfile.ZipFile(self.source, "r") as source_zip:
            with zipfile.ZipFile(source, "w", zipfile.ZIP_DEFLATED) as target_zip:
                for item in source_zip.infolist():
                    data = source_zip.read(item.filename)
                    if item.filename == "xl/styles.xml":
                        text = data.decode("utf-8")
                        text, replaced = re.subn(
                            r"<fill>\s*<patternFill\s*/>\s*</fill>",
                            "<fill/>",
                            text,
                            count=1,
                        )
                        self.assertEqual(replaced, 1)
                        data = text.encode("utf-8")
                    target_zip.writestr(item, data)
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--preserve-styles",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        workbook = self._read_output(output)
        worksheet = workbook["数据"]
        self.assertTrue(worksheet["A1"].font.bold)
        self.assertEqual(worksheet["A2"].value, "张三")

    def test_preserve_mode_rejects_legacy_input(self) -> None:
        source = copy_fixture("legacy.xls", self.tmp / "legacy.xls")
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--preserve-styles",
            "--output",
            str(output),
        )

        self.assertEqual(code, 1)
        self.assertIn("仅支持 .xlsx 和 .xlsm", stderr)
        self.assertFalse(output.exists())

    def test_preserve_mode_requires_xlsx_output(self) -> None:
        output = self.tmp / "结果.csv"

        code, _, stderr = run_cli(
            str(self.source),
            "--preserve-styles",
            "--format",
            "csv",
            "--output",
            str(output),
        )

        self.assertEqual(code, 1)
        self.assertIn("仅支持输出 .xlsx", stderr)
        self.assertFalse(output.exists())


if __name__ == "__main__":
    unittest.main()
