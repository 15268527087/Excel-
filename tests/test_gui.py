"""tkinter 界面冒烟测试；无图形环境时自动跳过。"""

from __future__ import annotations

import tempfile
import time
import unittest
from pathlib import Path

try:
    import tkinter as tk
    from excel_column_extractor.gui import ExcelExtractorApp
except ImportError:
    tk = None
    ExcelExtractorApp = None

from tests.helpers import (
    copy_fixture,
    make_multi_sheet_workbook,
    make_workbook,
)


class GuiTests(unittest.TestCase):
    def setUp(self) -> None:
        if tk is None or ExcelExtractorApp is None:
            self.skipTest("当前环境没有可用的 tkinter。")
        try:
            self.root = tk.Tk()
        except tk.TclError as exc:
            self.skipTest(f"当前环境无法创建 Tk 窗口：{exc}")
        self.root.withdraw()
        self.addCleanup(self._destroy_root)
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.tmp = Path(temporary.name)

    def _destroy_root(self) -> None:
        try:
            self.root.destroy()
        except tk.TclError:
            pass

    def _make_source(self) -> Path:
        source = self.tmp / "多表.xlsx"
        make_multi_sheet_workbook(
            source,
            [
                (
                    "员工",
                    [
                        ["姓名", "部门", "工号"],
                        ["张三", "技术部", 1001],
                    ],
                ),
                (
                    "汇总",
                    [
                        ["部门", "人数"],
                        ["技术部", 10],
                    ],
                ),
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
        return source

    def test_load_lists_visible_sheets_and_columns(self) -> None:
        app = ExcelExtractorApp(self.root)
        source = self._make_source()

        self.assertTrue(app.load_input(source))
        self.assertEqual(app.sheet_list.get(0, "end"), ("员工", "汇总"))
        self.assertEqual(app._selected_sheet_titles(), ["员工"])
        self.assertIn("1    姓名", app.column_list.get(0, "end"))

        app.include_hidden_var.set(True)
        app._on_include_hidden_changed()
        self.assertEqual(
            app.sheet_list.get(0, "end"),
            ("员工", "汇总", "隐藏表（隐藏）"),
        )

        request = app._build_request()
        self.assertEqual(request.sheet_names, ("员工",))
        self.assertEqual(request.output_format, "xlsx")
        self.assertEqual(request.output, self.tmp / "多表_columns.xlsx")

    def test_multi_sheet_request_uses_column_names(self) -> None:
        app = ExcelExtractorApp(self.root)
        app.load_input(self._make_source())
        app.sheet_list.selection_clear(0, "end")
        app.sheet_list.selection_set(0)
        app.sheet_list.selection_set(1)
        app._refresh_columns()
        app.column_list.selection_set(0)
        app.column_list.selection_set(2)

        request = app._build_request()

        self.assertEqual(request.sheet_names, ("员工", "汇总"))
        self.assertEqual(request.selectors, ("姓名", "工号"))
        self.assertEqual(request.output, self.tmp / "多表_columns.xlsx")

        app.format_var.set("csv")
        app._on_format_changed()
        request = app._build_request()
        self.assertEqual(request.output_format, "csv")
        self.assertEqual(request.output, self.tmp)

    def test_single_sheet_request_uses_column_indices(self) -> None:
        app = ExcelExtractorApp(self.root)
        app.load_input(self._make_source())
        app.column_list.selection_set(0)
        app.column_list.selection_set(2)

        request = app._build_request()

        self.assertEqual(request.selectors, ("#1", "#3"))

    def test_output_filename_and_sheet_output_mode(self) -> None:
        app = ExcelExtractorApp(self.root)
        app.load_input(self._make_source())
        app.sheet_list.selection_clear(0, "end")
        app.sheet_list.selection_set(0)
        app.sheet_list.selection_set(1)
        app.output_name_var.set("汇总结果")
        app.sheet_output_var.set("merge")

        request = app._build_request()
        self.assertEqual(request.output, self.tmp / "汇总结果.xlsx")

        app.sheet_output_var.set("separate")
        request = app._build_request()
        self.assertEqual(request.output, self.tmp)
        self.assertEqual(request.sheet_output, "separate")

    def test_per_sheet_column_selectors_are_passed(self) -> None:
        app = ExcelExtractorApp(self.root)
        app.load_input(self._make_source())
        app.sheet_list.selection_clear(0, "end")
        app.sheet_list.selection_set(0)
        app.sheet_list.selection_set(1)
        app._sheet_selectors["员工"] = ("#1", "#3")
        app._sheet_selectors["汇总"] = None

        request = app._build_request()

        self.assertEqual(
            request.selectors_by_sheet,
            {"员工": ("#1", "#3"), "汇总": None},
        )

    def test_header_options_are_passed(self) -> None:
        source = copy_fixture(
            "merged_header.xlsb",
            self.tmp / "merged_header.xlsb",
        )
        app = ExcelExtractorApp(self.root)
        self.assertTrue(app.load_input(source))
        app.header_auto_var.set(True)
        app.header_rows_var.set("2")
        app.fill_merged_var.set(True)
        app._update_header_entry_state()
        self.assertEqual(str(app.header_entry.cget("state")), "disabled")
        app._refresh_columns()
        app.sheet_list.selection_clear(0, "end")
        app.sheet_list.selection_set(0)

        request = app._build_request()

        self.assertTrue(request.header.auto)
        self.assertEqual(request.header.header_rows, 2)
        self.assertTrue(request.header.fill_merged)
        self.assertEqual(request.output_format, "xlsx")

    def test_advanced_options_are_passed(self) -> None:
        app = ExcelExtractorApp(self.root)
        app.load_input(self._make_source())
        app.csv_encoding_var.set("gb18030")
        app.csv_delimiter_var.set("semicolon")
        app.output_encoding_var.set("gb18030")
        app.output_delimiter_var.set("|")
        app.fixed_width_var.set(True)
        app.preserve_styles_var.set(True)
        app.keep_formulas_var.set(True)
        app.format_var.set("xlsx")

        request = app._build_request()

        self.assertEqual(request.csv_encoding, "gb18030")
        self.assertEqual(request.csv_delimiter, "semicolon")
        self.assertEqual(request.output_encoding, "gb18030")
        self.assertEqual(request.output_delimiter, "|")
        self.assertTrue(request.fixed_width)
        self.assertTrue(request.preserve_styles)
        self.assertTrue(request.keep_formulas)

    def test_gui_extraction_runs_in_background(self) -> None:
        app = ExcelExtractorApp(self.root)
        source = self.tmp / "单表.xlsx"
        make_workbook(source, [["姓名", "部门"], ["张三", "技术部"]])
        self.assertTrue(app.load_input(source))
        app.format_var.set("csv")
        app._on_format_changed()

        app._start_extraction()
        deadline = time.monotonic() + 10
        while app._processing and time.monotonic() < deadline:
            self.root.update()
            time.sleep(0.02)
        self.root.update()

        self.assertFalse(app._processing)
        output = self.tmp / "单表_columns.csv"
        self.assertTrue(output.is_file())
        self.assertIn("提取完成", app.status_var.get())
        self.assertIn("输出文件", app.log_text.get("1.0", "end"))


if __name__ == "__main__":
    unittest.main()
