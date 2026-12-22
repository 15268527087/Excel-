"""端到端提取行为测试。"""

from __future__ import annotations

import tempfile
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

from tests.helpers import (
    add_cached_formula_value,
    make_workbook,
    read_rows,
    run_cli,
    sha256_file,
)


class ExtractionTests(unittest.TestCase):
    def setUp(self) -> None:
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.tmp = Path(temporary.name)

    def test_default_extracts_all_named_columns_and_preserves_types(self) -> None:
        source = self.tmp / "员工表.xlsx"
        rows = [
            ["姓名", "部门", "入职日期", "在职", "工号"],
            ["张三", "技术部", datetime(2024, 1, 2, 3, 4, 5), True, 1001],
            ["李四", "市场部", datetime(2024, 2, 3), False, 1002],
        ]
        make_workbook(source, rows)
        source_hash = sha256_file(source)
        source_mtime = source.stat().st_mtime_ns

        code, stdout, stderr = run_cli(str(source))

        self.assertEqual(code, 0, stderr)
        output = self.tmp / "员工表_columns.xlsx"
        self.assertTrue(output.is_file())
        self.assertEqual(read_rows(output), rows)
        self.assertIsInstance(read_rows(output)[1][2], datetime)
        self.assertIsInstance(read_rows(output)[1][3], bool)
        self.assertIn("已提取 5 列，写入 2 行数据", stdout)
        self.assertEqual(sha256_file(source), source_hash)
        self.assertEqual(source.stat().st_mtime_ns, source_mtime)

        workbook = load_workbook(output)
        self.addCleanup(workbook.close)
        self.assertEqual(workbook.sheetnames, ["数据"])

    def test_default_skips_blank_headers(self) -> None:
        source = self.tmp / "含空表头.xlsx"
        make_workbook(
            source,
            [
                ["姓名", None, "部门"],
                ["张三", "不应被默认提取", "技术部"],
            ],
        )
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(str(source), "--output", str(output))

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(output),
            [["姓名", "部门"], ["张三", "技术部"]],
        )

    def test_select_columns_by_name_and_preserve_requested_order(self) -> None:
        source = self.tmp / "员工表.xlsx"
        make_workbook(
            source,
            [
                ["姓名", "部门", "工号"],
                ["张三", "技术部", 1001],
                ["李四", "市场部", 1002],
            ],
        )
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--columns",
            "工号",
            "姓名",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(output),
            [["工号", "姓名"], [1001, "张三"], [1002, "李四"]],
        )

    def test_mix_column_name_and_index(self) -> None:
        source = self.tmp / "员工表.xlsx"
        make_workbook(
            source,
            [
                ["姓名", "部门", "工号"],
                ["张三", "技术部", 1001],
            ],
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
            [["姓名", "工号"], ["张三", 1001]],
        )

    def test_header_row_can_be_configured(self) -> None:
        source = self.tmp / "带标题.xlsx"
        make_workbook(
            source,
            [
                ["2024 年员工表"],
                ["姓名", "部门"],
                ["张三", "技术部"],
            ],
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

    def _make_hidden_first_sheet_workbook(self, path: Path) -> None:
        workbook = Workbook()
        hidden = workbook.active
        hidden.title = "隐藏表"
        hidden.append(["姓名", "部门"])
        hidden.append(["张三", "技术部"])
        hidden.sheet_state = "hidden"

        visible = workbook.create_sheet("可见表")
        visible.append(["姓名", "部门"])
        visible.append(["李四", "市场部"])

        workbook.save(path)
        workbook.close()

    def test_default_sheet_is_first_visible_sheet(self) -> None:
        source = self.tmp / "多工作表.xlsx"
        self._make_hidden_first_sheet_workbook(source)
        output = self.tmp / "可见结果.xlsx"

        code, _, stderr = run_cli(str(source), "--output", str(output))

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(output, "可见表"),
            [["姓名", "部门"], ["李四", "市场部"]],
        )
        workbook = load_workbook(output)
        self.addCleanup(workbook.close)
        self.assertEqual(workbook.sheetnames, ["可见表"])

    def test_hidden_sheet_can_be_selected_by_name_or_index(self) -> None:
        source = self.tmp / "多工作表.xlsx"
        self._make_hidden_first_sheet_workbook(source)
        by_name = self.tmp / "按名称.xlsx"
        by_index = self.tmp / "按序号.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--sheet",
            "隐藏表",
            "--output",
            str(by_name),
        )
        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(by_name, "隐藏表"),
            [["姓名", "部门"], ["张三", "技术部"]],
        )

        code, _, stderr = run_cli(
            str(source),
            "--sheet-index",
            "1",
            "--output",
            str(by_index),
        )
        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(by_index, "隐藏表"),
            [["姓名", "部门"], ["张三", "技术部"]],
        )

    def test_sheet_name_is_case_insensitive(self) -> None:
        source = self.tmp / "工作表.xlsx"
        make_workbook(
            source,
            [["姓名", "部门"], ["张三", "技术部"]],
            title="Summary",
        )
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--sheet",
            "summary",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(read_rows(output, "Summary"), [["姓名", "部门"], ["张三", "技术部"]])

    def test_blank_rows_are_preserved_but_trailing_blanks_removed(self) -> None:
        source = self.tmp / "空行.xlsx"
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "数据"
        for row in [
            ["姓名", "备注", "工号"],
            [None, "说明一", None],
            ["甲", "隐藏行", 1],
            [None, None, None],
            ["乙", "可见行", 2],
            [None, "说明六", None],
            [None, None, None],
        ]:
            worksheet.append(row)
        worksheet.row_dimensions[3].hidden = True
        workbook.save(source)
        workbook.close()
        output = self.tmp / "结果.xlsx"

        code, stdout, stderr = run_cli(
            str(source),
            "--columns",
            "姓名",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(output),
            [["姓名"], [None], ["甲"], [None], ["乙"]],
        )
        self.assertIn("写入 4 行数据", stdout)

    def test_hidden_column_values_are_included(self) -> None:
        source = self.tmp / "隐藏列.xlsx"
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "数据"
        worksheet.append(["姓名", "备注"])
        worksheet.append(["张三", "秘密"])
        worksheet.column_dimensions["B"].hidden = True
        workbook.save(source)
        workbook.close()
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(str(source), "--output", str(output))

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(output),
            [["姓名", "备注"], ["张三", "秘密"]],
        )

    def test_only_header_when_no_data_rows(self) -> None:
        source = self.tmp / "只有表头.xlsx"
        make_workbook(source, [["姓名", "部门"]])
        output = self.tmp / "结果.xlsx"

        code, stdout, stderr = run_cli(str(source), "--output", str(output))

        self.assertEqual(code, 0, stderr)
        self.assertEqual(read_rows(output), [["姓名", "部门"]])
        self.assertIn("写入 0 行数据", stdout)

    def test_duplicate_headers_require_index_selection(self) -> None:
        source = self.tmp / "重名表头.xlsx"
        make_workbook(
            source,
            [
                ["姓名", "姓名", "部门"],
                ["张三", "李四", "技术部"],
            ],
        )
        failed_output = self.tmp / "失败.xlsx"
        successful_output = self.tmp / "成功.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--columns",
            "姓名",
            "--output",
            str(failed_output),
        )
        self.assertEqual(code, 1)
        self.assertIn("对应多个列", stderr)
        self.assertFalse(failed_output.exists())

        code, _, stderr = run_cli(
            str(source),
            "--columns",
            "#2",
            "--output",
            str(successful_output),
        )
        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(successful_output),
            [["姓名"], ["李四"]],
        )

    def test_existing_output_is_not_overwritten_without_force(self) -> None:
        source = self.tmp / "员工表.xlsx"
        make_workbook(
            source,
            [["姓名", "部门"], ["张三", "技术部"]],
        )
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(str(source), "--output", str(output))
        self.assertEqual(code, 0, stderr)
        output.write_text("已存在的内容", encoding="utf-8")

        code, _, stderr = run_cli(str(source), "--output", str(output))
        self.assertEqual(code, 1)
        self.assertIn("已存在", stderr)
        self.assertEqual(output.read_text(encoding="utf-8"), "已存在的内容")

        code, _, stderr = run_cli(
            str(source),
            "--output",
            str(output),
            "--force",
        )
        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(output),
            [["姓名", "部门"], ["张三", "技术部"]],
        )

    def test_output_cannot_be_the_source_file(self) -> None:
        source = self.tmp / "员工表.xlsx"
        make_workbook(
            source,
            [["姓名", "部门"], ["张三", "技术部"]],
        )
        source_hash = sha256_file(source)

        code, _, stderr = run_cli(
            str(source),
            "--output",
            str(source),
            "--force",
        )

        self.assertEqual(code, 1)
        self.assertIn("不能与源文件相同", stderr)
        self.assertEqual(sha256_file(source), source_hash)

    def test_missing_column_does_not_create_output(self) -> None:
        source = self.tmp / "员工表.xlsx"
        make_workbook(
            source,
            [["姓名", "部门"], ["张三", "技术部"]],
        )
        output = self.tmp / "不应存在.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--columns",
            "不存在",
            "--output",
            str(output),
        )

        self.assertEqual(code, 1)
        self.assertIn("找不到列名", stderr)
        self.assertFalse(output.exists())

    def test_list_columns_does_not_create_output(self) -> None:
        source = self.tmp / "员工表.xlsx"
        make_workbook(
            source,
            [
                ["姓名", None, "部门"],
                ["张三", "忽略", "技术部"],
            ],
        )

        code, stdout, stderr = run_cli(str(source), "--list-columns")

        self.assertEqual(code, 0, stderr)
        self.assertIn("工作表：数据（表头第 1 行）", stdout)
        self.assertIn("列号\t列名", stdout)
        self.assertIn("1\t姓名", stdout)
        self.assertIn("2\t(空)", stdout)
        self.assertIn("3\t部门", stdout)
        self.assertFalse((self.tmp / "员工表_columns.xlsx").exists())

    def test_no_named_headers_default_mode_fails(self) -> None:
        source = self.tmp / "无表头.xlsx"
        make_workbook(
            source,
            [[None, "   "], ["值", "其他"]],
        )
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(str(source), "--output", str(output))

        self.assertEqual(code, 1)
        self.assertIn("没有非空列名", stderr)
        self.assertFalse(output.exists())

    def test_blank_header_can_be_selected_by_index(self) -> None:
        source = self.tmp / "空表头.xlsx"
        make_workbook(
            source,
            [
                ["姓名", None, "部门"],
                ["张三", "按列号取出", "技术部"],
            ],
        )
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--columns",
            "#2",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(read_rows(output), [[None], ["按列号取出"]])

    def test_chinese_directory_and_filename(self) -> None:
        directory = self.tmp / "中文目录"
        directory.mkdir()
        source = directory / "员工信息.xlsx"
        make_workbook(
            source,
            [["姓名", "部门"], ["张三", "技术部"]],
        )
        output = directory / "提取结果.xlsx"

        code, _, stderr = run_cli(str(source), "--output", str(output))

        self.assertEqual(code, 0, stderr)
        self.assertEqual(
            read_rows(output),
            [["姓名", "部门"], ["张三", "技术部"]],
        )

    def test_formula_without_cache_is_not_reevaluated(self) -> None:
        source = self.tmp / "公式无缓存.xlsx"
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "数据"
        worksheet.append(["数量", "金额", "合计"])
        worksheet.append([2, 3, "=A2+B2"])
        workbook.save(source)
        workbook.close()
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--columns",
            "合计",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(read_rows(output), [["合计"]])

    def test_formula_cached_value_is_used(self) -> None:
        source = self.tmp / "公式有缓存.xlsx"
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "数据"
        worksheet.append(["数量", "金额", "合计"])
        worksheet.append([2, 3, "=A2+B2"])
        workbook.save(source)
        workbook.close()
        add_cached_formula_value(source, "C2", "A2+B2", "5")
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--columns",
            "合计",
            "--output",
            str(output),
        )

        self.assertEqual(code, 0, stderr)
        self.assertEqual(read_rows(output), [["合计"], [5]])


if __name__ == "__main__":
    unittest.main()
