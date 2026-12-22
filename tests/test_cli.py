"""命令行参数、错误路径和模块入口测试。"""

from __future__ import annotations

import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from tests.helpers import make_workbook, read_rows, run_cli


class CliArgumentTests(unittest.TestCase):
    def test_help_lists_core_options(self) -> None:
        code, stdout, _ = run_cli("--help")
        self.assertEqual(code, 0)
        self.assertIn("--columns", stdout)
        self.assertIn("--list-columns", stdout)
        self.assertIn("--sheet-index", stdout)
        self.assertIn("--all-sheets", stdout)
        self.assertIn("--format", stdout)
        self.assertIn("#N", stdout)

    def test_version(self) -> None:
        code, stdout, _ = run_cli("--version")
        self.assertEqual(code, 0)
        self.assertIn("excel-extract 0.3.0", stdout)

    def test_sheet_and_sheet_index_are_mutually_exclusive(self) -> None:
        code, _, stderr = run_cli(
            "example.xlsx",
            "--sheet",
            "汇总",
            "--sheet-index",
            "1",
        )
        self.assertEqual(code, 2)
        self.assertIn("not allowed with argument", stderr)

    def test_header_row_must_be_positive(self) -> None:
        code, _, _ = run_cli("example.xlsx", "--header-row", "0")
        self.assertEqual(code, 2)

    def test_columns_requires_at_least_one_value(self) -> None:
        code, _, _ = run_cli("example.xlsx", "--columns")
        self.assertEqual(code, 2)

    def test_list_columns_conflicts_with_columns(self) -> None:
        code, _, stderr = run_cli(
            "example.xlsx",
            "--list-columns",
            "--columns",
            "姓名",
        )
        self.assertEqual(code, 2)
        self.assertIn("不能与", stderr)

    def test_list_columns_conflicts_with_output(self) -> None:
        code, _, stderr = run_cli(
            "example.xlsx",
            "--list-columns",
            "--output",
            "结果.xlsx",
        )
        self.assertEqual(code, 2)
        self.assertIn("不能与", stderr)

    def test_include_hidden_requires_all_sheets(self) -> None:
        code, _, _ = run_cli("example.xlsx", "--include-hidden")
        self.assertEqual(code, 2)

    def test_all_sheets_and_sheet_are_mutually_exclusive(self) -> None:
        code, _, _ = run_cli(
            "example.xlsx",
            "--all-sheets",
            "--sheet",
            "汇总",
        )
        self.assertEqual(code, 2)


class CliErrorTests(unittest.TestCase):
    def setUp(self) -> None:
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.tmp = Path(temporary.name)

    def test_missing_input_file(self) -> None:
        code, _, stderr = run_cli(str(self.tmp / "不存在.xlsx"))
        self.assertEqual(code, 1)
        self.assertIn("输入文件不存在", stderr)

    def test_unsupported_extension(self) -> None:
        source = self.tmp / "新格式.txt"
        source.write_bytes(b"not a supported workbook")
        code, _, stderr = run_cli(str(source))
        self.assertEqual(code, 1)
        self.assertIn(
            "支持 .xlsx、.xlsm、.xlsb、.xls、.ods 和 .csv",
            stderr,
        )

    def test_corrupt_xlsx(self) -> None:
        source = self.tmp / "损坏.xlsx"
        source.write_text("这不是 Excel 文件", encoding="utf-8")
        code, _, stderr = run_cli(str(source))
        self.assertEqual(code, 1)
        self.assertIn("无法读取工作簿", stderr)

    def test_output_directory_must_exist(self) -> None:
        source = self.tmp / "员工表.xlsx"
        make_workbook(source, [["姓名"], ["张三"]])
        output = self.tmp / "不存在目录" / "结果.xlsx"

        code, _, stderr = run_cli(str(source), "--output", str(output))

        self.assertEqual(code, 1)
        self.assertIn("输出目录不存在", stderr)
        self.assertFalse(output.exists())

    def test_unknown_output_suffix_requires_format(self) -> None:
        source = self.tmp / "员工表.xlsx"
        make_workbook(source, [["姓名"], ["张三"]])
        output = self.tmp / "结果.dat"

        code, _, stderr = run_cli(str(source), "--output", str(output))

        self.assertEqual(code, 1)
        self.assertIn("无法从输出路径推断输出格式", stderr)
        self.assertFalse(output.exists())

    def test_format_and_output_suffix_must_agree(self) -> None:
        source = self.tmp / "员工表.xlsx"
        make_workbook(source, [["姓名"], ["张三"]])
        output = self.tmp / "结果.xlsx"

        code, _, stderr = run_cli(
            str(source),
            "--format",
            "csv",
            "--output",
            str(output),
        )

        self.assertEqual(code, 1)
        self.assertIn("扩展名与 --format csv 不一致", stderr)
        self.assertFalse(output.exists())


class ModuleEntryTests(unittest.TestCase):
    def test_python_module_entrypoint_runs(self) -> None:
        project_root = Path(__file__).resolve().parents[1]
        environment = os.environ.copy()
        existing_pythonpath = environment.get("PYTHONPATH")
        pythonpath_parts = [str(project_root / "src")]
        if existing_pythonpath:
            pythonpath_parts.append(existing_pythonpath)
        environment["PYTHONPATH"] = os.pathsep.join(pythonpath_parts)
        environment["PYTHONUTF8"] = "1"

        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        tmp = Path(temporary.name)
        source = tmp / "员工表.xlsx"
        make_workbook(
            source,
            [
                ["姓名", "部门", "工号"],
                ["张三", "技术部", 1001],
            ],
        )
        output = tmp / "结果.xlsx"

        completed = subprocess.run(
            [
                sys.executable,
                "-m",
                "excel_column_extractor",
                str(source),
                "--columns",
                "姓名",
                "#3",
                "--output",
                str(output),
            ],
            cwd=project_root,
            env=environment,
            capture_output=True,
            text=True,
            encoding="utf-8",
        )

        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertIn("已提取 2 列", completed.stdout)
        self.assertEqual(
            read_rows(output),
            [["姓名", "工号"], ["张三", 1001]],
        )


if __name__ == "__main__":
    unittest.main()
