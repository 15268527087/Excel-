"""列选择规则单元测试。"""

from __future__ import annotations

import unittest

from excel_column_extractor.errors import ExcelExtractionError
from excel_column_extractor.extractor import normalize_header, plan_columns


class NormalizeHeaderTests(unittest.TestCase):
    def test_trim_and_blank(self) -> None:
        self.assertEqual(normalize_header("  姓名  "), "姓名")
        self.assertIsNone(normalize_header(""))
        self.assertIsNone(normalize_header(" \t "))
        self.assertIsNone(normalize_header(None))

    def test_non_string_header(self) -> None:
        self.assertEqual(normalize_header(2024), "2024")
        self.assertEqual(normalize_header(False), "False")


class PlanColumnsTests(unittest.TestCase):
    def test_default_uses_all_named_columns(self) -> None:
        selection = plan_columns(("姓名", None, "   ", "部门", "工号"))
        self.assertEqual(selection.indices, (1, 4, 5))
        self.assertEqual(selection.headers, ("姓名", "部门", "工号"))

    def test_default_keeps_duplicate_headers(self) -> None:
        selection = plan_columns(("姓名", " 姓名 ", "部门"))
        self.assertEqual(selection.indices, (1, 2, 3))
        self.assertEqual(selection.headers, ("姓名", " 姓名 ", "部门"))

    def test_names_preserve_requested_order_and_original_header(self) -> None:
        selection = plan_columns(
            (" 姓名 ", "部门", "工号"),
            ("工号", "姓名"),
        )
        self.assertEqual(selection.indices, (3, 1))
        self.assertEqual(selection.headers, ("工号", " 姓名 "))

    def test_mix_name_and_index(self) -> None:
        selection = plan_columns(("姓名", "部门", "工号"), ("姓名", "#3"))
        self.assertEqual(selection.indices, (1, 3))
        self.assertEqual(selection.headers, ("姓名", "工号"))

    def test_blank_header_by_index(self) -> None:
        selection = plan_columns(("姓名", None, "部门"), ("#2",))
        self.assertEqual(selection.indices, (2,))
        self.assertEqual(selection.headers, (None,))

    def test_duplicate_name_requires_index(self) -> None:
        headers = ("姓名", " 姓名 ", "部门")
        with self.assertRaisesRegex(ExcelExtractionError, "对应多个列"):
            plan_columns(headers, ("姓名",))

        selection = plan_columns(headers, ("#2",))
        self.assertEqual(selection.indices, (2,))
        self.assertEqual(selection.headers, (" 姓名 ",))

    def test_missing_name(self) -> None:
        with self.assertRaisesRegex(ExcelExtractionError, "找不到列名"):
            plan_columns(("姓名", "部门"), ("工号",))

    def test_name_matching_is_case_sensitive(self) -> None:
        with self.assertRaisesRegex(ExcelExtractionError, "找不到列名"):
            plan_columns(("Name",), ("name",))

    def test_numeric_header_can_be_selected_as_text(self) -> None:
        selection = plan_columns((2024, "部门"), ("2024",))
        self.assertEqual(selection.indices, (1,))
        self.assertEqual(selection.headers, (2024,))

    def test_index_out_of_range(self) -> None:
        with self.assertRaisesRegex(ExcelExtractionError, "超出了工作表范围"):
            plan_columns(("姓名", "部门"), ("#3",))

    def test_index_must_start_at_one(self) -> None:
        with self.assertRaisesRegex(ExcelExtractionError, "必须从 1 开始"):
            plan_columns(("姓名", "部门"), ("#0",))

    def test_duplicate_selection_is_rejected(self) -> None:
        with self.assertRaisesRegex(ExcelExtractionError, "被重复选择"):
            plan_columns(("姓名", "部门"), ("姓名", "#1"))

    def test_no_named_columns_in_default_mode(self) -> None:
        with self.assertRaisesRegex(ExcelExtractionError, "没有非空列名"):
            plan_columns((None, "   "))

    def test_empty_selector_list(self) -> None:
        with self.assertRaisesRegex(ExcelExtractionError, "至少指定一个"):
            plan_columns(("姓名",), [])

    def test_empty_selector_value(self) -> None:
        with self.assertRaisesRegex(ExcelExtractionError, "不能为空"):
            plan_columns(("姓名",), ("   ",))

    def test_empty_header_values(self) -> None:
        with self.assertRaisesRegex(ExcelExtractionError, "没有可用的列"):
            plan_columns(())


if __name__ == "__main__":
    unittest.main()
