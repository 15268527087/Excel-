"""tkinter 图形界面。"""

from __future__ import annotations

import os
import queue
import threading
import traceback
from pathlib import Path
from tkinter import filedialog, ttk
import tkinter as tk
from typing import Any

from .errors import ExcelExtractionError
from .extractor import display_header, normalize_header
from .header import HeaderOptions
from .output import OUTPUT_FORMATS, TABULAR_FORMATS
from .service import (
    ExtractionRequest,
    ExtractionResult,
    default_output_target,
    inspect_header,
    inspect_sheets,
    resolve_sheet_output_mode,
    run_extraction,
)
from .sources import SheetInfo

INPUT_FILETYPES = [
    ("支持的文件", "*.xlsx *.xlsm *.xlsb *.xls *.ods *.csv"),
    ("Excel 工作簿", "*.xlsx *.xlsm *.xlsb *.xls"),
    ("OpenDocument 表格", "*.ods"),
    ("CSV 文件", "*.csv"),
    ("所有文件", "*.*"),
]


class ExcelExtractorApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Excel 列提取工具")
        self.root.geometry("1000x800")
        self.root.minsize(880, 740)

        self.input_var = tk.StringVar()
        self.output_dir_var = tk.StringVar()
        self.output_name_var = tk.StringVar()
        self.format_var = tk.StringVar(value="xlsx")
        self.sheet_output_var = tk.StringVar(value="auto")
        self.header_row_var = tk.StringVar(value="1")
        self.header_auto_var = tk.BooleanVar(value=False)
        self.header_rows_var = tk.StringVar(value="1")
        self.fill_merged_var = tk.BooleanVar(value=False)
        self.header_separator_var = tk.StringVar(value=" / ")
        self.include_hidden_var = tk.BooleanVar(value=False)
        self.force_var = tk.BooleanVar(value=False)
        self.csv_encoding_var = tk.StringVar()
        self.csv_delimiter_var = tk.StringVar()
        self.output_encoding_var = tk.StringVar(value="utf-8-sig")
        self.output_delimiter_var = tk.StringVar()
        self.fixed_width_var = tk.BooleanVar(value=False)
        self.preserve_styles_var = tk.BooleanVar(value=False)
        self.keep_formulas_var = tk.BooleanVar(value=False)
        self.status_var = tk.StringVar(value="请选择输入文件。")
        self.format_hint_var = tk.StringVar()
        self.column_hint_var = tk.StringVar()

        self._input_path: Path | None = None
        self._sheets: list[SheetInfo] = []
        self._shown_sheets: list[SheetInfo] = []
        self._column_entries: list[tuple[int, str | None]] = []
        self._sheet_selectors: dict[str, tuple[str, ...] | None] = {}
        self._columns_context: tuple[str, HeaderOptions] | None = None
        self._processing = False
        self._worker_thread: threading.Thread | None = None
        self._queue: queue.Queue[tuple[str, Any]] = queue.Queue()

        self._configure_style()
        self._build_ui()
        self._update_header_entry_state()
        self._update_format_hint()

    def _configure_style(self) -> None:
        style = ttk.Style(self.root)
        style.configure(
            "Title.TLabel",
            font=("Microsoft YaHei UI", 16, "bold"),
        )
        style.configure("Hint.TLabel", foreground="#555555")

    def _build_ui(self) -> None:
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

        container = ttk.Frame(self.root, padding=14)
        container.grid(row=0, column=0, sticky="nsew")
        container.columnconfigure(0, weight=1)
        container.rowconfigure(5, weight=1)

        heading_frame = ttk.Frame(container)
        heading_frame.grid(row=0, column=0, sticky="ew")
        ttk.Label(
            heading_frame,
            text="Excel 列提取工具",
            style="Title.TLabel",
        ).pack(anchor="w")
        ttk.Label(
            heading_frame,
            text=(
                "支持 .xlsx/.xlsm/.xlsb/.xls/.ods/.csv；"
                "可导出 xlsx/xls/ods/csv/txt。"
            ),
            style="Hint.TLabel",
        ).pack(anchor="w", pady=(2, 0))

        self._build_file_frame(container)
        self._build_sheet_and_column_frames(container)
        self._build_options_frame(container)
        self._build_action_frame(container)
        self._build_log_frame(container)

    def _build_file_frame(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(parent, text="1. 输入文件", padding=10)
        frame.grid(row=1, column=0, sticky="ew", pady=(12, 6))
        frame.columnconfigure(1, weight=1)

        ttk.Label(frame, text="文件").grid(row=0, column=0, sticky="w", padx=(0, 8))
        self.input_entry = ttk.Entry(
            frame,
            textvariable=self.input_var,
            state="readonly",
        )
        self.input_entry.grid(row=0, column=1, sticky="ew")
        ttk.Button(
            frame,
            text="浏览...",
            command=self._browse_input,
        ).grid(row=0, column=2, sticky="w", padx=(8, 0))

    def _build_sheet_and_column_frames(self, parent: ttk.Frame) -> None:
        lists_frame = ttk.Frame(parent)
        lists_frame.grid(row=2, column=0, sticky="nsew", pady=6)
        lists_frame.columnconfigure(0, weight=1)
        lists_frame.columnconfigure(1, weight=1)

        sheet_frame = ttk.LabelFrame(lists_frame, text="2. 工作表", padding=8)
        sheet_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 4))
        sheet_frame.columnconfigure(0, weight=1)
        sheet_frame.rowconfigure(0, weight=1)

        self.sheet_list = tk.Listbox(
            sheet_frame,
            selectmode=tk.EXTENDED,
            exportselection=False,
            height=5,
            activestyle="none",
        )
        self.sheet_list.grid(row=0, column=0, sticky="nsew")
        sheet_scroll = ttk.Scrollbar(
            sheet_frame,
            orient="vertical",
            command=self.sheet_list.yview,
        )
        sheet_scroll.grid(row=0, column=1, sticky="ns")
        self.sheet_list.configure(yscrollcommand=sheet_scroll.set)

        sheet_controls = ttk.Frame(sheet_frame)
        sheet_controls.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        ttk.Button(
            sheet_controls,
            text="全选",
            width=8,
            command=self._select_all_sheets,
        ).pack(side="left")
        ttk.Button(
            sheet_controls,
            text="全不选",
            width=8,
            command=self._clear_sheet_selection,
        ).pack(side="left", padx=(6, 0))
        ttk.Checkbutton(
            sheet_controls,
            text="包含隐藏工作表",
            variable=self.include_hidden_var,
            command=self._on_include_hidden_changed,
        ).pack(side="right")

        column_frame = ttk.LabelFrame(lists_frame, text="3. 列", padding=8)
        column_frame.grid(row=0, column=1, sticky="nsew", padx=(4, 0))
        column_frame.columnconfigure(0, weight=1)
        column_frame.rowconfigure(0, weight=1)

        self.column_list = tk.Listbox(
            column_frame,
            selectmode=tk.EXTENDED,
            exportselection=False,
            height=5,
            activestyle="none",
        )
        self.column_list.grid(row=0, column=0, sticky="nsew")
        column_scroll = ttk.Scrollbar(
            column_frame,
            orient="vertical",
            command=self.column_list.yview,
        )
        column_scroll.grid(row=0, column=1, sticky="ns")
        self.column_list.configure(yscrollcommand=column_scroll.set)

        ttk.Label(
            column_frame,
            textvariable=self.column_hint_var,
            style="Hint.TLabel",
            wraplength=420,
        ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(6, 0))
        ttk.Button(
            column_frame,
            text="按工作表设置列...",
            command=self._open_per_sheet_columns,
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(6, 0))

        self.sheet_list.bind("<<ListboxSelect>>", self._on_sheet_selection)
        self.column_hint_var.set("选择一个工作表后可查看列。")

    def _build_options_frame(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(parent, text="4. 输出设置", padding=10)
        frame.grid(row=3, column=0, sticky="ew", pady=6)
        frame.columnconfigure(1, weight=1)
        frame.columnconfigure(3, weight=1)

        ttk.Label(frame, text="表头行").grid(row=0, column=0, sticky="w")
        self.header_entry = ttk.Entry(
            frame,
            textvariable=self.header_row_var,
            width=6,
        )
        self.header_entry.grid(row=0, column=1, sticky="w", padx=(8, 10))
        self.header_entry.bind("<FocusOut>", self._on_header_row_changed)
        self.header_entry.bind("<Return>", self._on_header_row_changed)

        self.header_auto_check = ttk.Checkbutton(
            frame,
            text="自动检测",
            variable=self.header_auto_var,
            command=self._on_header_auto_changed,
        )
        self.header_auto_check.grid(row=0, column=2, sticky="w")

        ttk.Label(frame, text="表头行数").grid(
            row=0,
            column=3,
            sticky="w",
            padx=(16, 0),
        )
        self.header_rows_entry = ttk.Entry(
            frame,
            textvariable=self.header_rows_var,
            width=5,
        )
        self.header_rows_entry.grid(row=0, column=4, sticky="w", padx=(8, 10))
        self.header_rows_entry.bind("<FocusOut>", self._on_header_rows_changed)
        self.header_rows_entry.bind("<Return>", self._on_header_rows_changed)

        ttk.Checkbutton(
            frame,
            text="填充合并表头",
            variable=self.fill_merged_var,
            command=self._on_header_option_changed,
        ).grid(row=0, column=5, sticky="w")

        ttk.Label(frame, text="输出格式").grid(row=1, column=0, sticky="w", pady=(10, 0))
        self.format_box = ttk.Combobox(
            frame,
            textvariable=self.format_var,
            values=OUTPUT_FORMATS,
            state="readonly",
            width=8,
        )
        self.format_box.grid(
            row=1,
            column=1,
            sticky="w",
            padx=(8, 10),
            pady=(10, 0),
        )
        self.format_box.bind("<<ComboboxSelected>>", self._on_format_changed)

        ttk.Label(frame, text="多表输出").grid(
            row=1,
            column=2,
            sticky="w",
            pady=(10, 0),
        )
        output_mode_frame = ttk.Frame(frame)
        output_mode_frame.grid(
            row=1,
            column=3,
            columnspan=3,
            sticky="w",
            pady=(10, 0),
        )
        for label, value in [
            ("自动", "auto"),
            ("合并", "merge"),
            ("拆分", "separate"),
        ]:
            ttk.Radiobutton(
                output_mode_frame,
                text=label,
                value=value,
                variable=self.sheet_output_var,
                command=self._on_sheet_output_changed,
            ).pack(side="left", padx=(0, 12))

        ttk.Label(frame, text="输出目录").grid(
            row=2,
            column=0,
            sticky="w",
            pady=(10, 0),
        )
        self.output_entry = ttk.Entry(frame, textvariable=self.output_dir_var)
        self.output_entry.grid(
            row=2,
            column=1,
            columnspan=3,
            sticky="ew",
            padx=(8, 10),
            pady=(10, 0),
        )
        ttk.Button(
            frame,
            text="选择目录...",
            command=self._browse_output_dir,
        ).grid(row=2, column=4, columnspan=2, sticky="w", pady=(10, 0))

        ttk.Label(frame, text="输出文件名").grid(
            row=3,
            column=0,
            sticky="w",
            pady=(10, 0),
        )
        self.output_name_entry = ttk.Entry(
            frame,
            textvariable=self.output_name_var,
        )
        self.output_name_entry.grid(
            row=3,
            column=1,
            columnspan=2,
            sticky="ew",
            padx=(8, 10),
            pady=(10, 0),
        )
        ttk.Checkbutton(
            frame,
            text="覆盖已有文件",
            variable=self.force_var,
        ).grid(row=3, column=3, sticky="w", pady=(10, 0))
        ttk.Button(
            frame,
            text="高级选项...",
            command=self._open_advanced_options,
        ).grid(
            row=3,
            column=4,
            columnspan=2,
            sticky="w",
            pady=(10, 0),
        )

        ttk.Label(
            frame,
            textvariable=self.format_hint_var,
            style="Hint.TLabel",
            wraplength=920,
        ).grid(row=4, column=0, columnspan=6, sticky="w", pady=(8, 0))

    def _build_action_frame(self, parent: ttk.Frame) -> None:
        frame = ttk.Frame(parent)
        frame.grid(row=4, column=0, sticky="ew", pady=(6, 6))
        frame.columnconfigure(1, weight=1)

        self.start_button = ttk.Button(
            frame,
            text="开始提取",
            command=self._start_extraction,
        )
        self.start_button.grid(row=0, column=0, sticky="w")
        ttk.Label(
            frame,
            textvariable=self.status_var,
            style="Hint.TLabel",
        ).grid(row=0, column=1, sticky="w", padx=(12, 0))

    def _build_log_frame(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(parent, text="运行日志", padding=8)
        frame.grid(row=5, column=0, sticky="nsew")
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)

        self.log_text = tk.Text(
            frame,
            height=5,
            wrap="word",
            state="disabled",
            relief="flat",
            background="#fbfbfb",
        )
        self.log_text.grid(row=0, column=0, sticky="nsew")
        log_scroll = ttk.Scrollbar(
            frame,
            orient="vertical",
            command=self.log_text.yview,
        )
        log_scroll.grid(row=0, column=1, sticky="ns")
        self.log_text.configure(yscrollcommand=log_scroll.set)
        self.log_text.tag_configure("error", foreground="#b00020")
        self.log_text.tag_configure("success", foreground="#176a2b")

    # ------------------------------------------------------------------
    # 界面辅助方法

    def _current_output_mode(self) -> str:
        return resolve_sheet_output_mode(
            self.format_var.get(),
            len(self._selected_sheet_infos()),
            self.sheet_output_var.get(),
        )

    def _update_format_hint(self) -> None:
        output_format = self.format_var.get()
        mode = self._current_output_mode()
        if mode == "single":
            text = f"输出 {output_format}：生成一个文件。"
        elif mode == "merge":
            if output_format in TABULAR_FORMATS:
                text = (
                    f"输出 {output_format}：多工作表合并为一个工作簿。"
                )
            else:
                text = (
                    f"输出 {output_format}：多工作表合并为一个文件，"
                    "自动增加“工作表”来源列；各表表头需一致。"
                )
        else:
            text = (
                f"输出 {output_format}：每个工作表生成一个独立文件，"
                "写入所选输出目录。"
            )
        if mode == "separate":
            text += " 输出文件名不可用。"
        self.format_hint_var.set(text)
        self._update_output_name_state()

    def _update_output_name_state(self) -> None:
        if not hasattr(self, "output_name_entry"):
            return
        enabled = self._current_output_mode() != "separate"
        self.output_name_entry.configure(state="normal" if enabled else "disabled")

    def _update_header_entry_state(self) -> None:
        if not hasattr(self, "header_entry"):
            return
        self.header_entry.configure(
            state="disabled" if self.header_auto_var.get() else "normal"
        )

    def _log(self, message: str, clear: bool = False, tag: str | None = None) -> None:
        self.log_text.configure(state="normal")
        if clear:
            self.log_text.delete("1.0", "end")
        self.log_text.insert("end", message.rstrip() + "\n", tag or ())
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _browse_input(self) -> None:
        selected = filedialog.askopenfilename(
            parent=self.root,
            title="选择输入文件",
            filetypes=INPUT_FILETYPES,
        )
        if selected:
            self.load_input(Path(selected))

    def _browse_output_dir(self) -> None:
        initialdir = self.output_dir_var.get().strip()
        if not initialdir and self._input_path is not None:
            initialdir = str(self._input_path.parent)
        selected = filedialog.askdirectory(
            parent=self.root,
            title="选择输出目录",
            initialdir=initialdir or None,
        )
        if selected:
            self.output_dir_var.set(selected)

    def _clear_loaded_state(self) -> None:
        self._input_path = None
        self._sheets = []
        self._shown_sheets = []
        self._column_entries = []
        self._sheet_selectors.clear()
        self._columns_context = None
        self.sheet_list.delete(0, "end")
        self.column_list.delete(0, "end")
        self.column_hint_var.set("选择一个工作表后可查看列。")

    def load_input(self, path: Path) -> bool:
        path = path.expanduser()
        self.input_var.set(str(path))
        try:
            sheets = inspect_sheets(path)
        except ExcelExtractionError as exc:
            self._clear_loaded_state()
            self._log(f"错误：{exc}", clear=True, tag="error")
            self.status_var.set("加载输入文件失败。")
            return False

        if not sheets:
            self._clear_loaded_state()
            self._log("错误：输入文件中没有可处理的工作表。", clear=True, tag="error")
            self.status_var.set("加载输入文件失败。")
            return False

        self._clear_loaded_state()
        self._input_path = path
        self._sheets = list(sheets)
        self.include_hidden_var.set(False)
        self.header_auto_var.set(False)
        self.header_row_var.set("1")
        self.header_rows_var.set("1")
        self.fill_merged_var.set(False)
        self.output_name_var.set("")
        self.output_dir_var.set(str(path.parent))
        self._update_header_entry_state()
        self._reload_sheet_list(select_first=True)
        self._update_format_hint()
        self._log(f"已加载：{path}", clear=True)
        self.status_var.set("请选择工作表和列，然后开始提取。")
        return True

    def _display_sheet_label(self, info: SheetInfo) -> str:
        return f"{info.title}（隐藏）" if info.hidden else info.title

    def _visible_sheets(self) -> list[SheetInfo]:
        if self.include_hidden_var.get():
            return list(self._sheets)
        return [info for info in self._sheets if not info.hidden]

    def _selected_sheet_infos(self) -> list[SheetInfo]:
        return [
            self._shown_sheets[index]
            for index in self.sheet_list.curselection()
            if index < len(self._shown_sheets)
        ]

    def _selected_sheet_titles(self) -> list[str]:
        return [info.title for info in self._selected_sheet_infos()]

    def _reload_sheet_list(
        self,
        select_first: bool = False,
        preserve_titles: list[str] | None = None,
    ) -> None:
        if preserve_titles is None:
            preserve_titles = self._selected_sheet_titles()

        self._shown_sheets = self._visible_sheets()
        self.sheet_list.delete(0, "end")
        for info in self._shown_sheets:
            self.sheet_list.insert("end", self._display_sheet_label(info))

        if not self._shown_sheets:
            self.column_list.delete(0, "end")
            self._column_entries = []
            self._columns_context = None
            self.column_hint_var.set("没有可显示的工作表。")
            self.status_var.set("没有可显示的工作表。")
            return

        desired = set(preserve_titles)
        selected_indices: list[int] = []
        if not select_first and desired:
            selected_indices = [
                index
                for index, info in enumerate(self._shown_sheets)
                if info.title in desired
            ]
        if not selected_indices:
            selected_indices = [0]

        self.sheet_list.selection_clear(0, "end")
        for index in selected_indices:
            self.sheet_list.selection_set(index)
        self._refresh_columns()

    def _select_all_sheets(self) -> None:
        if self._shown_sheets:
            self.sheet_list.selection_set(0, "end")
            self._refresh_columns()
            self._update_format_hint()

    def _clear_sheet_selection(self) -> None:
        self.sheet_list.selection_clear(0, "end")
        self.column_list.delete(0, "end")
        self._column_entries = []
        self._columns_context = None
        self.column_hint_var.set("请至少选择一个工作表。")
        self._update_format_hint()

    def _on_include_hidden_changed(self) -> None:
        selected_titles = self._selected_sheet_titles()
        self._reload_sheet_list(preserve_titles=selected_titles)
        self._update_format_hint()

    def _on_sheet_selection(self, _event: object = None) -> None:
        self._refresh_columns()
        self._update_format_hint()

    def _on_format_changed(self, _event: object = None) -> None:
        self._update_format_hint()

    def _on_sheet_output_changed(self) -> None:
        self._update_format_hint()

    def _parse_header_row(self) -> int:
        if self.header_auto_var.get():
            return 1
        text = self.header_row_var.get().strip()
        try:
            value = int(text)
        except ValueError as exc:
            raise ExcelExtractionError("表头行必须是正整数。") from exc
        if value < 1:
            raise ExcelExtractionError("表头行必须是从 1 开始的整数。")
        return value

    def _parse_header_rows(self) -> int:
        text = self.header_rows_var.get().strip()
        try:
            value = int(text)
        except ValueError as exc:
            raise ExcelExtractionError("表头行数必须是正整数。") from exc
        if value < 1:
            raise ExcelExtractionError("表头行数必须是从 1 开始的整数。")
        return value

    def _header_options(self) -> HeaderOptions:
        return HeaderOptions(
            auto=self.header_auto_var.get(),
            header_row=self._parse_header_row(),
            header_rows=self._parse_header_rows(),
            fill_merged=self.fill_merged_var.get(),
            separator=self.header_separator_var.get(),
        )

    def _on_header_row_changed(self, _event: object = None) -> None:
        if self.header_auto_var.get():
            return
        try:
            self._parse_header_row()
        except ExcelExtractionError as exc:
            self._log(f"错误：{exc}", tag="error")
            self.status_var.set("表头行无效。")
            return
        self._refresh_columns()

    def _on_header_rows_changed(self, _event: object = None) -> None:
        try:
            self._parse_header_rows()
        except ExcelExtractionError as exc:
            self._log(f"错误：{exc}", tag="error")
            self.status_var.set("表头行数无效。")
            return
        self._refresh_columns()

    def _on_header_auto_changed(self) -> None:
        self._update_header_entry_state()
        self._refresh_columns()

    def _on_header_option_changed(self) -> None:
        self._refresh_columns()

    def _refresh_columns(self) -> None:
        selected = self._selected_sheet_infos()
        if self._input_path is None or not selected:
            self.column_list.delete(0, "end")
            self._column_entries = []
            self.column_hint_var.set("请至少选择一个工作表。")
            return

        try:
            header_options = self._header_options()
        except ExcelExtractionError as exc:
            self.column_list.delete(0, "end")
            self._column_entries = []
            self._columns_context = None
            self.column_hint_var.set(str(exc))
            return

        previous_names = {
            self._column_entries[index][1]
            for index in self.column_list.curselection()
            if index < len(self._column_entries)
            and self._column_entries[index][1] is not None
        }

        first = selected[0]
        try:
            header_plan = inspect_header(
                self._input_path,
                first.title,
                header_options,
            )
            headers = header_plan.headers
        except ExcelExtractionError as exc:
            self.column_list.delete(0, "end")
            self._column_entries = []
            self._columns_context = None
            self.column_hint_var.set("读取列失败，请检查表头行。")
            self._log(f"错误：{exc}", tag="error")
            return

        self.column_list.delete(0, "end")
        self._column_entries = []
        self._columns_context = (first.title, header_options)
        for index, value in enumerate(headers, start=1):
            name = normalize_header(value)
            self._column_entries.append((index, name))
            self.column_list.insert(
                "end",
                f"{index}    {display_header(value)}",
            )
            if name is not None and name in previous_names:
                new_index = self.column_list.size() - 1
                self.column_list.selection_set(new_index)

        if len(selected) > 1:
            self.column_hint_var.set(
                "列选择来自第一个所选工作表；多工作表时按列名应用到未单独设置的工作表。"
            )
        else:
            self.column_hint_var.set("不选择任何列时，提取全部具名列。")
        if self._sheet_selectors:
            self.column_hint_var.set(
                self.column_hint_var.get()
                + f" 已为 {len(self._sheet_selectors)} 张表单独设置列。"
            )

    def _selected_column_entries(self) -> list[tuple[int, str | None]]:
        return [
            self._column_entries[index]
            for index in self.column_list.curselection()
            if index < len(self._column_entries)
        ]

    def _build_request(self) -> ExtractionRequest:
        if self._input_path is None:
            raise ExcelExtractionError("请先选择并加载输入文件。")

        selected_sheets = self._selected_sheet_infos()
        if not selected_sheets:
            raise ExcelExtractionError("请至少选择一个工作表。")

        header_options = self._header_options()
        if self._columns_context != (selected_sheets[0].title, header_options):
            self._refresh_columns()

        overrides = {
            info.title: self._sheet_selectors[info.title]
            for info in selected_sheets
            if info.title in self._sheet_selectors
        }
        sheets_using_shared_columns = [
            info
            for info in selected_sheets
            if info.title not in overrides
        ]

        selected_columns = self._selected_column_entries()
        selectors: tuple[str, ...] | None = None
        if selected_columns and sheets_using_shared_columns:
            if len(selected_sheets) == 1:
                selectors = tuple(f"#{index}" for index, _ in selected_columns)
            else:
                if any(name is None for _, name in selected_columns):
                    raise ExcelExtractionError(
                        "多工作表模式下不能选择空表头列，"
                        "请改用单工作表模式或命令行。"
                    )
                selectors = tuple(
                    name for _, name in selected_columns if name is not None
                )

        output_text = self.output_dir_var.get().strip()
        if not output_text:
            raise ExcelExtractionError("请选择输出目录。")
        output_dir = Path(output_text).expanduser()
        if not output_dir.exists():
            raise ExcelExtractionError(f"输出目录不存在：{output_dir}")
        if not output_dir.is_dir():
            raise ExcelExtractionError(f"输出路径不是文件夹：{output_dir}")

        output_format = self.format_var.get()
        if output_format not in OUTPUT_FORMATS:
            raise ExcelExtractionError(f"不支持的输出格式：{output_format}")

        mode = resolve_sheet_output_mode(
            output_format,
            len(selected_sheets),
            self.sheet_output_var.get(),
        )
        if mode == "separate":
            target = output_dir
        else:
            custom_name = self.output_name_var.get().strip()
            if custom_name:
                if (
                    Path(custom_name).name != custom_name
                    or custom_name in {".", ".."}
                ):
                    raise ExcelExtractionError(
                        "输出文件名不能包含路径，请使用输出目录字段。"
                    )
                suffix = Path(custom_name).suffix.lower()
                expected_suffix = f".{output_format}"
                if suffix and suffix != expected_suffix:
                    raise ExcelExtractionError(
                        f"输出文件名必须使用 {expected_suffix} 扩展名。"
                    )
                if not suffix:
                    custom_name = f"{custom_name}{expected_suffix}"
                target = output_dir / custom_name
            else:
                target = default_output_target(
                    self._input_path,
                    output_format,
                    len(selected_sheets),
                    output_dir,
                    sheet_output=self.sheet_output_var.get(),
                )

        return ExtractionRequest(
            input_path=self._input_path,
            sheet_names=tuple(info.title for info in selected_sheets),
            header=header_options,
            selectors=selectors,
            selectors_by_sheet=overrides or None,
            output_format=output_format,
            output=target,
            force=self.force_var.get(),
            csv_encoding=self.csv_encoding_var.get().strip() or None,
            csv_delimiter=self.csv_delimiter_var.get().strip() or None,
            output_encoding=(
                self.output_encoding_var.get().strip() or "utf-8-sig"
            ),
            output_delimiter=self.output_delimiter_var.get().strip() or None,
            fixed_width=self.fixed_width_var.get(),
            sheet_output=self.sheet_output_var.get(),
            preserve_styles=self.preserve_styles_var.get(),
            keep_formulas=self.keep_formulas_var.get(),
        )

    def _open_advanced_options(self) -> None:
        dialog = tk.Toplevel(self.root)
        dialog.title("高级选项")
        dialog.transient(self.root)
        dialog.geometry("560x500")
        dialog.minsize(520, 460)
        dialog.grab_set()

        header_separator = tk.StringVar(value=self.header_separator_var.get())
        csv_encoding = tk.StringVar(value=self.csv_encoding_var.get())
        csv_delimiter = tk.StringVar(value=self.csv_delimiter_var.get())
        output_encoding = tk.StringVar(value=self.output_encoding_var.get())
        output_delimiter = tk.StringVar(value=self.output_delimiter_var.get())
        fixed_width = tk.BooleanVar(value=self.fixed_width_var.get())
        preserve_styles = tk.BooleanVar(value=self.preserve_styles_var.get())
        keep_formulas = tk.BooleanVar(value=self.keep_formulas_var.get())

        frame = ttk.Frame(dialog, padding=14)
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(1, weight=1)

        ttk.Label(frame, text="表头分隔符").grid(row=0, column=0, sticky="w")
        ttk.Entry(frame, textvariable=header_separator).grid(
            row=0,
            column=1,
            sticky="ew",
            padx=(8, 0),
            pady=4,
        )
        ttk.Label(frame, text="CSV 输入编码").grid(row=1, column=0, sticky="w")
        ttk.Entry(frame, textvariable=csv_encoding).grid(
            row=1,
            column=1,
            sticky="ew",
            padx=(8, 0),
            pady=4,
        )
        ttk.Label(frame, text="CSV 输入分隔符").grid(row=2, column=0, sticky="w")
        ttk.Entry(frame, textvariable=csv_delimiter).grid(
            row=2,
            column=1,
            sticky="ew",
            padx=(8, 0),
            pady=4,
        )
        ttk.Label(frame, text="输出编码").grid(row=3, column=0, sticky="w")
        ttk.Entry(frame, textvariable=output_encoding).grid(
            row=3,
            column=1,
            sticky="ew",
            padx=(8, 0),
            pady=4,
        )
        ttk.Label(frame, text="输出分隔符").grid(row=4, column=0, sticky="w")
        ttk.Entry(frame, textvariable=output_delimiter).grid(
            row=4,
            column=1,
            sticky="ew",
            padx=(8, 0),
            pady=4,
        )
        ttk.Checkbutton(
            frame,
            text="TXT 固定宽度输出",
            variable=fixed_width,
        ).grid(row=5, column=0, columnspan=2, sticky="w", pady=(10, 2))
        ttk.Checkbutton(
            frame,
            text="保留单元格样式（仅 xlsx/xlsm 输入、xlsx 输出）",
            variable=preserve_styles,
        ).grid(row=6, column=0, columnspan=2, sticky="w", pady=2)
        ttk.Checkbutton(
            frame,
            text="保留公式文本（仅 xlsx/xlsm 输入、xlsx 输出）",
            variable=keep_formulas,
        ).grid(row=7, column=0, columnspan=2, sticky="w", pady=2)
        ttk.Label(
            frame,
            text=(
                "编码留空表示自动（CSV 输入）或默认值（utf-8-sig）。"
                "分隔符可填 comma、semicolon、tab、pipe 或单个字符。"
            ),
            style="Hint.TLabel",
            wraplength=500,
        ).grid(row=8, column=0, columnspan=2, sticky="w", pady=(10, 0))

        buttons = ttk.Frame(frame)
        buttons.grid(row=9, column=0, columnspan=2, sticky="e", pady=(14, 0))

        def save() -> None:
            self.header_separator_var.set(header_separator.get())
            self.csv_encoding_var.set(csv_encoding.get())
            self.csv_delimiter_var.set(csv_delimiter.get())
            self.output_encoding_var.set(output_encoding.get())
            self.output_delimiter_var.set(output_delimiter.get())
            self.fixed_width_var.set(fixed_width.get())
            self.preserve_styles_var.set(preserve_styles.get())
            self.keep_formulas_var.set(keep_formulas.get())
            dialog.destroy()
            self._refresh_columns()
            self._update_format_hint()

        ttk.Button(buttons, text="取消", command=dialog.destroy).pack(
            side="right",
            padx=(6, 0),
        )
        ttk.Button(buttons, text="确定", command=save).pack(side="right")

    def _open_per_sheet_columns(self) -> None:
        if self._input_path is None:
            self._log("错误：请先选择并加载输入文件。", tag="error")
            return
        selected_sheets = self._selected_sheet_infos()
        if not selected_sheets:
            self._log("错误：请先选择至少一个工作表。", tag="error")
            return
        try:
            header_options = self._header_options()
        except ExcelExtractionError as exc:
            self._log(f"错误：{exc}", tag="error")
            return

        dialog = tk.Toplevel(self.root)
        dialog.title("按工作表设置列")
        dialog.transient(self.root)
        dialog.geometry("560x540")
        dialog.minsize(500, 460)
        dialog.grab_set()

        frame = ttk.Frame(dialog, padding=14)
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(2, weight=1)

        sheet_var = tk.StringVar(value=selected_sheets[0].title)
        ttk.Label(frame, text="工作表").grid(row=0, column=0, sticky="w")
        sheet_box = ttk.Combobox(
            frame,
            textvariable=sheet_var,
            values=[info.title for info in selected_sheets],
            state="readonly",
        )
        sheet_box.grid(row=0, column=0, sticky="ew", pady=(4, 8))
        ttk.Label(
            frame,
            text="不选列 = 全部具名列；单独设置优先于主界面的共用列选择。",
            style="Hint.TLabel",
            wraplength=520,
        ).grid(row=1, column=0, sticky="w", pady=(0, 6))

        list_frame = ttk.Frame(frame)
        list_frame.grid(row=2, column=0, sticky="nsew")
        list_frame.columnconfigure(0, weight=1)
        list_frame.rowconfigure(0, weight=1)
        column_list = tk.Listbox(
            list_frame,
            selectmode=tk.EXTENDED,
            exportselection=False,
            activestyle="none",
        )
        column_list.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(
            list_frame,
            orient="vertical",
            command=column_list.yview,
        )
        scroll.grid(row=0, column=1, sticky="ns")
        column_list.configure(yscrollcommand=scroll.set)

        status_var = tk.StringVar()
        ttk.Label(
            frame,
            textvariable=status_var,
            style="Hint.TLabel",
            wraplength=520,
        ).grid(row=3, column=0, sticky="w", pady=(8, 0))

        entries: list[int] = []

        def close() -> None:
            try:
                dialog.grab_release()
            except tk.TclError:
                pass
            dialog.destroy()

        def refresh() -> None:
            title = sheet_var.get()
            try:
                plan = inspect_header(self._input_path, title, header_options)
            except ExcelExtractionError as exc:
                column_list.delete(0, "end")
                entries.clear()
                status_var.set(f"错误：{exc}")
                return
            column_list.delete(0, "end")
            entries.clear()
            for index, value in enumerate(plan.headers, start=1):
                entries.append(index)
                column_list.insert("end", f"{index}    {display_header(value)}")
            configured = title in self._sheet_selectors
            selectors = self._sheet_selectors.get(title)
            if configured and selectors:
                for selector in selectors:
                    if selector.startswith("#"):
                        try:
                            column_index = int(selector[1:])
                        except ValueError:
                            continue
                        position = entries.index(column_index) if column_index in entries else None
                        if position is not None:
                            column_list.selection_set(position)
                status_var.set("当前：已单独设置列。")
            elif configured:
                status_var.set("当前：全部具名列。")
            else:
                status_var.set("当前：使用主界面的共用列选择。")

        def save_current() -> None:
            title = sheet_var.get()
            selected = [
                entries[index]
                for index in column_list.curselection()
                if index < len(entries)
            ]
            if not selected:
                self._sheet_selectors[title] = None
            else:
                self._sheet_selectors[title] = tuple(
                    f"#{index}" for index in selected
                )
            self._log(f"已保存工作表“{title}”的独立列设置。")
            self._refresh_columns()

        def clear_current() -> None:
            title = sheet_var.get()
            self._sheet_selectors.pop(title, None)
            self._log(f"工作表“{title}”恢复使用主界面的共用列选择。")
            refresh()
            self._refresh_columns()

        sheet_box.bind("<<ComboboxSelected>>", lambda _event: refresh())
        buttons = ttk.Frame(frame)
        buttons.grid(row=4, column=0, sticky="ew", pady=(12, 0))
        ttk.Button(buttons, text="保存当前表", command=save_current).pack(
            side="left"
        )
        ttk.Button(buttons, text="恢复共用选择", command=clear_current).pack(
            side="left",
            padx=(6, 0),
        )
        ttk.Button(buttons, text="关闭", command=close).pack(side="right")

        dialog.protocol("WM_DELETE_WINDOW", close)
        refresh()

    def _start_extraction(self) -> None:
        if self._processing:
            return
        try:
            request = self._build_request()
        except ExcelExtractionError as exc:
            self._log(f"错误：{exc}", clear=True, tag="error")
            self.status_var.set("参数不完整或无效。")
            return

        self._processing = True
        self.start_button.configure(state="disabled")
        self.status_var.set("正在提取，请稍候...")
        self._log(
            "开始提取：\n"
            f"  输入：{request.input_path}\n"
            f"  工作表：{'、'.join(request.sheet_names)}\n"
            f"  格式：{request.output_format}\n"
            f"  输出：{request.output or '默认路径'}",
            clear=True,
        )
        self._worker_thread = threading.Thread(
            target=self._worker,
            args=(request,),
            daemon=True,
        )
        self._worker_thread.start()
        self.root.after(100, self._poll_worker)

    def _worker(self, request: ExtractionRequest) -> None:
        try:
            result = run_extraction(request)
        except ExcelExtractionError as exc:
            self._queue.put(("error", str(exc)))
        except Exception as exc:
            if os.environ.get("EXCEL_EXTRACTOR_DEBUG") == "1":
                self._queue.put(("error", traceback.format_exc()))
            else:
                self._queue.put(
                    (
                        "error",
                        "处理失败。请确认输入文件可读、输出目录可写；"
                        "如需排查，可设置环境变量 EXCEL_EXTRACTOR_DEBUG=1。",
                    )
                )
        else:
            self._queue.put(("result", result))

    def _poll_worker(self) -> None:
        try:
            kind, payload = self._queue.get_nowait()
        except queue.Empty:
            if self._worker_thread is not None and self._worker_thread.is_alive():
                self.root.after(100, self._poll_worker)
            elif self._processing:
                self._finish_error("后台处理意外结束。")
            return

        if kind == "error":
            self._finish_error(str(payload))
            return

        self._handle_result(payload)
        self._finish_processing()

    def _handle_result(self, result: ExtractionResult) -> None:
        success_count = 0
        error_count = 0
        for outcome in result.outcomes:
            if outcome.status == "success":
                success_count += 1
                self._log(
                    f"工作表“{outcome.sheet_name}”：提取 {outcome.columns} 列，"
                    f"写入 {outcome.rows} 行数据",
                    tag="success",
                )
            elif outcome.status == "skipped":
                self._log(f"跳过工作表“{outcome.sheet_name}”：{outcome.message}")
            else:
                error_count += 1
                self._log(
                    f"错误：工作表“{outcome.sheet_name}”：{outcome.message}",
                    tag="error",
                )

        for output_path in result.output_paths:
            self._log(f"输出文件：{output_path}")

        if error_count:
            self.status_var.set(
                f"处理完成，但有 {error_count} 个工作表失败。"
            )
        elif success_count:
            self.status_var.set(f"提取完成，共处理 {success_count} 个工作表。")
        else:
            self.status_var.set("没有可提取的工作表。")

    def _finish_error(self, message: str) -> None:
        self._log(f"错误：{message}", tag="error")
        self.status_var.set("提取失败。")
        self._finish_processing()

    def _finish_processing(self) -> None:
        self._processing = False
        self._worker_thread = None
        self.start_button.configure(state="normal")


def main() -> int:
    root = tk.Tk()
    ExcelExtractorApp(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
