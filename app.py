from __future__ import annotations

from dataclasses import dataclass
import json
from pathlib import Path
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pandas as pd


APP_DIR = (
    Path(sys.executable).resolve().parent
    if getattr(sys, "frozen", False)
    else Path(__file__).resolve().parent
)
OUTPUT_DIR = APP_DIR / "output"
CONFIG_DIR = APP_DIR / "config"
BG_COLOR = "#eef3f7"
CARD_COLOR = "#f8fbfd"
TEXT_COLOR = "#203040"
MUTED_TEXT_COLOR = "#496273"
ENTRY_BG = "#ffffff"
LISTBOX_BG = "#fbfdff"
LISTBOX_SELECT_BG = "#9fc2da"
BUTTON_BG = "#3f7aa3"
BUTTON_ACTIVE_BG = "#326587"
SECONDARY_BUTTON_BG = "#d7e6f1"
SECONDARY_BUTTON_ACTIVE_BG = "#c5dae8"


@dataclass
class FilterRule:
    column_name: str
    match_value: str
    is_exclude: bool

    def display_text(self) -> str:
        action = "排除" if self.is_exclude else "包含"
        return f"{action} | 列：{self.column_name} | 匹配值：{self.match_value}"


class BillExtractionApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("账单提取工具")
        self.root.geometry("1180x760")
        self.root.configure(bg=BG_COLOR)

        self.selected_file: Path | None = None
        self.current_df: pd.DataFrame | None = None
        self.filter_rules: list[FilterRule] = []
        self.preview_values: list[str] = []

        self.file_path_var = tk.StringVar()
        self.rule_value_var = tk.StringVar()
        self.status_var = tk.StringVar(value="请选择账单文件以开始。")
        self.preview_hint_var = tk.StringVar(value="请选择列名后查看该列可用项目。")

        self.column_var = tk.StringVar()
        self.rule_mode_var = tk.StringVar(value="包含")
        self.output_name_var = tk.StringVar(value="提取后的账单列表.xlsx")

        self._configure_styles()
        self._build_ui()

    def _configure_styles(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure("App.TFrame", background=BG_COLOR)
        style.configure("Card.TFrame", background=CARD_COLOR, relief="flat")
        style.configure("App.TLabel", background=BG_COLOR, foreground=TEXT_COLOR, font=("Microsoft YaHei UI", 10))
        style.configure(
            "Card.TLabel",
            background=CARD_COLOR,
            foreground=TEXT_COLOR,
            font=("Microsoft YaHei UI", 10),
        )
        style.configure(
            "Hint.TLabel",
            background=CARD_COLOR,
            foreground=MUTED_TEXT_COLOR,
            font=("Microsoft YaHei UI", 9),
        )
        style.configure(
            "Section.TLabelframe",
            background=CARD_COLOR,
            borderwidth=1,
            relief="solid",
        )
        style.configure(
            "Section.TLabelframe.Label",
            background=CARD_COLOR,
            foreground=TEXT_COLOR,
            font=("Microsoft YaHei UI", 10, "bold"),
        )
        style.configure(
            "TButton",
            background=BUTTON_BG,
            foreground="#ffffff",
            padding=(10, 6),
            borderwidth=0,
            font=("Microsoft YaHei UI", 10, "bold"),
        )
        style.map(
            "TButton",
            background=[("active", BUTTON_ACTIVE_BG), ("pressed", BUTTON_ACTIVE_BG)],
            foreground=[("disabled", "#d9e6ef")],
        )
        style.configure(
            "Secondary.TButton",
            background=SECONDARY_BUTTON_BG,
            foreground=TEXT_COLOR,
            padding=(10, 6),
            borderwidth=0,
            font=("Microsoft YaHei UI", 10),
        )
        style.map(
            "Secondary.TButton",
            background=[("active", SECONDARY_BUTTON_ACTIVE_BG), ("pressed", SECONDARY_BUTTON_ACTIVE_BG)],
        )
        style.configure(
            "TEntry",
            fieldbackground=ENTRY_BG,
            foreground=TEXT_COLOR,
            bordercolor="#b8c9d6",
            lightcolor="#b8c9d6",
            darkcolor="#b8c9d6",
            padding=6,
        )
        style.configure(
            "TCombobox",
            fieldbackground=ENTRY_BG,
            background=ENTRY_BG,
            foreground=TEXT_COLOR,
            bordercolor="#b8c9d6",
            lightcolor="#b8c9d6",
            darkcolor="#b8c9d6",
            padding=4,
        )

    def _build_ui(self) -> None:
        main_frame = ttk.Frame(self.root, style="App.TFrame", padding=16)
        main_frame.pack(fill=tk.BOTH, expand=True)

        file_frame = ttk.Frame(main_frame, style="App.TFrame")
        file_frame.grid(row=0, column=0, columnspan=2, sticky="ew")
        ttk.Label(file_frame, text="账单文件", style="App.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Entry(file_frame, textvariable=self.file_path_var, state="readonly").grid(
            row=1, column=0, sticky="ew", padx=(0, 10), pady=(4, 0)
        )
        ttk.Button(file_frame, text="浏览", command=self.select_file).grid(row=1, column=1, sticky="ew", pady=(4, 0))
        ttk.Button(
            file_frame,
            text="保存配置",
            command=self.save_config,
            style="Secondary.TButton",
        ).grid(row=1, column=2, sticky="ew", padx=(10, 0), pady=(4, 0))
        ttk.Button(
            file_frame,
            text="加载配置",
            command=self.load_config,
            style="Secondary.TButton",
        ).grid(row=1, column=3, sticky="ew", padx=(10, 0), pady=(4, 0))
        file_frame.columnconfigure(0, weight=1)
        file_frame.columnconfigure(1, weight=0)
        file_frame.columnconfigure(2, weight=0)
        file_frame.columnconfigure(3, weight=0)

        left_panel = ttk.Frame(main_frame, style="Card.TFrame", padding=14)
        left_panel.grid(row=1, column=0, sticky="nsew", padx=(0, 10), pady=(16, 0))

        right_panel = ttk.Frame(main_frame, style="Card.TFrame", padding=14)
        right_panel.grid(row=1, column=1, sticky="nsew", pady=(16, 0))

        self._build_extraction_panel(left_panel)
        self._build_export_panel(right_panel)

        ttk.Label(main_frame, textvariable=self.status_var, style="App.TLabel", wraplength=1120).grid(
            row=2, column=0, columnspan=2, sticky="w", pady=(14, 0)
        )

        main_frame.columnconfigure(0, weight=3)
        main_frame.columnconfigure(1, weight=2)
        main_frame.rowconfigure(1, weight=1)

    def _build_extraction_panel(self, parent: ttk.Frame) -> None:
        ttk.Label(parent, text="提取设置", style="Card.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(
            parent,
            text="支持多个包含/排除条件，可来自相同列或不同列。",
            style="Hint.TLabel",
        ).grid(row=1, column=0, sticky="w", pady=(4, 12))

        rule_editor = ttk.LabelFrame(parent, text="新增筛选条件", style="Section.TLabelframe", padding=12)
        rule_editor.grid(row=2, column=0, sticky="ew")

        ttk.Label(rule_editor, text="列名", style="Card.TLabel").grid(row=0, column=0, sticky="w")
        self.column_combo = ttk.Combobox(rule_editor, textvariable=self.column_var, state="readonly")
        self.column_combo.grid(row=1, column=0, sticky="ew", padx=(0, 8), pady=(4, 0))
        self.column_combo.bind("<<ComboboxSelected>>", self.on_column_change)

        ttk.Label(rule_editor, text="匹配方式", style="Card.TLabel").grid(row=0, column=1, sticky="w")
        self.rule_mode_combo = ttk.Combobox(
            rule_editor,
            textvariable=self.rule_mode_var,
            state="readonly",
            values=["包含", "排除"],
            width=10,
        )
        self.rule_mode_combo.grid(row=1, column=1, sticky="ew", padx=(0, 8), pady=(4, 0))

        ttk.Label(rule_editor, text="匹配内容", style="Card.TLabel").grid(row=0, column=2, sticky="w")
        ttk.Entry(rule_editor, textvariable=self.rule_value_var).grid(row=1, column=2, sticky="ew", padx=(0, 8), pady=(4, 0))

        ttk.Button(rule_editor, text="添加条件", command=self.add_filter_rule).grid(row=1, column=3, sticky="ew", pady=(4, 0))

        rule_editor.columnconfigure(0, weight=1)
        rule_editor.columnconfigure(1, weight=0)
        rule_editor.columnconfigure(2, weight=1)
        rule_editor.columnconfigure(3, weight=0)

        preview_frame = ttk.LabelFrame(parent, text="所选列可用项目预览", style="Section.TLabelframe", padding=12)
        preview_frame.grid(row=3, column=0, sticky="nsew", pady=(14, 0))
        ttk.Label(
            preview_frame,
            text="显示所选列中的去重项目。双击或点击按钮可直接填入匹配内容。",
            style="Hint.TLabel",
            wraplength=620,
        ).grid(row=0, column=0, columnspan=2, sticky="w")

        preview_list_frame = ttk.Frame(preview_frame, style="Card.TFrame")
        preview_list_frame.grid(row=1, column=0, sticky="nsew", pady=(10, 0), padx=(0, 8))
        self.value_preview_listbox = tk.Listbox(
            preview_list_frame,
            height=12,
            exportselection=False,
            bg=LISTBOX_BG,
            fg=TEXT_COLOR,
            selectbackground=LISTBOX_SELECT_BG,
            selectforeground=TEXT_COLOR,
            highlightthickness=1,
            highlightbackground="#b8c9d6",
            relief="flat",
            font=("Microsoft YaHei UI", 10),
        )
        self.value_preview_listbox.grid(row=0, column=0, sticky="nsew")
        self.value_preview_listbox.bind("<Double-Button-1>", self.use_selected_preview_value)

        preview_scrollbar = ttk.Scrollbar(preview_list_frame, orient="vertical", command=self.value_preview_listbox.yview)
        preview_scrollbar.grid(row=0, column=1, sticky="ns")
        self.value_preview_listbox.configure(yscrollcommand=preview_scrollbar.set)

        preview_list_frame.columnconfigure(0, weight=1)
        preview_list_frame.rowconfigure(0, weight=1)

        preview_actions = ttk.Frame(preview_frame, style="Card.TFrame")
        preview_actions.grid(row=1, column=1, sticky="ns", pady=(10, 0))
        ttk.Button(preview_actions, text="填入匹配内容", command=self.use_selected_preview_value).grid(
            row=0, column=0, sticky="ew", pady=(0, 8)
        )
        ttk.Button(
            preview_actions,
            text="刷新预览",
            command=self.refresh_value_preview,
            style="Secondary.TButton",
        ).grid(row=1, column=0, sticky="ew")

        ttk.Label(preview_frame, textvariable=self.preview_hint_var, style="Hint.TLabel", wraplength=620).grid(
            row=2, column=0, columnspan=2, sticky="w", pady=(10, 0)
        )

        preview_frame.columnconfigure(0, weight=1)
        preview_frame.rowconfigure(1, weight=1)

        rules_frame = ttk.LabelFrame(parent, text="已添加的筛选条件", style="Section.TLabelframe", padding=12)
        rules_frame.grid(row=4, column=0, sticky="nsew", pady=(14, 0))
        self.rules_listbox = tk.Listbox(
            rules_frame,
            height=10,
            exportselection=False,
            bg=LISTBOX_BG,
            fg=TEXT_COLOR,
            selectbackground=LISTBOX_SELECT_BG,
            selectforeground=TEXT_COLOR,
            highlightthickness=1,
            highlightbackground="#b8c9d6",
            relief="flat",
            font=("Microsoft YaHei UI", 10),
        )
        self.rules_listbox.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        rules_actions = ttk.Frame(rules_frame, style="Card.TFrame")
        rules_actions.grid(row=0, column=1, sticky="ns")
        ttk.Button(
            rules_actions,
            text="删除选中条件",
            command=self.remove_selected_rule,
            style="Secondary.TButton",
        ).grid(row=0, column=0, sticky="ew", pady=(0, 8))
        ttk.Button(
            rules_actions,
            text="清空全部条件",
            command=self.clear_rules,
            style="Secondary.TButton",
        ).grid(row=1, column=0, sticky="ew")

        rules_frame.columnconfigure(0, weight=1)
        rules_frame.rowconfigure(0, weight=1)

        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(3, weight=3)
        parent.rowconfigure(4, weight=2)

    def _build_export_panel(self, parent: ttk.Frame) -> None:
        ttk.Label(parent, text="导出设置", style="Card.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(
            parent,
            text="选择导出列并设置输出文件名，然后直接导出为 Excel。",
            style="Hint.TLabel",
        ).grid(row=1, column=0, sticky="w", pady=(4, 12))

        export_columns_frame = ttk.LabelFrame(parent, text="导出列选择", style="Section.TLabelframe", padding=12)
        export_columns_frame.grid(row=2, column=0, sticky="nsew")
        ttk.Label(
            export_columns_frame,
            text="可多选。加载文件后默认全选。",
            style="Hint.TLabel",
        ).grid(row=0, column=0, columnspan=2, sticky="w")

        self.export_columns_listbox = tk.Listbox(
            export_columns_frame,
            selectmode=tk.MULTIPLE,
            height=18,
            exportselection=False,
            bg=LISTBOX_BG,
            fg=TEXT_COLOR,
            selectbackground=LISTBOX_SELECT_BG,
            selectforeground=TEXT_COLOR,
            highlightthickness=1,
            highlightbackground="#b8c9d6",
            relief="flat",
            font=("Microsoft YaHei UI", 10),
        )
        self.export_columns_listbox.grid(row=1, column=0, sticky="nsew", padx=(0, 8), pady=(10, 0))

        export_actions = ttk.Frame(export_columns_frame, style="Card.TFrame")
        export_actions.grid(row=1, column=1, sticky="ns", pady=(10, 0))
        ttk.Button(export_actions, text="全选列", command=self.select_all_export_columns).grid(
            row=0, column=0, sticky="ew", pady=(0, 8)
        )
        ttk.Button(
            export_actions,
            text="清空列选择",
            command=self.clear_export_column_selection,
            style="Secondary.TButton",
        ).grid(row=1, column=0, sticky="ew")

        export_columns_frame.columnconfigure(0, weight=1)
        export_columns_frame.rowconfigure(1, weight=1)

        output_frame = ttk.LabelFrame(parent, text="导出文件", style="Section.TLabelframe", padding=12)
        output_frame.grid(row=3, column=0, sticky="ew", pady=(14, 0))
        ttk.Label(output_frame, text="导出的 Excel 文件名", style="Card.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Entry(output_frame, textvariable=self.output_name_var).grid(row=1, column=0, sticky="ew", pady=(6, 0))
        output_frame.columnconfigure(0, weight=1)

        ttk.Button(parent, text="提取并导出", command=self.extract_and_export).grid(
            row=4, column=0, sticky="ew", pady=(14, 0)
        )

        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(2, weight=1)

    def select_file(self) -> None:
        file_path = filedialog.askopenfilename(
            title="选择账单文件",
            filetypes=[
                ("支持的文件", "*.csv *.xlsx *.xls"),
                ("CSV 文件", "*.csv"),
                ("Excel 文件", "*.xlsx *.xls"),
            ],
        )
        if not file_path:
            return

        self.selected_file = Path(file_path)
        self.file_path_var.set(str(self.selected_file))

        try:
            self.current_df = self._read_bill_file(self.selected_file)
        except Exception as exc:
            self.current_df = None
            self.column_combo["values"] = []
            self.column_var.set("")
            self.clear_rules(reset_status=False)
            self.export_columns_listbox.delete(0, tk.END)
            self._clear_value_preview()
            messagebox.showerror("文件错误", f"读取文件失败：\n{exc}")
            self.status_var.set("文件加载失败。")
            return

        columns = [str(column) for column in self.current_df.columns]
        self.column_combo["values"] = columns
        self.rule_mode_combo["values"] = ["包含", "排除"]
        self.column_var.set(columns[0] if columns else "")
        self.rule_mode_var.set("包含")
        self.rule_value_var.set("")
        self.clear_rules(reset_status=False)
        self._populate_export_columns(columns)
        self.refresh_value_preview()
        self.status_var.set(f"已从 {self.selected_file.name} 加载 {len(self.current_df)} 行数据。")

    def save_config(self) -> None:
        CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        config_path = filedialog.asksaveasfilename(
            title="保存配置",
            initialdir=str(CONFIG_DIR.resolve()),
            defaultextension=".json",
            filetypes=[("JSON 配置文件", "*.json")],
        )
        if not config_path:
            return

        config_data = {
            "filter_rules": [
                {
                    "column_name": rule.column_name,
                    "match_value": rule.match_value,
                    "is_exclude": rule.is_exclude,
                }
                for rule in self.filter_rules
            ],
            "selected_export_columns": self._get_selected_export_columns(),
            "output_name": self.output_name_var.get().strip() or "提取后的账单列表.xlsx",
        }

        try:
            Path(config_path).write_text(
                json.dumps(config_data, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
        except Exception as exc:
            messagebox.showerror("保存失败", f"保存配置文件失败：\n{exc}")
            self.status_var.set("配置保存失败。")
            return

        self.status_var.set(f"配置已保存到 {Path(config_path).resolve()}。")
        messagebox.showinfo("保存成功", f"配置已保存到：\n{Path(config_path).resolve()}")

    def load_config(self) -> None:
        CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        config_path = filedialog.askopenfilename(
            title="加载配置",
            initialdir=str(CONFIG_DIR.resolve()),
            filetypes=[("JSON 配置文件", "*.json")],
        )
        if not config_path:
            return

        try:
            config_data = json.loads(Path(config_path).read_text(encoding="utf-8"))
        except Exception as exc:
            messagebox.showerror("加载失败", f"读取配置文件失败：\n{exc}")
            self.status_var.set("配置加载失败。")
            return

        self._apply_loaded_config(config_data)
        self.status_var.set(f"已加载配置 {Path(config_path).name}。")
        messagebox.showinfo("加载成功", f"已加载配置：\n{Path(config_path).resolve()}")

    def _apply_loaded_config(self, config_data: dict) -> None:
        loaded_rules = config_data.get("filter_rules", [])
        self.clear_rules(reset_status=False)

        for item in loaded_rules:
            column_name = str(item.get("column_name", "")).strip()
            match_value = str(item.get("match_value", "")).strip()
            is_exclude = bool(item.get("is_exclude", False))

            if not column_name or not match_value:
                continue

            rule = FilterRule(
                column_name=column_name,
                match_value=match_value,
                is_exclude=is_exclude,
            )
            self.filter_rules.append(rule)
            self.rules_listbox.insert(tk.END, rule.display_text())

        output_name = str(config_data.get("output_name", "")).strip()
        self.output_name_var.set(output_name or "提取后的账单列表.xlsx")

        selected_export_columns = config_data.get("selected_export_columns", [])
        self._restore_export_column_selection(selected_export_columns)

    def _restore_export_column_selection(self, selected_columns: list[str]) -> None:
        self.clear_export_column_selection()
        if not selected_columns:
            if self.export_columns_listbox.size() > 0:
                self.select_all_export_columns()
            return

        available_columns = [self.export_columns_listbox.get(index) for index in range(self.export_columns_listbox.size())]
        selected_any = False
        for index, column_name in enumerate(available_columns):
            if column_name in selected_columns:
                self.export_columns_listbox.select_set(index)
                selected_any = True

        if not selected_any and self.export_columns_listbox.size() > 0:
            self.select_all_export_columns()

    def on_column_change(self, _event: tk.Event | None = None) -> None:
        self.refresh_value_preview()

    def refresh_value_preview(self) -> None:
        if self.current_df is None:
            self._clear_value_preview()
            self.preview_hint_var.set("请先选择账单文件。")
            return

        column_name = self.column_var.get().strip()
        if not column_name:
            self._clear_value_preview()
            self.preview_hint_var.set("请选择列名后查看该列可用项目。")
            return

        if column_name not in self.current_df.columns:
            self._clear_value_preview()
            self.preview_hint_var.set(f"未找到列“{column_name}”。")
            return

        series = self.current_df[column_name].dropna().astype(str).str.strip()
        series = series[series != ""]
        value_counts = series.value_counts()

        self.preview_values = value_counts.index.tolist()
        self.value_preview_listbox.delete(0, tk.END)
        for value in self.preview_values:
            count = int(value_counts[value])
            self.value_preview_listbox.insert(tk.END, f"{value}（{count}条）")

        self.preview_hint_var.set(f"当前列“{column_name}”共有 {len(self.preview_values)} 个可用项目。")

    def use_selected_preview_value(self, _event: tk.Event | None = None) -> None:
        selection = self.value_preview_listbox.curselection()
        if not selection:
            messagebox.showwarning("未选择项目", "请先从预览列表中选择一个项目。")
            return

        index = selection[0]
        if index >= len(self.preview_values):
            return

        self.rule_value_var.set(self.preview_values[index])
        self.status_var.set(f"已将“{self.preview_values[index]}”填入匹配内容。")

    def _clear_value_preview(self) -> None:
        self.preview_values.clear()
        self.value_preview_listbox.delete(0, tk.END)

    def add_filter_rule(self) -> None:
        if self.current_df is None:
            messagebox.showwarning("缺少文件", "请先选择账单文件。")
            return

        column_name = self.column_var.get().strip()
        if not column_name:
            messagebox.showwarning("缺少列名", "请选择筛选列。")
            return

        match_value = self.rule_value_var.get().strip()
        if not match_value:
            messagebox.showwarning("缺少匹配内容", "请输入要匹配或排除的内容。")
            return

        rule = FilterRule(
            column_name=column_name,
            match_value=match_value,
            is_exclude=self.rule_mode_var.get() == "排除",
        )
        self.filter_rules.append(rule)
        self.rules_listbox.insert(tk.END, rule.display_text())
        self.rule_value_var.set("")
        self.status_var.set(f"已添加 {len(self.filter_rules)} 个筛选条件。")

    def remove_selected_rule(self) -> None:
        selection = self.rules_listbox.curselection()
        if not selection:
            messagebox.showwarning("未选择条件", "请先选择要删除的筛选条件。")
            return

        for index in reversed(selection):
            self.rules_listbox.delete(index)
            del self.filter_rules[index]

        self.status_var.set(f"当前剩余 {len(self.filter_rules)} 个筛选条件。")

    def clear_rules(self, reset_status: bool = True) -> None:
        self.filter_rules.clear()
        self.rules_listbox.delete(0, tk.END)
        if reset_status:
            self.status_var.set("已清空全部筛选条件。")

    def _populate_export_columns(self, columns: list[str]) -> None:
        self.export_columns_listbox.delete(0, tk.END)
        for column in columns:
            self.export_columns_listbox.insert(tk.END, column)
        self.select_all_export_columns()

    def select_all_export_columns(self) -> None:
        self.export_columns_listbox.select_set(0, tk.END)

    def clear_export_column_selection(self) -> None:
        self.export_columns_listbox.selection_clear(0, tk.END)

    def extract_and_export(self) -> None:
        if self.current_df is None or self.selected_file is None:
            messagebox.showwarning("缺少文件", "请先选择 CSV 或 Excel 格式的账单文件。")
            return

        if not self.filter_rules:
            messagebox.showwarning("缺少筛选条件", "请至少添加一个包含或排除条件。")
            return

        output_name = self.output_name_var.get().strip() or "提取后的账单列表.xlsx"
        if not output_name.lower().endswith(".xlsx"):
            output_name = f"{output_name}.xlsx"

        try:
            filtered_df = self._apply_filter_rules(self.current_df)
        except ValueError:
            self.status_var.set("筛选失败，请检查筛选条件。")
            return

        selected_columns = self._get_selected_export_columns()
        if not selected_columns:
            messagebox.showwarning("缺少导出列", "请至少选择一个需要导出的列。")
            return

        filtered_df = filtered_df.loc[:, selected_columns]

        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        output_path = OUTPUT_DIR / output_name

        try:
            filtered_df.to_excel(output_path, index=False)
        except Exception as exc:
            messagebox.showerror("导出错误", f"导出 Excel 文件失败：\n{exc}")
            self.status_var.set("导出失败。")
            return

        self.status_var.set(f"已导出 {len(filtered_df)} 行匹配数据到 {output_path.resolve()}。")
        messagebox.showinfo(
            "导出完成",
            f"已提取 {len(filtered_df)} 行数据。\n保存位置：\n{output_path.resolve()}",
        )

    @staticmethod
    def _read_bill_file(file_path: Path) -> pd.DataFrame:
        suffix = file_path.suffix.lower()
        if suffix == ".csv":
            return pd.read_csv(file_path)
        if suffix in {".xlsx", ".xls"}:
            return pd.read_excel(file_path)
        raise ValueError("不支持的文件类型，请选择 CSV 或 Excel 文件。")

    def _apply_filter_rules(self, source_df: pd.DataFrame) -> pd.DataFrame:
        include_rules = [rule for rule in self.filter_rules if not rule.is_exclude]
        exclude_rules = [rule for rule in self.filter_rules if rule.is_exclude]

        if include_rules:
            include_rules_by_column: dict[str, list[FilterRule]] = {}
            for rule in include_rules:
                include_rules_by_column.setdefault(rule.column_name, []).append(rule)

            include_mask = pd.Series(True, index=source_df.index)
            for column_rules in include_rules_by_column.values():
                column_mask = pd.Series(False, index=source_df.index)
                for rule in column_rules:
                    column_mask = column_mask | self._build_rule_mask(source_df, rule)
                include_mask = include_mask & column_mask
        else:
            include_mask = pd.Series(True, index=source_df.index)

        if exclude_rules:
            exclude_mask = pd.Series(False, index=source_df.index)
            for rule in exclude_rules:
                exclude_mask = exclude_mask | self._build_rule_mask(source_df, rule)
        else:
            exclude_mask = pd.Series(False, index=source_df.index)

        return source_df[include_mask & ~exclude_mask]

    def _build_rule_mask(self, source_df: pd.DataFrame, rule: FilterRule) -> pd.Series:
        if rule.column_name not in source_df.columns:
            messagebox.showerror("列名无效", f"文件中未找到列“{rule.column_name}”。")
            raise ValueError(f"Missing column: {rule.column_name}")
        return source_df[rule.column_name].astype(str).str.strip() == rule.match_value

    def _get_selected_export_columns(self) -> list[str]:
        indexes = self.export_columns_listbox.curselection()
        columns = [self.export_columns_listbox.get(index) for index in indexes]
        return [str(column) for column in columns]


def main() -> None:
    root = tk.Tk()
    BillExtractionApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
