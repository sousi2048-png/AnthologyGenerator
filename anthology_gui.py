# -*- coding: utf-8 -*-
"""
アンソロジー生成システム GUI
TkinterベースのGUIアプリケーション
"""

import json
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from docx import Document

from anthology_generator import (
    AnthologyGenerator,
    AnthologyWriter,
    BodyTextExtractor,
    LAYOUT_CONFIGS,
    ManuscriptProcessor,
)

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:
    DND_FILES = None
    TkinterDnD = None


class AnthologyGUI:
    """アンソロジー生成システムのGUIクラス"""

    SETTINGS_FILE = "anthology_gui_settings.json"
    MAX_RECENT_ITEMS = 10

    def __init__(self, root):
        self.root = root
        self.root.title("アンソロジー生成システム")
        self.root.geometry("1120x780")
        self.root.minsize(980, 680)

        self.app_dir = self.get_application_dir()
        self.settings_path = os.path.join(self.app_dir, self.SETTINGS_FILE)
        self.settings = self.load_settings()

        self.input_dir_var = tk.StringVar(value=self.settings.get("input_dir", "Input"))
        self.template_path_var = tk.StringVar(value=self.settings.get("template_path", "template.docx"))
        self.output_dir_var = tk.StringVar(value=self.settings.get("output_dir", self.app_dir))
        self.output_filename_var = tk.StringVar(value=self.settings.get("output_filename", "Anthology_Complete.docx"))
        self.anthology_title_var = tk.StringVar(value=self.settings.get("anthology_title", "タイトル"))
        self.open_after_generate_var = tk.BooleanVar(value=bool(self.settings.get("open_after_generate", False)))

        self.layout_label_to_code = {
            config.label: config.code for config in LAYOUT_CONFIGS.values()
        }
        self.layout_var = tk.StringVar(
            value=self.settings.get("layout_label", LAYOUT_CONFIGS["template"].label)
        )
        if self.layout_var.get() not in self.layout_label_to_code:
            self.layout_var.set(LAYOUT_CONFIGS["template"].label)

        self.recent_templates = self.clean_recent_paths(self.settings.get("recent_templates", []))
        self.recent_output_dirs = self.clean_recent_paths(self.settings.get("recent_output_dirs", []))
        self.recent_input_dirs = self.clean_recent_paths(self.settings.get("recent_input_dirs", []))

        self.manuscript_items = []
        self.next_item_id = 1
        self.drag_iid = None
        self.drag_start_index = None
        self.drag_drop_iid = None
        self.drag_window = None
        self.order_was_manually_changed = False
        self.generation_args = None
        self.last_output_path = ""
        self.last_log_text = ""
        self.log_visible = False
        self.template_diagnostics = {}

        self.message_queue = queue.Queue()
        self.is_processing = False

        self.create_widgets()
        self.bind_variable_traces()
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.root.after(100, self.initialize_after_startup)

    def get_application_dir(self):
        if getattr(sys, "frozen", False):
            return os.path.dirname(os.path.abspath(sys.executable))
        return os.path.dirname(os.path.abspath(__file__))

    def load_settings(self):
        if not os.path.exists(self.settings_path):
            return {}
        try:
            with open(self.settings_path, "r", encoding="utf-8") as file:
                data = json.load(file)
            return data if isinstance(data, dict) else {}
        except (OSError, json.JSONDecodeError):
            return {}

    def save_settings(self):
        data = {
            "input_dir": self.input_dir_var.get().strip(),
            "template_path": self.template_path_var.get().strip(),
            "output_dir": self.output_dir_var.get().strip(),
            "output_filename": self.output_filename_var.get().strip(),
            "anthology_title": self.anthology_title_var.get().strip(),
            "layout_label": self.layout_var.get(),
            "open_after_generate": bool(self.open_after_generate_var.get()),
            "recent_templates": self.recent_templates,
            "recent_output_dirs": self.recent_output_dirs,
            "recent_input_dirs": self.recent_input_dirs,
        }
        try:
            with open(self.settings_path, "w", encoding="utf-8") as file:
                json.dump(data, file, ensure_ascii=False, indent=2)
        except OSError:
            pass

    def clean_recent_paths(self, paths):
        result = []
        for path in paths:
            if not isinstance(path, str):
                continue
            path = path.strip()
            if path and path not in result:
                result.append(path)
        return result[: self.MAX_RECENT_ITEMS]

    def add_recent_path(self, collection, path):
        path = path.strip()
        if not path:
            return collection
        return [path] + [item for item in collection if item != path][: self.MAX_RECENT_ITEMS - 1]

    def create_widgets(self):
        """全てのGUIウィジェットを作成"""
        self.configure_styles()

        main_frame = ttk.Frame(self.root, padding=16)
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(0, weight=3)
        main_frame.columnconfigure(1, weight=2)
        main_frame.rowconfigure(1, weight=1)

        header_frame = ttk.Frame(main_frame)
        header_frame.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 14))
        header_frame.columnconfigure(0, weight=1)

        ttk.Label(
            header_frame,
            text="Anthology Generator",
            style="Title.TLabel",
        ).grid(row=0, column=0, sticky=tk.W)
        ttk.Label(
            header_frame,
            text="複数のWord原稿を、指定したテンプレートの書式に統一して結合します。",
            style="Subtle.TLabel",
        ).grid(row=1, column=0, sticky=tk.W, pady=(3, 0))

        self.create_manuscript_panel(main_frame)
        self.create_settings_panel(main_frame)
        self.create_bottom_panel(main_frame)

    def configure_styles(self):
        style = ttk.Style()
        style.configure("Title.TLabel", font=("", 15, "bold"))
        style.configure("Section.TLabel", font=("", 10, "bold"))
        style.configure("Subtle.TLabel", foreground="#555555")
        style.configure("Error.TLabel", foreground="#b00020")
        style.configure("Warning.TLabel", foreground="#8a5a00")
        style.configure("Success.TLabel", foreground="#136f2d")
        style.configure("Primary.TButton", font=("", 11, "bold"), padding=(16, 8))

    def create_manuscript_panel(self, parent):
        panel = ttk.LabelFrame(parent, text="原稿")
        panel.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=(0, 10))
        panel.columnconfigure(0, weight=1)
        panel.rowconfigure(4, weight=1)

        drop_text = (
            "Wordファイルまたはフォルダをここにドロップ"
            if DND_FILES
            else "Wordファイルまたはフォルダを追加してください"
        )
        self.drop_label = ttk.Label(
            panel,
            text=drop_text,
            anchor=tk.CENTER,
            relief=tk.SOLID,
            padding=16,
        )
        self.drop_label.grid(row=0, column=0, sticky=(tk.W, tk.E), padx=10, pady=(10, 8))
        self.register_drop_target(self.drop_label)

        button_frame = ttk.Frame(panel)
        button_frame.grid(row=1, column=0, sticky=(tk.W, tk.E), padx=10, pady=(0, 8))

        ttk.Button(
            button_frame,
            text="Wordファイルを追加",
            command=self.browse_manuscript_files,
        ).grid(row=0, column=0, padx=(0, 6))
        ttk.Button(
            button_frame,
            text="フォルダを選択",
            command=self.browse_input_dir,
        ).grid(row=0, column=1, padx=(0, 6))
        ttk.Button(
            button_frame,
            text="元ファイルを開く",
            command=self.open_selected_manuscript,
        ).grid(row=0, column=2, padx=(0, 6))
        ttk.Button(
            button_frame,
            text="選択を再読み込み",
            command=self.reload_selected_manuscript,
        ).grid(row=0, column=3, padx=(0, 6))
        ttk.Button(
            button_frame,
            text="対象/除外",
            command=self.toggle_selected_manuscript,
        ).grid(row=0, column=4, padx=(0, 6))
        ttk.Button(
            button_frame,
            text="選択を削除",
            command=self.remove_selected_manuscript,
        ).grid(row=0, column=5, padx=(0, 6))
        ttk.Button(
            button_frame,
            text="すべて削除",
            command=self.clear_manuscripts,
        ).grid(row=0, column=6)

        self.manuscript_count_var = tk.StringVar(value="原稿はまだ読み込まれていません")
        ttk.Label(panel, textvariable=self.manuscript_count_var, style="Section.TLabel").grid(
            row=2, column=0, sticky=tk.W, padx=10, pady=(2, 2)
        )
        self.manuscript_error_var = tk.StringVar()
        ttk.Label(panel, textvariable=self.manuscript_error_var, style="Error.TLabel").grid(
            row=3, column=0, sticky=tk.W, padx=10, pady=(0, 5)
        )

        tree_frame = ttk.Frame(panel)
        tree_frame.grid(row=4, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=10, pady=(0, 8))
        tree_frame.columnconfigure(0, weight=1)
        tree_frame.rowconfigure(0, weight=1)

        columns = (
            "order",
            "target",
            "file",
            "title",
            "author",
            "body",
            "afterword",
            "status",
        )
        self.manuscript_tree = ttk.Treeview(
            tree_frame,
            columns=columns,
            show="headings",
            selectmode="browse",
            height=14,
        )
        headings = {
            "order": "順",
            "target": "対象",
            "file": "ファイル",
            "title": "タイトル",
            "author": "作者",
            "body": "本文",
            "afterword": "後書き",
            "status": "状態",
        }
        for column, label in headings.items():
            self.manuscript_tree.heading(column, text=label)
        self.manuscript_tree.column("order", width=42, anchor=tk.CENTER, stretch=False)
        self.manuscript_tree.column("target", width=54, anchor=tk.CENTER, stretch=False)
        self.manuscript_tree.column("file", width=165)
        self.manuscript_tree.column("title", width=165)
        self.manuscript_tree.column("author", width=120)
        self.manuscript_tree.column("body", width=58, anchor=tk.CENTER, stretch=False)
        self.manuscript_tree.column("afterword", width=58, anchor=tk.CENTER, stretch=False)
        self.manuscript_tree.column("status", width=90, stretch=False)
        self.manuscript_tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        self.manuscript_tree.tag_configure("disabled", foreground="#777777")
        self.manuscript_tree.tag_configure("error", foreground="#b00020")
        self.manuscript_tree.tag_configure("dragging", background="#e8f2ff")
        self.manuscript_tree.tag_configure("drop_target", background="#fff4cc")

        tree_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.manuscript_tree.yview)
        tree_scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        self.manuscript_tree.config(yscrollcommand=tree_scrollbar.set)
        self.register_drop_target(self.manuscript_tree)

        self.manuscript_tree.bind("<ButtonPress-1>", self.on_tree_press)
        self.manuscript_tree.bind("<B1-Motion>", self.on_tree_motion)
        self.manuscript_tree.bind("<ButtonRelease-1>", self.on_tree_release)
        self.manuscript_tree.bind("<Double-1>", self.on_tree_double_click)
        self.manuscript_tree.bind("<<TreeviewSelect>>", self.update_selected_detail)

        self.selected_detail_var = tk.StringVar(value="原稿を選択すると詳細を表示します。")
        ttk.Label(panel, textvariable=self.selected_detail_var, style="Subtle.TLabel", wraplength=620).grid(
            row=5, column=0, sticky=(tk.W, tk.E), padx=10, pady=(0, 6)
        )

        self.order_hint_var = tk.StringVar(
            value="表示されている一覧順で生成します。行をドラッグすると順番を調整できます。"
        )
        ttk.Label(panel, textvariable=self.order_hint_var, style="Subtle.TLabel").grid(
            row=6, column=0, sticky=tk.W, padx=10, pady=(0, 10)
        )

    def create_settings_panel(self, parent):
        container = ttk.Frame(parent)
        container.grid(row=1, column=1, sticky=(tk.W, tk.E, tk.N, tk.S), padx=(10, 0))
        container.columnconfigure(0, weight=1)
        container.rowconfigure(0, weight=0)
        container.rowconfigure(1, weight=0)
        container.rowconfigure(2, weight=1)

        anthology_panel = ttk.LabelFrame(container, text="アンソロジー設定")
        anthology_panel.grid(row=0, column=0, sticky=(tk.W, tk.E), pady=(0, 10))
        anthology_panel.columnconfigure(1, weight=1)

        row = 0
        ttk.Label(anthology_panel, text="入力フォルダ:").grid(row=row, column=0, sticky=tk.W, padx=10, pady=(10, 3))
        self.input_dir_combo = ttk.Combobox(
            anthology_panel,
            textvariable=self.input_dir_var,
            values=self.recent_input_dirs,
        )
        self.input_dir_combo.grid(row=row, column=1, sticky=(tk.W, tk.E), padx=5, pady=(10, 3))
        ttk.Button(anthology_panel, text="参照...", command=self.browse_input_dir).grid(
            row=row, column=2, padx=10, pady=(10, 3)
        )

        row += 1
        ttk.Label(anthology_panel, text="書名:").grid(row=row, column=0, sticky=tk.W, padx=10, pady=3)
        ttk.Entry(anthology_panel, textvariable=self.anthology_title_var).grid(
            row=row, column=1, columnspan=2, sticky=(tk.W, tk.E), padx=(5, 10), pady=3
        )

        row += 1
        self.title_error_var = tk.StringVar()
        ttk.Label(anthology_panel, textvariable=self.title_error_var, style="Error.TLabel").grid(
            row=row, column=1, columnspan=2, sticky=tk.W, padx=(5, 10), pady=(0, 6)
        )

        template_panel = ttk.LabelFrame(container, text="書式")
        template_panel.grid(row=1, column=0, sticky=(tk.W, tk.E), pady=(0, 10))
        template_panel.columnconfigure(1, weight=1)

        row = 0
        ttk.Label(template_panel, text="書式テンプレート:").grid(row=row, column=0, sticky=tk.W, padx=10, pady=(10, 3))
        self.template_combo = ttk.Combobox(
            template_panel,
            textvariable=self.template_path_var,
            values=self.recent_templates,
        )
        self.template_combo.grid(row=row, column=1, sticky=(tk.W, tk.E), padx=5, pady=(10, 3))
        ttk.Button(template_panel, text="変更", command=self.browse_template_file).grid(
            row=row, column=2, padx=10, pady=(10, 3)
        )

        row += 1
        self.template_error_var = tk.StringVar()
        ttk.Label(template_panel, textvariable=self.template_error_var, style="Error.TLabel").grid(
            row=row, column=1, columnspan=2, sticky=tk.W, padx=(5, 10), pady=(0, 5)
        )

        row += 1
        self.template_summary_var = tk.StringVar(value="テンプレートを確認中です。")
        ttk.Label(template_panel, textvariable=self.template_summary_var, wraplength=360).grid(
            row=row, column=0, columnspan=3, sticky=(tk.W, tk.E), padx=10, pady=(2, 8)
        )

        row += 1
        ttk.Label(template_panel, text="書式の適用方法:").grid(row=row, column=0, sticky=tk.W, padx=10, pady=3)
        layout_combo = ttk.Combobox(
            template_panel,
            textvariable=self.layout_var,
            values=list(self.layout_label_to_code.keys()),
            state="readonly",
        )
        layout_combo.grid(row=row, column=1, columnspan=2, sticky=(tk.W, tk.E), padx=(5, 10), pady=3)

        row += 1
        self.layout_description_var = tk.StringVar()
        ttk.Label(template_panel, textvariable=self.layout_description_var, style="Subtle.TLabel", wraplength=360).grid(
            row=row, column=0, columnspan=3, sticky=(tk.W, tk.E), padx=10, pady=(0, 10)
        )

        output_panel = ttk.LabelFrame(container, text="出力設定")
        output_panel.grid(row=2, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        output_panel.columnconfigure(1, weight=1)

        row = 0
        ttk.Label(output_panel, text="ファイル名:").grid(row=row, column=0, sticky=tk.W, padx=10, pady=(10, 3))
        ttk.Entry(output_panel, textvariable=self.output_filename_var).grid(
            row=row, column=1, columnspan=2, sticky=(tk.W, tk.E), padx=(5, 10), pady=(10, 3)
        )

        row += 1
        self.output_filename_error_var = tk.StringVar()
        ttk.Label(output_panel, textvariable=self.output_filename_error_var, style="Error.TLabel").grid(
            row=row, column=1, columnspan=2, sticky=tk.W, padx=(5, 10), pady=(0, 5)
        )

        row += 1
        ttk.Label(output_panel, text="保存先:").grid(row=row, column=0, sticky=tk.W, padx=10, pady=3)
        self.output_dir_combo = ttk.Combobox(
            output_panel,
            textvariable=self.output_dir_var,
            values=self.recent_output_dirs,
        )
        self.output_dir_combo.grid(row=row, column=1, sticky=(tk.W, tk.E), padx=5, pady=3)
        ttk.Button(output_panel, text="変更", command=self.browse_output_dir).grid(
            row=row, column=2, padx=10, pady=3
        )

        row += 1
        self.output_dir_error_var = tk.StringVar()
        ttk.Label(output_panel, textvariable=self.output_dir_error_var, style="Error.TLabel").grid(
            row=row, column=1, columnspan=2, sticky=tk.W, padx=(5, 10), pady=(0, 5)
        )

        row += 1
        self.output_warning_var = tk.StringVar()
        ttk.Label(output_panel, textvariable=self.output_warning_var, style="Warning.TLabel", wraplength=360).grid(
            row=row, column=0, columnspan=3, sticky=(tk.W, tk.E), padx=10, pady=(0, 6)
        )

        row += 1
        ttk.Checkbutton(
            output_panel,
            text="生成後にWordで開く",
            variable=self.open_after_generate_var,
            command=self.on_settings_changed,
        ).grid(row=row, column=0, columnspan=3, sticky=tk.W, padx=10, pady=(2, 10))

    def create_bottom_panel(self, parent):
        bottom = ttk.Frame(parent)
        bottom.grid(row=2, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(12, 0))
        bottom.columnconfigure(0, weight=1)

        preflight_frame = ttk.LabelFrame(bottom, text="生成前チェック")
        preflight_frame.grid(row=0, column=0, sticky=(tk.W, tk.E))
        preflight_frame.columnconfigure(0, weight=1)
        preflight_frame.columnconfigure(1, weight=0)

        self.validation_var = tk.StringVar(value="原稿を読み込んでください")
        self.validation_label = ttk.Label(preflight_frame, textvariable=self.validation_var, wraplength=780)
        self.validation_label.grid(row=0, column=0, sticky=(tk.W, tk.E), padx=10, pady=(8, 3))

        self.preflight_text = tk.Text(preflight_frame, height=5, wrap=tk.WORD, relief=tk.FLAT)
        self.preflight_text.grid(row=1, column=0, sticky=(tk.W, tk.E), padx=10, pady=(0, 8))
        self.preflight_text.config(state=tk.DISABLED)

        action_frame = ttk.Frame(preflight_frame)
        action_frame.grid(row=0, column=1, rowspan=2, sticky=(tk.E, tk.S), padx=10, pady=10)
        self.generate_button = ttk.Button(
            action_frame,
            text="アンソロジーを生成",
            command=self.start_generation,
            style="Primary.TButton",
        )
        self.generate_button.grid(row=0, column=0, sticky=(tk.E, tk.S))
        self.generate_button.config(state=tk.DISABLED)

        progress_frame = ttk.Frame(bottom)
        progress_frame.grid(row=1, column=0, sticky=(tk.W, tk.E), pady=(8, 0))
        progress_frame.columnconfigure(1, weight=1)

        self.status_line_var = tk.StringVar(value="待機中")
        ttk.Label(progress_frame, textvariable=self.status_line_var).grid(row=0, column=0, sticky=tk.W, padx=(0, 8))
        self.progress_bar = ttk.Progressbar(progress_frame, mode="indeterminate")
        self.progress_bar.grid(row=0, column=1, sticky=(tk.W, tk.E))

        self.completion_frame = ttk.Frame(bottom)
        self.completion_frame.grid(row=2, column=0, sticky=tk.W, pady=(8, 0))
        ttk.Button(self.completion_frame, text="Wordで開く", command=self.open_output_file).grid(row=0, column=0, padx=(0, 6))
        ttk.Button(self.completion_frame, text="保存先を表示", command=self.reveal_output_file).grid(row=0, column=1, padx=(0, 6))
        ttk.Button(self.completion_frame, text="ログをコピー", command=self.copy_log).grid(row=0, column=2, padx=(0, 6))
        ttk.Button(self.completion_frame, text="もう一度生成", command=self.start_generation).grid(row=0, column=3, padx=(0, 6))
        self.completion_frame.grid_remove()

        self.log_toggle_button = ttk.Button(bottom, text="▶ 詳細ログ", command=self.toggle_log)
        self.log_toggle_button.grid(row=3, column=0, sticky=tk.W, pady=(8, 0))

        self.log_container = ttk.LabelFrame(bottom, text="詳細ログ")
        self.log_container.grid(row=4, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(4, 0))
        self.log_container.columnconfigure(0, weight=1)
        self.log_container.rowconfigure(0, weight=1)

        self.status_text = tk.Text(self.log_container, height=9, wrap=tk.WORD)
        self.status_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=(8, 0), pady=8)
        scrollbar = ttk.Scrollbar(self.log_container, orient=tk.VERTICAL, command=self.status_text.yview)
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S), padx=(0, 8), pady=8)
        self.status_text.config(yscrollcommand=scrollbar.set)
        self.status_text.config(state=tk.DISABLED)
        self.set_log_visible(False)

    def bind_variable_traces(self):
        for var in (
            self.input_dir_var,
            self.template_path_var,
            self.output_dir_var,
            self.output_filename_var,
            self.anthology_title_var,
            self.layout_var,
        ):
            var.trace_add("write", lambda *_args: self.on_settings_changed())

    def initialize_after_startup(self):
        self.update_template_diagnostics()
        self.update_layout_description()
        self.load_input_dir(silent=True)
        self.update_summary()

    def register_drop_target(self, widget):
        if not DND_FILES or not hasattr(widget, "drop_target_register"):
            return
        widget.drop_target_register(DND_FILES)
        widget.dnd_bind("<<Drop>>", self.on_drop)

    def resolve_user_path(self, path):
        path = path.strip()
        if not path:
            return ""
        if os.path.isabs(path):
            return os.path.abspath(path)
        current_path = os.path.abspath(path)
        if os.path.exists(current_path):
            return current_path
        return os.path.abspath(os.path.join(self.app_dir, path))

    def get_input_dir(self):
        return self.resolve_user_path(self.input_dir_var.get())

    def get_template_path(self):
        return self.resolve_user_path(self.template_path_var.get())

    def get_output_dir(self):
        return self.resolve_user_path(self.output_dir_var.get())

    def get_output_filename(self):
        filename = self.output_filename_var.get().strip()
        if filename and not filename.lower().endswith(".docx"):
            filename += ".docx"
        return filename

    def get_output_path(self):
        filename = self.get_output_filename()
        output_dir = self.get_output_dir()
        if not filename or not output_dir:
            return ""
        return os.path.abspath(os.path.join(output_dir, filename))

    def set_output_path(self, output_path):
        self.output_dir_var.set(os.path.dirname(output_path))
        self.output_filename_var.set(os.path.basename(output_path))

    def browse_input_dir(self):
        directory = filedialog.askdirectory(
            title="入力フォルダを選択",
            initialdir=self.get_input_dir() if os.path.isdir(self.get_input_dir()) else self.app_dir,
        )
        if directory:
            self.input_dir_var.set(directory)
            self.recent_input_dirs = self.add_recent_path(self.recent_input_dirs, directory)
            self.input_dir_combo.config(values=self.recent_input_dirs)
            self.load_input_dir(silent=False)
            self.save_settings()

    def browse_template_file(self):
        filename = filedialog.askopenfilename(
            title="テンプレートファイルを選択",
            initialdir=os.path.dirname(self.get_template_path()) if os.path.exists(self.get_template_path()) else self.app_dir,
            filetypes=[("Word文書", "*.docx"), ("全てのファイル", "*.*")],
        )
        if filename:
            self.template_path_var.set(filename)
            self.recent_templates = self.add_recent_path(self.recent_templates, filename)
            self.template_combo.config(values=self.recent_templates)
            self.update_template_diagnostics()
            self.save_settings()

    def browse_output_dir(self):
        directory = filedialog.askdirectory(
            title="保存先フォルダを選択",
            initialdir=self.get_output_dir() if os.path.isdir(self.get_output_dir()) else self.app_dir,
        )
        if directory:
            self.output_dir_var.set(directory)
            self.recent_output_dirs = self.add_recent_path(self.recent_output_dirs, directory)
            self.output_dir_combo.config(values=self.recent_output_dirs)
            self.save_settings()

    def browse_manuscript_files(self):
        filenames = filedialog.askopenfilenames(
            title="原稿ファイルを追加",
            initialdir=self.get_input_dir() if os.path.isdir(self.get_input_dir()) else self.app_dir,
            filetypes=[("Word文書", "*.docx"), ("全てのファイル", "*.*")],
        )
        if filenames:
            self.add_paths(list(filenames), replace=False)

    def load_input_dir(self, silent=False):
        input_dir = self.get_input_dir()
        if not input_dir:
            if not silent:
                self.show_error("入力フォルダを指定してください。")
            return
        if not os.path.isdir(input_dir):
            if not silent:
                self.show_error(f"入力フォルダが存在しません: {input_dir}")
            self.update_summary()
            return
        self.add_paths([input_dir], replace=True, silent=silent)

    def on_drop(self, event):
        paths = list(self.root.tk.splitlist(event.data))
        if not paths:
            return
        if len(paths) == 1 and os.path.isdir(paths[0]):
            self.input_dir_var.set(paths[0])
            self.recent_input_dirs = self.add_recent_path(self.recent_input_dirs, paths[0])
            self.input_dir_combo.config(values=self.recent_input_dirs)
        self.add_paths(paths, replace=False)

    def add_paths(self, paths, replace=False, silent=False):
        docx_paths = self.expand_docx_paths(paths)
        if not docx_paths:
            if not silent:
                self.show_error("追加できる.docxファイルが見つかりませんでした。")
            self.update_summary()
            return

        if replace:
            self.manuscript_items = []
            self.order_was_manually_changed = False

        existing_paths = {
            os.path.normcase(os.path.abspath(item["path"]))
            for item in self.manuscript_items
        }
        processor = ManuscriptProcessor()
        added_count = 0

        for path in docx_paths:
            absolute_path = os.path.abspath(path)
            normalized_path = os.path.normcase(absolute_path)
            if normalized_path in existing_paths:
                continue

            item = self.create_manuscript_item(processor, absolute_path)
            self.manuscript_items.append(item)
            existing_paths.add(normalized_path)
            added_count += 1

        if added_count == 0 and not silent:
            self.show_error("指定された原稿は既に一覧にあります。")
            return

        self.refresh_manuscript_tree()
        self.update_summary()

    def expand_docx_paths(self, paths):
        docx_paths = []
        for path in paths:
            path = path.strip()
            if not path:
                continue
            if os.path.isdir(path):
                for filename in sorted(os.listdir(path), key=str.lower):
                    if filename.lower().endswith(".docx") and not filename.startswith("~$"):
                        docx_paths.append(os.path.join(path, filename))
            elif os.path.isfile(path) and path.lower().endswith(".docx") and not os.path.basename(path).startswith("~$"):
                docx_paths.append(path)
        return docx_paths

    def create_manuscript_item(self, processor, path, existing_item=None):
        item_id = existing_item["id"] if existing_item else str(self.next_item_id)
        if existing_item is None:
            self.next_item_id += 1

        base_item = {
            "id": item_id,
            "path": path,
            "file": os.path.basename(path),
            "title": "",
            "author": "",
            "body": "-",
            "afterword": "-",
            "status": "未確認",
            "error": "",
            "valid": False,
            "enabled": False,
        }

        try:
            manuscript = processor.process_file(path)
            base_item.update(
                {
                    "title": manuscript.title,
                    "author": manuscript.author,
                    "body": "OK",
                    "afterword": "あり" if manuscript.afterword.strip() else "なし",
                    "status": "OK",
                    "valid": True,
                    "enabled": existing_item.get("enabled", True) if existing_item else True,
                }
            )
        except Exception as e:
            base_item.update(
                {
                    "status": "エラー",
                    "error": str(e),
                    "enabled": False,
                }
            )
        return base_item

    def refresh_manuscript_tree(self):
        self.manuscript_tree.delete(*self.manuscript_tree.get_children())
        for index, item in enumerate(self.manuscript_items, 1):
            target = "対象" if item["enabled"] else "除外"
            status = item["status"] if item["enabled"] or not item["valid"] else "対象外"
            self.manuscript_tree.insert(
                "",
                tk.END,
                iid=item["id"],
                tags=self.get_tree_item_tags(item),
                values=(
                    index,
                    target,
                    item["file"],
                    item["title"] or "-",
                    item["author"] or "-",
                    item["body"],
                    item["afterword"],
                    status,
                ),
            )

    def get_tree_item_tags(self, item, extra_tags=None):
        tags = []
        if not item["enabled"]:
            tags.append("disabled")
        if not item["valid"]:
            tags.append("error")
        if extra_tags:
            tags.extend(extra_tags)
        return tuple(tags)

    def find_item_by_id(self, item_id):
        for item in self.manuscript_items:
            if item["id"] == item_id:
                return item
        return None

    def set_tree_item_tags(self, item_id, extra_tags=None):
        item = self.find_item_by_id(item_id)
        if not item or not self.manuscript_tree.exists(item_id):
            return
        self.manuscript_tree.item(item_id, tags=self.get_tree_item_tags(item, extra_tags))

    def clear_drag_row_tags(self):
        for iid in self.manuscript_tree.get_children():
            self.set_tree_item_tags(iid)

    def update_order_numbers(self):
        for index, iid in enumerate(self.manuscript_tree.get_children(), 1):
            self.manuscript_tree.set(iid, "order", index)

    def sync_items_from_tree(self):
        item_by_id = {item["id"]: item for item in self.manuscript_items}
        self.manuscript_items = [
            item_by_id[iid]
            for iid in self.manuscript_tree.get_children()
            if iid in item_by_id
        ]

    def get_selected_item(self):
        selected = self.manuscript_tree.selection()
        if not selected:
            return None
        selected_id = selected[0]
        for item in self.manuscript_items:
            if item["id"] == selected_id:
                return item
        return None

    def update_selected_detail(self, _event=None):
        item = self.get_selected_item()
        if not item:
            self.selected_detail_var.set("原稿を選択すると詳細を表示します。")
            return
        if item["valid"]:
            self.selected_detail_var.set(
                f"{item['file']} / タイトル: {item['title']} / 作者: {item['author']} / "
                f"本文: {item['body']} / 後書き: {item['afterword']}"
            )
        else:
            self.selected_detail_var.set(f"{item['file']} / {item['error']}")

    def on_tree_press(self, event):
        if self.is_processing:
            return
        iid = self.manuscript_tree.identify_row(event.y)
        if not iid:
            self.drag_iid = None
            self.drag_start_index = None
            return
        self.drag_iid = iid
        self.drag_start_index = self.manuscript_tree.index(iid)
        self.drag_drop_iid = None
        self.manuscript_tree.selection_set(iid)
        self.manuscript_tree.focus(iid)
        self.set_tree_item_tags(iid, ("dragging",))
        self.create_drag_preview(iid, event)

    def on_tree_motion(self, event):
        if self.is_processing or not self.drag_iid:
            return
        self.position_drag_preview(event)
        self.auto_scroll_manuscript_tree(event.y)
        target_iid = self.manuscript_tree.identify_row(event.y)
        if target_iid == self.drag_drop_iid:
            return
        if self.drag_drop_iid and self.drag_drop_iid != self.drag_iid:
            self.set_tree_item_tags(self.drag_drop_iid)
        self.drag_drop_iid = target_iid
        if target_iid and target_iid != self.drag_iid:
            self.set_tree_item_tags(target_iid, ("drop_target",))
        self.set_tree_item_tags(self.drag_iid, ("dragging",))

    def on_tree_release(self, event):
        if self.drag_iid and self.manuscript_tree.exists(self.drag_iid):
            drop_index = self.get_drop_index(event)
            current_index = self.manuscript_tree.index(self.drag_iid)
            if drop_index > current_index:
                drop_index -= 1
            drop_index = max(0, min(drop_index, len(self.manuscript_tree.get_children()) - 1))
            if drop_index != current_index:
                self.manuscript_tree.move(self.drag_iid, "", drop_index)
                self.sync_items_from_tree()
                self.order_was_manually_changed = True
                self.update_order_numbers()
                self.update_summary()
            self.manuscript_tree.selection_set(self.drag_iid)
        self.destroy_drag_preview()
        self.clear_drag_row_tags()
        self.drag_iid = None
        self.drag_start_index = None
        self.drag_drop_iid = None

    def get_drop_index(self, event):
        children = list(self.manuscript_tree.get_children())
        if not children:
            return 0

        target_iid = self.manuscript_tree.identify_row(event.y)
        if not target_iid:
            return 0 if event.y < 0 else len(children)

        target_index = self.manuscript_tree.index(target_iid)
        bbox = self.manuscript_tree.bbox(target_iid)
        if bbox and event.y > bbox[1] + (bbox[3] / 2):
            return target_index + 1
        return target_index

    def create_drag_preview(self, item_id, event):
        item = self.find_item_by_id(item_id)
        if not item:
            return
        self.destroy_drag_preview()

        window = tk.Toplevel(self.root)
        window.overrideredirect(True)
        try:
            window.attributes("-topmost", True)
            window.attributes("-alpha", 0.94)
        except tk.TclError:
            pass

        frame = tk.Frame(
            window,
            background="#ffffff",
            highlightbackground="#5b8def",
            highlightthickness=1,
            padx=12,
            pady=8,
        )
        frame.pack(fill=tk.BOTH, expand=True)

        title = item["title"] or item["file"]
        subtitle = f"{item['file']} / {item['author'] or '-'}"
        tk.Label(
            frame,
            text=title,
            background="#ffffff",
            foreground="#1f2937",
            font=("", 10, "bold"),
            anchor=tk.W,
        ).pack(fill=tk.X)
        tk.Label(
            frame,
            text=subtitle,
            background="#ffffff",
            foreground="#4b5563",
            anchor=tk.W,
        ).pack(fill=tk.X, pady=(2, 0))

        self.drag_window = window
        self.position_drag_preview(event)

    def position_drag_preview(self, event):
        if not self.drag_window:
            return
        x = event.x_root + 16
        y = event.y_root + 14
        self.drag_window.geometry(f"+{x}+{y}")

    def destroy_drag_preview(self):
        if self.drag_window:
            try:
                self.drag_window.destroy()
            except tk.TclError:
                pass
        self.drag_window = None

    def auto_scroll_manuscript_tree(self, y):
        height = self.manuscript_tree.winfo_height()
        if y < 24:
            self.manuscript_tree.yview_scroll(-1, "units")
        elif y > height - 24:
            self.manuscript_tree.yview_scroll(1, "units")

    def on_tree_double_click(self, _event):
        self.toggle_selected_manuscript()

    def open_selected_manuscript(self):
        item = self.get_selected_item()
        if not item:
            return
        try:
            os.startfile(item["path"])
        except OSError as e:
            self.show_error(f"元ファイルを開けませんでした: {e}")

    def reload_selected_manuscript(self):
        item = self.get_selected_item()
        if not item:
            return
        processor = ManuscriptProcessor()
        reloaded_item = self.create_manuscript_item(processor, item["path"], existing_item=item)
        self.manuscript_items = [
            reloaded_item if current["id"] == item["id"] else current
            for current in self.manuscript_items
        ]
        self.refresh_manuscript_tree()
        self.manuscript_tree.selection_set(reloaded_item["id"])
        self.update_selected_detail()
        self.update_summary()

    def toggle_selected_manuscript(self):
        item = self.get_selected_item()
        if not item:
            return
        if not item["valid"]:
            self.show_error("読み込めない原稿は対象にできません。修正後に再読み込みしてください。")
            return
        item["enabled"] = not item["enabled"]
        self.refresh_manuscript_tree()
        self.manuscript_tree.selection_set(item["id"])
        self.update_selected_detail()
        self.update_summary()

    def remove_selected_manuscript(self):
        item = self.get_selected_item()
        if not item:
            return
        self.manuscript_items = [
            current for current in self.manuscript_items if current["id"] != item["id"]
        ]
        self.refresh_manuscript_tree()
        self.update_selected_detail()
        self.update_summary()

    def clear_manuscripts(self):
        self.manuscript_items = []
        self.order_was_manually_changed = False
        self.refresh_manuscript_tree()
        self.update_selected_detail()
        self.update_summary()

    def get_ordered_file_paths(self):
        return [
            item["path"]
            for item in self.manuscript_items
            if item["valid"] and item["enabled"]
        ]

    def update_template_diagnostics(self):
        template_path = self.get_template_path()
        diagnostics = {
            "exists": False,
            "can_read": False,
            "required_styles": {},
            "missing_styles": [],
            "summary": "テンプレートを選択してください。",
            "error": "",
        }

        if not template_path:
            diagnostics["error"] = "テンプレートファイルを指定してください。"
            self.template_diagnostics = diagnostics
            self.template_summary_var.set(diagnostics["summary"])
            return

        diagnostics["path"] = template_path
        diagnostics["filename"] = os.path.basename(template_path)

        if not os.path.exists(template_path):
            diagnostics["error"] = f"テンプレートファイルが存在しません: {template_path}"
            self.template_diagnostics = diagnostics
            self.template_summary_var.set("テンプレートが見つかりません。")
            return

        diagnostics["exists"] = True

        try:
            doc = Document(template_path)
            diagnostics["can_read"] = True
            style_names = {style.name for style in doc.styles}
            style_ids = {style.style_id for style in doc.styles}
            required = [
                AnthologyWriter.STYLE_TITLE,
                AnthologyWriter.STYLE_AUTHOR,
                AnthologyWriter.STYLE_BODY,
            ]
            for style_name in required:
                diagnostics["required_styles"][style_name] = style_name in style_names or style_name in style_ids
            diagnostics["missing_styles"] = [
                style for style, exists in diagnostics["required_styles"].items() if not exists
            ]

            section = doc.sections[0] if doc.sections else None
            if section:
                width_cm = section.page_width.cm
                height_cm = section.page_height.cm
                orientation = "横" if width_cm > height_cm else "縦"
                diagnostics["page"] = f"{width_cm:.1f}cm x {height_cm:.1f}cm / {orientation}"
            else:
                diagnostics["page"] = "ページ情報なし"

            style_lines = []
            labels = {
                AnthologyWriter.STYLE_TITLE: "タイトル用スタイル",
                AnthologyWriter.STYLE_AUTHOR: "作者用スタイル",
                AnthologyWriter.STYLE_BODY: "本文用スタイル",
            }
            for style_name in required:
                mark = "OK" if diagnostics["required_styles"][style_name] else "不足"
                style_lines.append(f"{labels[style_name]}: {mark}")

            diagnostics["summary"] = (
                f"{diagnostics['filename']} / {diagnostics['page']}\n"
                + " / ".join(style_lines)
                + "\n目次リンク用の見出し設定は生成時に自動追加します。"
            )
        except Exception as e:
            diagnostics["error"] = f"テンプレートを読み込めません: {e}"
            diagnostics["summary"] = "テンプレートを読み込めません。"

        self.template_diagnostics = diagnostics
        self.template_summary_var.set(diagnostics["summary"])
        self.update_summary()

    def update_layout_description(self):
        layout_code = self.layout_label_to_code.get(self.layout_var.get(), "template")
        descriptions = {
            "template": "テンプレートの段組設定を使用します。本文の基本書式はテンプレート側のスタイルに統一されます。",
            "single_column": "本文ページを単段組で生成します。",
            "two_column": "本文ページを二段組で生成します。",
            "three_column": "本文ページを三段組で生成します。",
        }
        self.layout_description_var.set(descriptions.get(layout_code, descriptions["template"]))

    def collect_validation(self):
        self.title_error_var.set("")
        self.template_error_var.set("")
        self.output_filename_error_var.set("")
        self.output_dir_error_var.set("")
        self.output_warning_var.set("")
        self.manuscript_error_var.set("")

        issues = []
        warnings = []

        title = self.anthology_title_var.get().strip()
        if not title:
            message = "書名を入力してください。"
            self.title_error_var.set(message)
            issues.append(message)

        template_path = self.get_template_path()
        diagnostics = self.template_diagnostics
        if not template_path:
            message = "テンプレートファイルを指定してください。"
            self.template_error_var.set(message)
            issues.append(message)
        elif diagnostics.get("error"):
            message = diagnostics["error"]
            self.template_error_var.set(message)
            issues.append(message)
        elif diagnostics.get("missing_styles"):
            message = "テンプレートに必要なスタイルが不足しています: " + ", ".join(diagnostics["missing_styles"])
            self.template_error_var.set(message)
            issues.append(message)

        output_dir = self.get_output_dir()
        if not output_dir:
            message = "保存先フォルダを指定してください。"
            self.output_dir_error_var.set(message)
            issues.append(message)
        elif not os.path.isdir(output_dir):
            message = f"保存先フォルダが存在しません: {output_dir}"
            self.output_dir_error_var.set(message)
            issues.append(message)

        filename = self.get_output_filename()
        if not filename:
            message = "ファイル名を入力してください。"
            self.output_filename_error_var.set(message)
            issues.append(message)
        elif any(char in filename for char in '\\/:*?"<>|'):
            message = 'ファイル名に使用できない文字が含まれています: \\ / : * ? " < > |'
            self.output_filename_error_var.set(message)
            issues.append(message)

        output_path = self.get_output_path()
        if output_path and os.path.exists(output_path):
            warning = "同じ名前のファイルが既に存在します。生成時に上書き確認を表示します。"
            self.output_warning_var.set(warning)
            warnings.append(warning)

        enabled_items = [item for item in self.manuscript_items if item["enabled"]]
        invalid_enabled = [item for item in enabled_items if not item["valid"]]
        invalid_all = [item for item in self.manuscript_items if not item["valid"]]
        if not enabled_items:
            message = "生成対象の原稿がありません。"
            self.manuscript_error_var.set(message)
            issues.append(message)
        elif invalid_enabled:
            message = "読み込めない原稿が生成対象に含まれています。"
            self.manuscript_error_var.set(message)
            issues.append(message)
        elif invalid_all:
            warnings.append(f"読み込みエラーの原稿が {len(invalid_all)}件あります。除外中です。")

        matubi_path = self.get_matubi_path()
        if matubi_path and os.path.exists(matubi_path):
            matubi_status = "あり"
        else:
            matubi_status = "なし"
            warnings.append("matubi.docx が見つかりません。奥付ページはスキップされます。")

        preflight_lines = [
            f"原稿: {len(enabled_items)}件",
            f"読み込みエラー: {len(invalid_all)}件",
            f"テンプレート: {'OK' if not diagnostics.get('error') and not diagnostics.get('missing_styles') else '要確認'}",
            f"matubi.docx: {matubi_status}",
            f"保存先: {'既存ファイルあり' if output_path and os.path.exists(output_path) else 'OK'}",
            "Word目次: 生成後にWordで開いて更新が必要です",
        ]
        if issues:
            preflight_lines.extend(["", "問題:"] + [f"・{issue}" for issue in issues[:5]])
        if warnings:
            preflight_lines.extend(["", "確認:"] + [f"・{warning}" for warning in warnings[:5]])

        return not issues, issues, warnings, preflight_lines

    def update_summary(self):
        if not hasattr(self, "generate_button"):
            return

        self.update_layout_description()
        total_count = len(self.manuscript_items)
        enabled_count = sum(1 for item in self.manuscript_items if item["enabled"])
        invalid_count = sum(1 for item in self.manuscript_items if not item["valid"])

        if total_count == 0:
            self.manuscript_count_var.set("原稿はまだ読み込まれていません")
        else:
            order_text = "ドラッグ調整済み" if self.order_was_manually_changed else "一覧順"
            self.manuscript_count_var.set(
                f"{total_count}件の原稿 / 生成対象 {enabled_count}件 / エラー {invalid_count}件 / 生成順: {order_text}"
            )

        if self.order_was_manually_changed:
            self.order_hint_var.set("ドラッグで変更した一覧順で生成します。原稿ファイル内の順番情報は参照しません。")
        else:
            self.order_hint_var.set("表示されている一覧順で生成します。行をドラッグすると順番を調整できます。")

        valid, issues, _warnings, preflight_lines = self.collect_validation()
        self.write_preflight(preflight_lines)
        if valid:
            self.validation_var.set(f"{enabled_count}件の原稿を生成できます")
            self.validation_label.configure(style="Success.TLabel")
        else:
            self.validation_var.set(issues[0] if issues else "設定を確認してください")
            self.validation_label.configure(style="Error.TLabel")

        if not self.is_processing:
            self.generate_button.config(state=tk.NORMAL if valid else tk.DISABLED)

    def write_preflight(self, lines):
        self.preflight_text.config(state=tk.NORMAL)
        self.preflight_text.delete("1.0", tk.END)
        self.preflight_text.insert(tk.END, "\n".join(lines))
        self.preflight_text.config(state=tk.DISABLED)

    def on_settings_changed(self):
        self.update_layout_description()
        self.update_template_diagnostics_if_changed()
        self.update_summary()

    def update_template_diagnostics_if_changed(self):
        template_path = self.get_template_path()
        if self.template_diagnostics.get("path") != template_path:
            self.update_template_diagnostics()

    def get_matubi_path(self):
        template_path = self.get_template_path()
        if not template_path:
            return ""
        return os.path.join(os.path.dirname(os.path.abspath(template_path)), "matubi.docx")

    def update_status(self, message):
        self.last_log_text += message + "\n"
        self.status_line_var.set(message.strip()[:120] if message.strip() else "処理中")
        self.status_text.config(state=tk.NORMAL)
        self.status_text.insert(tk.END, message + "\n")
        self.status_text.see(tk.END)
        self.status_text.config(state=tk.DISABLED)
        self.root.update_idletasks()

    def set_log_visible(self, visible):
        self.log_visible = visible
        if visible:
            self.log_container.grid()
            self.log_toggle_button.config(text="▼ 詳細ログ")
        else:
            self.log_container.grid_remove()
            self.log_toggle_button.config(text="▶ 詳細ログ")

    def toggle_log(self):
        self.set_log_visible(not self.log_visible)

    def confirm_output_overwrite_if_needed(self):
        output_path = self.get_output_path()
        if not output_path or not os.path.exists(output_path):
            return True
        result = messagebox.askyesnocancel(
            "既存ファイルがあります",
            "同じ名前のファイルが既に存在します。\n\n"
            "はい: 上書きする\n"
            "いいえ: ファイル名に連番を付ける\n"
            "キャンセル: 生成を中止する",
        )
        if result is None:
            return False
        if result is True:
            return True

        numbered_path = self.make_numbered_output_path(output_path)
        self.set_output_path(numbered_path)
        self.update_summary()
        return True

    def make_numbered_output_path(self, path):
        base, ext = os.path.splitext(path)
        for index in range(1, 1000):
            candidate = f"{base}_{index:02d}{ext}"
            if not os.path.exists(candidate):
                return candidate
        return path

    def start_generation(self):
        """アンソロジー生成処理を開始"""
        self.update_template_diagnostics()
        valid, issues, _warnings, _preflight_lines = self.collect_validation()
        self.update_summary()
        if not valid:
            self.show_error(issues[0] if issues else "設定を確認してください。")
            return

        if self.is_processing:
            self.show_error("既に処理が実行中です。")
            return

        if not self.confirm_output_overwrite_if_needed():
            return

        output_path = self.get_output_path()
        self.generation_args = {
            "input_dir": self.get_input_dir(),
            "template_path": self.get_template_path(),
            "output_path": output_path,
            "anthology_title": self.anthology_title_var.get().strip(),
            "layout": self.layout_label_to_code.get(self.layout_var.get(), "template"),
            "ordered_file_paths": self.get_ordered_file_paths(),
        }
        self.last_output_path = output_path

        self.recent_input_dirs = self.add_recent_path(self.recent_input_dirs, self.input_dir_var.get().strip())
        self.recent_templates = self.add_recent_path(self.recent_templates, self.template_path_var.get().strip())
        self.recent_output_dirs = self.add_recent_path(self.recent_output_dirs, self.output_dir_var.get().strip())
        self.input_dir_combo.config(values=self.recent_input_dirs)
        self.template_combo.config(values=self.recent_templates)
        self.output_dir_combo.config(values=self.recent_output_dirs)
        self.save_settings()

        self.is_processing = True
        self.generate_button.config(state=tk.DISABLED)
        self.completion_frame.grid_remove()
        self.status_line_var.set("生成を開始しています")
        self.progress_bar.start(12)

        self.last_log_text = ""
        self.status_text.config(state=tk.NORMAL)
        self.status_text.delete("1.0", tk.END)
        self.status_text.config(state=tk.DISABLED)

        thread = threading.Thread(target=self.run_generation_thread, daemon=True)
        thread.start()
        self.check_message_queue()

    def show_error(self, message):
        messagebox.showerror("エラー", message)

    def show_success(self, message):
        messagebox.showinfo("完了", message)

    def run_generation_thread(self):
        """別スレッドでアンソロジー生成を実行"""
        try:
            args = self.generation_args
            generator = AnthologyGenerator(
                input_dir=args["input_dir"],
                template_path=args["template_path"],
                output_path=args["output_path"],
                anthology_title=args["anthology_title"],
                layout=args["layout"],
                ordered_file_paths=args["ordered_file_paths"],
            )

            def callback(message):
                self.message_queue.put(("message", message))

            succeeded = generator.generate_with_callback(callback)
            if succeeded:
                self.message_queue.put(("success", "アンソロジーの生成が完了しました！"))
            else:
                self.message_queue.put(("error", "アンソロジーの生成に失敗しました。詳細ログを確認してください。"))

        except Exception as e:
            error_message = f"エラーが発生しました: {str(e)}"
            self.message_queue.put(("error", error_message))

    def check_message_queue(self):
        """キューを定期的にチェックし、GUIを更新する"""
        try:
            while True:
                message_type, message = self.message_queue.get_nowait()

                if message_type == "message":
                    self.update_status(message)
                elif message_type == "success":
                    self.update_status("\n" + message)
                    self.finish_generation(success=True, message=message)
                    return
                elif message_type == "error":
                    self.update_status("\n" + message)
                    self.finish_generation(success=False, message=message)
                    return

        except queue.Empty:
            pass

        self.root.after(100, self.check_message_queue)

    def finish_generation(self, success, message):
        self.progress_bar.stop()
        self.is_processing = False
        self.update_summary()
        if success:
            self.status_line_var.set("アンソロジーを生成しました")
            self.completion_frame.grid()
            if self.open_after_generate_var.get():
                self.open_output_file(show_error=False)
            self.show_success(message)
        else:
            self.status_line_var.set("生成に失敗しました")
            self.show_error(message)

    def open_output_file(self, show_error=True):
        output_path = self.last_output_path or self.get_output_path()
        try:
            if output_path and os.path.exists(output_path):
                os.startfile(output_path)
            elif show_error:
                self.show_error("出力ファイルが見つかりません。")
        except OSError as e:
            if show_error:
                self.show_error(f"Wordファイルを開けませんでした: {e}")

    def reveal_output_file(self):
        output_path = self.last_output_path or self.get_output_path()
        if not output_path:
            return
        try:
            if os.path.exists(output_path):
                subprocess.Popen(["explorer", "/select,", output_path])
            else:
                output_dir = os.path.dirname(output_path)
                if os.path.isdir(output_dir):
                    os.startfile(output_dir)
                else:
                    self.show_error("保存先フォルダが見つかりません。")
        except OSError as e:
            self.show_error(f"保存先を表示できませんでした: {e}")

    def copy_log(self):
        log_text = self.status_text.get("1.0", tk.END).strip()
        if not log_text:
            log_text = self.last_log_text.strip()
        self.root.clipboard_clear()
        self.root.clipboard_append(log_text)
        self.status_line_var.set("ログをコピーしました")

    def on_close(self):
        self.destroy_drag_preview()
        self.save_settings()
        self.root.destroy()


def create_root():
    if TkinterDnD:
        try:
            return TkinterDnD.Tk()
        except tk.TclError:
            pass
    return tk.Tk()


def main():
    """メイン関数"""
    root = create_root()
    AnthologyGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
