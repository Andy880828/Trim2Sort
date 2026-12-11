"""NGS(次世代定序)分析模組

NGS (Next Generation Sequencing) analysis module.
"""

from collections.abc import Callable, Sequence
import copy
from dataclasses import dataclass
from enum import StrEnum
import json
from pathlib import Path
import re
import shutil
import tempfile
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter
import natsort
import numpy as np
import pandas as pd
from PIL import Image

from src.utils.background import BackgroundTask, ProgressReporter, TaskCancelled
from src.utils.excel_utils import (
    STAT_DUPE,
    STAT_FILTERED,
    STAT_NO_HIT,
    Reference,
    highlight_row,
    load_reference,
)
from src.utils.i18n import N_, tr
from src.utils.logger_utils import get_logger
from src.utils.path_utils import find_latest_ref_file, get_icon_path, get_user_ref_path
from src.utils.sequence_utils import IUPAC_BASES, reverse_complement
from src.utils.subprocess_utils import WORKER_THREADS, describe_error, run_command
from src.utils.tools import (
    check_tools,
    find_tool,
    format_problems,
    get_window_title,
    tool_paths,
    write_versions_file,
)
from src.utils.ui_config import COLORS, FONTS, LAYOUT, TEXT
from src.utils.ui_helpers import add_header_links, ask_open_folder, show_error, show_warning
from src.utils.ui_state import (
    NGS_FOLDER_KEYS,
    NGS_SECTION,
    NGS_TEXT_KEYS,
    load_state,
    save_state,
)

logger = get_logger(__name__)

# NGS 流程需要的外部工具 (名稱對應 dependencies/tools.toml); 啟動前檢查與版本記錄都以此為準
NGS_TOOLS = ("cutadapt", "vsearch", "blastn")


def load_app_image() -> customtkinter.CTkImage:
    """載入應用程式圖示

    Load application icon.

    Returns:
        customtkinter.CTkImage: 應用程式圖示 / Application icon.
    """
    icon_path = get_icon_path()
    return customtkinter.CTkImage(light_image=Image.open(icon_path), size=(128, 72))


class NGSConfig:
    """NGS 分析設定

    NGS analysis configuration.
    """

    def __init__(self) -> None:
        """初始化 NGS 設定

        Initialize NGS configuration.
        """
        self.primer_mode: str = "MiFish-U"
        self.forward_primer: str = "GTCGGTAAAACTCGTGCCAGC"
        self.reverse_primer: str = "CAAACTGGGATTAGATACCCCACTATG"
        self.quality_threshold: int = 20
        self.length_threshold: int = 150
        self.ref_path: str = find_latest_ref_file()


def validate_config_values(
    forward_primer: str, reverse_primer: str, quality_text: str, length_text: str
) -> tuple[str, str, int, int]:
    """檢查設定視窗輸入的值, 回傳整理後的 (forward, reverse, 品質門檻, 長度門檻)

    Validate the values entered in the config window.

    Raises:
        ValueError: 有欄位無效, 訊息為可直接顯示給使用者的中文 / Invalid input.
    """
    primers = []
    for label, text in (("Forward primer", forward_primer), ("Reverse primer", reverse_primer)):
        primer = "".join(text.split()).upper()
        invalid = sorted(set(primer) - IUPAC_BASES)
        if not primer:
            raise ValueError(tr("{label} 不可空白。", label=label))
        if invalid:
            raise ValueError(
                tr(
                    "{label} 含有不是核苷酸代碼的字元: {chars}",
                    label=label,
                    chars=" ".join(invalid),
                )
            )
        primers.append(primer)

    numbers = []
    for label, text in ((N_("品質門檻"), quality_text), (N_("長度門檻"), length_text)):
        try:
            value = int(str(text).strip())
        except ValueError:
            raise ValueError(
                tr("{label} 必須是整數, 目前輸入的是: {entered!r}", label=tr(label), entered=text)
            ) from None
        if value < 0:
            raise ValueError(tr("{label} 不可為負數: {value}", label=tr(label), value=value))
        numbers.append(value)
    return primers[0], primers[1], numbers[0], numbers[1]


class ConfigWindow(customtkinter.CTkToplevel):
    """設定視窗

    Configuration window.
    """

    def __init__(self, parent: "NGSContentFrame", *args, **kwargs) -> None:
        """初始化設定視窗

        Initialize configuration window.

        Args:
            parent: 父視窗 / Parent window.
            *args: 位置參數 / Positional arguments.
            **kwargs: 關鍵字參數 / Keyword arguments.
        """
        super().__init__(parent, *args, **kwargs)
        self.parent = parent
        self.title(tr("NGS 設定"))
        self.geometry("480x480")
        self.configure(fg_color=COLORS.PRIMARY_BG)
        self.resizable(False, False)

        self._setup_ui()

    def _setup_ui(self) -> None:
        """設定使用者介面

        Setup user interface.
        """
        primer_label = customtkinter.CTkLabel(
            self,
            text=tr("Primer 組合:"),
            text_color=COLORS.TEXT_PRIMARY,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        primer_label.grid(row=0, column=0, padx=20, pady=(15, 3), sticky="w")

        self.primer_mode = tk.StringVar(value=self.parent.ngs_config.primer_mode)
        primer_combo = customtkinter.CTkComboBox(
            self,
            variable=self.primer_mode,
            values=["MiFish-U", "Manual"],
            width=370,
            height=LAYOUT.ENTRY_HEIGHT,
            border_width=LAYOUT.BORDER_WIDTH,
            corner_radius=LAYOUT.CORNER_RADIUS,
            fg_color=COLORS.SECONDARY_BG,
            text_color=COLORS.TEXT_PRIMARY,
            button_color=COLORS.HOVER_BG,
            button_hover_color=COLORS.BUTTON_HOVER,
            dropdown_fg_color=COLORS.SECONDARY_BG,
            dropdown_text_color=COLORS.TEXT_PRIMARY,
            dropdown_hover_color=COLORS.HOVER_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
            command=self.on_primer_mode_change,
        )
        primer_combo.grid(row=1, column=0, columnspan=2, padx=20, pady=(0, 5), sticky="w")

        forward_label = customtkinter.CTkLabel(
            self,
            text=tr("正向 Primer (Forward):"),
            text_color=COLORS.TEXT_PRIMARY,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        forward_label.grid(row=2, column=0, padx=20, pady=(8, 3), sticky="w")

        self.forward_primer = tk.StringVar(value=self.parent.ngs_config.forward_primer)
        self.forward_entry = customtkinter.CTkEntry(
            self,
            textvariable=self.forward_primer,
            text_color=COLORS.TEXT_PRIMARY,
            width=440,
            height=LAYOUT.ENTRY_HEIGHT,
            border_width=LAYOUT.BORDER_WIDTH,
            corner_radius=LAYOUT.CORNER_RADIUS,
            fg_color=COLORS.SECONDARY_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        self.forward_entry.grid(row=3, column=0, columnspan=2, padx=20, pady=(0, 5), sticky="w")

        reverse_label = customtkinter.CTkLabel(
            self,
            text=tr("反向 Primer (Reverse):"),
            text_color=COLORS.TEXT_PRIMARY,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        reverse_label.grid(row=4, column=0, padx=20, pady=(8, 3), sticky="w")

        self.reverse_primer = tk.StringVar(value=self.parent.ngs_config.reverse_primer)
        self.reverse_entry = customtkinter.CTkEntry(
            self,
            textvariable=self.reverse_primer,
            text_color=COLORS.TEXT_PRIMARY,
            width=440,
            height=LAYOUT.ENTRY_HEIGHT,
            border_width=LAYOUT.BORDER_WIDTH,
            corner_radius=LAYOUT.CORNER_RADIUS,
            fg_color=COLORS.SECONDARY_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        self.reverse_entry.grid(row=5, column=0, columnspan=2, padx=20, pady=(0, 5), sticky="w")

        quality_label = customtkinter.CTkLabel(
            self,
            text=tr("品質門檻:"),
            text_color=COLORS.TEXT_PRIMARY,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        quality_label.grid(row=6, column=0, padx=20, pady=(8, 3), sticky="w")

        self.quality_threshold = tk.StringVar(value=str(self.parent.ngs_config.quality_threshold))
        quality_entry = customtkinter.CTkEntry(
            self,
            textvariable=self.quality_threshold,
            text_color=COLORS.TEXT_PRIMARY,
            width=440,
            height=LAYOUT.ENTRY_HEIGHT,
            border_width=LAYOUT.BORDER_WIDTH,
            corner_radius=LAYOUT.CORNER_RADIUS,
            fg_color=COLORS.SECONDARY_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        quality_entry.grid(row=7, column=0, columnspan=2, padx=20, pady=(0, 5), sticky="w")

        length_label = customtkinter.CTkLabel(
            self,
            text=tr("長度門檻:"),
            text_color=COLORS.TEXT_PRIMARY,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        length_label.grid(row=8, column=0, padx=20, pady=(8, 3), sticky="w")

        self.length_threshold = tk.StringVar(value=str(self.parent.ngs_config.length_threshold))
        length_entry = customtkinter.CTkEntry(
            self,
            textvariable=self.length_threshold,
            text_color=COLORS.TEXT_PRIMARY,
            width=440,
            height=LAYOUT.ENTRY_HEIGHT,
            border_width=LAYOUT.BORDER_WIDTH,
            corner_radius=LAYOUT.CORNER_RADIUS,
            fg_color=COLORS.SECONDARY_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        length_entry.grid(row=9, column=0, columnspan=2, padx=20, pady=(0, 5), sticky="w")

        ref_label = customtkinter.CTkLabel(
            self,
            text=tr("中文名對照表 (自動偵測):"),
            text_color=COLORS.TEXT_PRIMARY,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        ref_label.grid(row=10, column=0, padx=20, pady=(8, 3), sticky="w")

        self.ref_path = tk.StringVar(value=self.parent.ngs_config.ref_path)
        self.ref_entry = customtkinter.CTkEntry(
            self,
            textvariable=self.ref_path,
            text_color=COLORS.TEXT_PRIMARY,
            width=350,
            height=LAYOUT.ENTRY_HEIGHT,
            border_width=LAYOUT.BORDER_WIDTH,
            corner_radius=LAYOUT.CORNER_RADIUS,
            fg_color=COLORS.SECONDARY_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        self.ref_entry.grid(row=11, column=0, padx=20, pady=(0, 5), sticky="w")

        ref_button = customtkinter.CTkButton(
            self,
            width=70,
            height=LAYOUT.BUTTON_HEIGHT,
            border_width=0,
            corner_radius=LAYOUT.CORNER_RADIUS,
            text=tr(TEXT.SELECT),
            fg_color=COLORS.SECONDARY_BG,
            text_color=COLORS.TEXT_PRIMARY,
            hover_color=COLORS.HOVER_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_NORMAL, FONTS.STYLE_BOLD),
            command=self.browse_ref,
        )
        ref_button.grid(row=11, column=1, padx=(0, 20), pady=(0, 5), sticky="w")

        button_frame = customtkinter.CTkFrame(self, fg_color="transparent")
        button_frame.grid(row=12, column=0, columnspan=2, padx=20, pady=(15, 15), sticky="ew")

        ok_button = customtkinter.CTkButton(
            button_frame,
            width=220,
            height=30,
            border_width=0,
            corner_radius=LAYOUT.CORNER_RADIUS,
            text=tr(TEXT.OK),
            fg_color=COLORS.SECONDARY_BG,
            text_color=COLORS.TEXT_PRIMARY,
            hover_color=COLORS.HOVER_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
            command=self.on_ok,
        )
        ok_button.pack(side="left", padx=(0, 10), expand=True, fill="x")

        cancel_button = customtkinter.CTkButton(
            button_frame,
            width=220,
            height=30,
            border_width=0,
            corner_radius=LAYOUT.CORNER_RADIUS,
            text=tr(TEXT.CANCEL),
            fg_color=COLORS.SECONDARY_BG,
            text_color=COLORS.TEXT_PRIMARY,
            hover_color=COLORS.HOVER_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
            command=self.on_cancel,
        )
        cancel_button.pack(side="left", expand=True, fill="x")

        self.on_primer_mode_change(self.primer_mode.get())

    def on_primer_mode_change(self, choice: str) -> None:
        """當 Primer 模式改變時調整欄位狀態

        Adjust field states when primer mode changes.

        Args:
            choice (str): 選擇的模式 / Selected mode.
        """
        match choice:
            case "MiFish-U":
                self.forward_primer.set("GTCGGTAAAACTCGTGCCAGC")
                self.reverse_primer.set("CAAACTGGGATTAGATACCCCACTATG")
                self.forward_entry.configure(state="disabled")
                self.reverse_entry.configure(state="disabled")
            case "Manual":
                self.forward_entry.configure(state="normal")
                self.reverse_entry.configure(state="normal")

    def browse_ref(self) -> None:
        """瀏覽選擇 Ref 檔案

        Browse to select ref file.
        """
        filename = filedialog.askopenfilename(
            title=tr("選擇中文名對照表"),
            filetypes=[(tr("Excel 檔案"), "*.xlsx"), (tr("所有檔案"), "*.*")],
        )
        if filename:
            self.ref_path.set(filename)

    def on_ok(self) -> None:
        """儲存配置並關閉視窗

        Save configuration and close window.
        """
        try:
            forward, reverse, quality, length = validate_config_values(
                self.forward_primer.get(),
                self.reverse_primer.get(),
                self.quality_threshold.get(),
                self.length_threshold.get(),
            )
        except ValueError as e:
            # 原本輸入無效時會悄悄改回預設值並關閉視窗, 使用者以為自己的設定生效了
            show_error(tr("設定有誤"), str(e), parent=self)
            return

        self.parent.ngs_config.primer_mode = self.primer_mode.get()
        self.parent.ngs_config.forward_primer = forward
        self.parent.ngs_config.reverse_primer = reverse
        self.parent.ngs_config.quality_threshold = quality
        self.parent.ngs_config.length_threshold = length
        self.parent.ngs_config.ref_path = self.ref_path.get()
        self.destroy()

    def on_cancel(self) -> None:
        """取消並關閉視窗

        Cancel and close window.
        """
        self.destroy()


class NGS(customtkinter.CTkToplevel):
    """NGS 分析主視窗

    NGS analysis main window.
    """

    def __init__(self, *args, **kwargs) -> None:
        """初始化 NGS 分析視窗

        Initialize NGS analysis window.

        Args:
            *args: 位置參數 / Positional arguments.
            **kwargs: 關鍵字參數 / Keyword arguments.
        """
        super().__init__(*args, **kwargs)
        self.title(get_window_title("NGS Analysis - Trim2Sort"))
        self.geometry("500x700")
        self.configure(fg_color=COLORS.PRIMARY_BG)
        self.resizable(False, False)
        self.grid_rowconfigure(0, weight=0)
        self.grid_columnconfigure(0, weight=1)

        # 不可命名為 frame: 那是 tkinter 視窗本身的方法, 會被蓋掉
        self.header_frame = NGSHeaderFrame(master=self)
        self.header_frame.configure(fg_color=COLORS.PRIMARY_BG)
        self.header_frame.grid(row=1, column=0, padx=10, pady=(0, 15))

        self.content_frame = NGSContentFrame(master=self)
        self.content_frame.configure(fg_color=COLORS.PRIMARY_BG, height=520)
        self.content_frame.grid(row=2, column=0, padx=20, pady=0, sticky="nsew")


class NGSHeaderFrame(customtkinter.CTkFrame):
    """NGS 標題框架

    NGS header frame.
    """

    def __init__(self, master: tk.Misc, **kwargs) -> None:
        """初始化標題框架

        Initialize header frame.

        Args:
            master: 父視窗 / Parent window.
            **kwargs: 關鍵字參數 / Keyword arguments.
        """
        super().__init__(master, **kwargs)

        my_image = load_app_image()

        logo = customtkinter.CTkLabel(self, image=my_image, text="")
        logo.grid(row=0, column=2, padx=10)

        add_header_links(self)


class NGSContentFrame(customtkinter.CTkFrame):
    """NGS 內容框架

    NGS content frame.
    """

    def __init__(self, master: tk.Misc, **kwargs) -> None:
        """初始化內容框架

        Initialize content frame.

        Args:
            master: 父視窗 / Parent window.
            **kwargs: 關鍵字參數 / Keyword arguments.
        """
        super().__init__(master, **kwargs)

        self.cutadapt_path = tk.StringVar()
        self.vsearch_path = tk.StringVar()
        self.blastn_path = tk.StringVar()
        self.database_path = tk.StringVar()
        self.database_selector = tk.StringVar()
        self.samples_path = tk.StringVar()
        self.outputs_path = tk.StringVar()

        # 不可命名為 config: 那是 tkinter 元件本身的方法 (configure 的別名), 會被蓋掉
        self.ngs_config = NGSConfig()
        self.task: BackgroundTask[AnalysisReport] | None = None

        self._setup_ui()
        self._auto_detect_tools()
        self._restore_state()

    def _restore_state(self) -> None:
        """把上次選的資料庫、樣本與輸出資料夾填回去 (已不存在的資料夾不會填)"""
        state = load_state(NGS_SECTION, NGS_FOLDER_KEYS, NGS_TEXT_KEYS)
        if "database_path" in state:
            self.database_path.set(state["database_path"])
            self._fill_database_choices()
            saved_name = state.get("database_selector", "")
            if saved_name and saved_name in self.database_selector_combo.cget("values"):
                self.database_selector.set(saved_name)
        if "samples_path" in state:
            self.samples_path.set(state["samples_path"])
            self._show_samples_feedback()
        if "outputs_path" in state:
            self.outputs_path.set(state["outputs_path"])
        self._check_fields()

    def _save_state(self) -> None:
        """記下目前選的資料庫、樣本與輸出資料夾, 下次開視窗時填回去"""
        save_state(
            NGS_SECTION,
            {
                "database_path": self.database_path.get(),
                "database_selector": self.database_selector.get(),
                "samples_path": self.samples_path.get(),
                "outputs_path": self.outputs_path.get(),
            },
        )

    def _auto_detect_tools(self) -> None:
        """自動偵測工具路徑

        Auto-detect tool paths.
        """
        # 找不到的工具欄位保持空白 (分析按鈕因此停用); 原因由啟動時的工具檢查對話框說明
        fields = {
            "cutadapt": self.cutadapt_path,
            "vsearch": self.vsearch_path,
            "blastn": self.blastn_path,
        }
        for tool_name, field in fields.items():
            found = find_tool(tool_name)
            if found is not None:
                field.set(str(found))
        self._check_fields()

    def _setup_ui(self) -> None:
        """設定使用者介面

        Setup user interface.
        """
        cutadapt_info = tk.StringVar(value=tr("步驟 1: Cutadapt (自動偵測, 來自 Python 環境)"))
        vsearch_info = tk.StringVar(value=tr("步驟 2: Vsearch (自動偵測, 第一次執行時自動下載)"))
        blastn_info = tk.StringVar(value=tr("步驟 3: Blastn (自動偵測)"))
        database_info = tk.StringVar(value=tr("步驟 4: 選擇資料庫所在的資料夾"))
        samples_info = tk.StringVar(value=tr("步驟 5: 選擇樣本所在的資料夾"))
        outputs_info = tk.StringVar(value=tr("步驟 6: 選擇輸出結果的資料夾"))
        self.instruction = tk.StringVar(value=tr(TEXT.DEFAULT_INSTRUCTION))

        row = 0
        entries = [
            (cutadapt_info, self.cutadapt_path, self.browse_cutadapt),
            (vsearch_info, self.vsearch_path, self.browse_vsearch),
            (blastn_info, self.blastn_path, self.browse_blastn),
        ]

        for info_var, path_var, command in entries:
            info_label = customtkinter.CTkLabel(
                self,
                textvariable=info_var,
                text_color=COLORS.TEXT_PRIMARY,
                font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
            )
            info_label.grid(row=row, column=0, padx=0, sticky="w")

            entry = customtkinter.CTkEntry(
                self,
                textvariable=path_var,
                text_color=COLORS.TEXT_PRIMARY,
                width=370,
                height=LAYOUT.ENTRY_HEIGHT,
                border_width=LAYOUT.BORDER_WIDTH,
                corner_radius=LAYOUT.CORNER_RADIUS,
                fg_color=COLORS.SECONDARY_BG,
                font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
            )
            entry.grid(row=row + 1, column=0, padx=0, pady=(0, 10), sticky="w")

            button = customtkinter.CTkButton(
                self,
                width=80,
                height=LAYOUT.BUTTON_HEIGHT,
                border_width=0,
                corner_radius=LAYOUT.CORNER_RADIUS,
                text=tr(TEXT.SELECT),
                fg_color=COLORS.SECONDARY_BG,
                text_color=COLORS.TEXT_PRIMARY,
                hover_color=COLORS.HOVER_BG,
                font=(FONTS.FAMILY, FONTS.SIZE_NORMAL, FONTS.STYLE_BOLD),
                command=command,
            )
            button.grid(row=row + 1, column=1, padx=(10, 0), pady=(0, 10), sticky="w")

            row += 2

        database_info_label = customtkinter.CTkLabel(
            self,
            textvariable=database_info,
            text_color=COLORS.TEXT_PRIMARY,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        database_info_label.grid(row=row, column=0, padx=0, sticky="w")

        database_entry = customtkinter.CTkEntry(
            self,
            textvariable=self.database_path,
            text_color=COLORS.TEXT_PRIMARY,
            width=370,
            height=LAYOUT.ENTRY_HEIGHT,
            border_width=LAYOUT.BORDER_WIDTH,
            corner_radius=LAYOUT.CORNER_RADIUS,
            fg_color=COLORS.SECONDARY_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        database_entry.grid(row=row + 1, column=0, padx=0, pady=(0, 10), sticky="w")

        database_button = customtkinter.CTkButton(
            self,
            width=80,
            height=LAYOUT.BUTTON_HEIGHT,
            border_width=0,
            corner_radius=LAYOUT.CORNER_RADIUS,
            text=tr(TEXT.SELECT),
            fg_color=COLORS.SECONDARY_BG,
            text_color=COLORS.TEXT_PRIMARY,
            hover_color=COLORS.HOVER_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_NORMAL, FONTS.STYLE_BOLD),
            command=self.browse_database,
        )
        database_button.grid(row=row + 1, column=1, padx=(10, 0), pady=(0, 10), sticky="w")

        row += 2

        database_selector_info = tk.StringVar(value=tr("選擇資料庫 (.nal / .ndb)"))
        database_selector_info_label = customtkinter.CTkLabel(
            self,
            textvariable=database_selector_info,
            text_color=COLORS.TEXT_PRIMARY,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        database_selector_info_label.grid(row=row, column=0, padx=0, sticky="w")

        self.database_selector_combo = customtkinter.CTkComboBox(
            self,
            variable=self.database_selector,
            values=[],
            width=370,
            height=LAYOUT.ENTRY_HEIGHT,
            border_width=LAYOUT.BORDER_WIDTH,
            corner_radius=LAYOUT.CORNER_RADIUS,
            fg_color=COLORS.SECONDARY_BG,
            text_color=COLORS.TEXT_PRIMARY,
            button_color=COLORS.HOVER_BG,
            button_hover_color=COLORS.BUTTON_HOVER,
            dropdown_fg_color=COLORS.SECONDARY_BG,
            dropdown_text_color=COLORS.TEXT_PRIMARY,
            dropdown_hover_color=COLORS.HOVER_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
            command=lambda _choice: self._save_state(),
        )
        self.database_selector_combo.grid(row=row + 1, column=0, padx=0, pady=(0, 10), sticky="w")

        row += 2

        folder_entries = [
            (samples_info, self.samples_path, self.browse_samples),
            (outputs_info, self.outputs_path, self.browse_outputs),
        ]

        for info_var, path_var, command in folder_entries:
            info_label = customtkinter.CTkLabel(
                self,
                textvariable=info_var,
                text_color=COLORS.TEXT_PRIMARY,
                font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
            )
            info_label.grid(row=row, column=0, padx=0, sticky="w")

            entry = customtkinter.CTkEntry(
                self,
                textvariable=path_var,
                text_color=COLORS.TEXT_PRIMARY,
                width=370,
                height=LAYOUT.ENTRY_HEIGHT,
                border_width=LAYOUT.BORDER_WIDTH,
                corner_radius=LAYOUT.CORNER_RADIUS,
                fg_color=COLORS.SECONDARY_BG,
                font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
            )
            entry.grid(row=row + 1, column=0, padx=0, pady=(0, 10), sticky="w")

            button = customtkinter.CTkButton(
                self,
                width=80,
                height=LAYOUT.BUTTON_HEIGHT,
                border_width=0,
                corner_radius=LAYOUT.CORNER_RADIUS,
                text=tr(TEXT.SELECT),
                fg_color=COLORS.SECONDARY_BG,
                text_color=COLORS.TEXT_PRIMARY,
                hover_color=COLORS.HOVER_BG,
                font=(FONTS.FAMILY, FONTS.SIZE_NORMAL, FONTS.STYLE_BOLD),
                command=command,
            )
            button.grid(row=row + 1, column=1, padx=(10, 0), pady=(0, 10), sticky="w")

            row += 2

        instruction_label = customtkinter.CTkLabel(
            self,
            textvariable=self.instruction,
            text_color=COLORS.TEXT_PRIMARY,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
            wraplength=LAYOUT.INSTRUCTION_WRAP_PX,
        )
        instruction_label.grid(row=row, column=0, columnspan=2, padx=0, pady=(10, 0), sticky="ew")

        self.progress_bar = customtkinter.CTkProgressBar(
            self,
            height=LAYOUT.PROGRESS_BAR_HEIGHT,
            fg_color=COLORS.SECONDARY_BG,
            progress_color=COLORS.ACCENT,
        )
        self.progress_bar.set(0)
        self.progress_bar.grid(
            row=row + 1, column=0, columnspan=2, padx=0, pady=(6, 10), sticky="ew"
        )

        row += 2

        self.grid_columnconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=1)

        config_button = customtkinter.CTkButton(
            self,
            height=LAYOUT.BUTTON_HEIGHT,
            border_width=0,
            corner_radius=LAYOUT.CORNER_RADIUS,
            text=tr(TEXT.CONFIG),
            fg_color=COLORS.SECONDARY_BG,
            text_color=COLORS.TEXT_PRIMARY,
            hover_color=COLORS.HOVER_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_NORMAL, FONTS.STYLE_BOLD),
            command=self.open_config,
        )
        config_button.grid(row=row, column=0, padx=(0, 5), sticky="ew")

        self.analyse_button = customtkinter.CTkButton(
            self,
            height=LAYOUT.BUTTON_HEIGHT,
            border_width=0,
            corner_radius=LAYOUT.CORNER_RADIUS,
            text=tr(TEXT.ANALYSE),
            fg_color=COLORS.ACCENT,
            text_color=COLORS.PRIMARY_BG,
            hover_color=COLORS.ACCENT_HOVER,
            font=(FONTS.FAMILY, FONTS.SIZE_NORMAL, FONTS.STYLE_BOLD),
            command=self.analyse,
            state="disabled",
        )
        self.analyse_button.grid(row=row, column=1, padx=(5, 0), sticky="ew")

        self._setup_field_validation()

    def _setup_field_validation(self) -> None:
        """設定欄位驗證

        Setup field validation.
        """
        self.cutadapt_path.trace_add("write", lambda *_args: self._check_fields())
        self.vsearch_path.trace_add("write", lambda *_args: self._check_fields())
        self.blastn_path.trace_add("write", lambda *_args: self._check_fields())
        self.database_path.trace_add("write", lambda *_args: self._check_fields())
        self.database_selector.trace_add("write", lambda *_args: self._check_fields())
        self.samples_path.trace_add("write", lambda *_args: self._check_fields())
        self.outputs_path.trace_add("write", lambda *_args: self._check_fields())
        self._check_fields()

    def _check_fields(self) -> None:
        """檢查所有必要欄位是否已填寫

        Check if all required fields are filled.
        """
        if self.task is not None and self.task.running:
            return  # 分析進行中按鈕是 CANCEL, 不可被欄位變動停用

        all_filled = (
            bool(self.cutadapt_path.get())
            and bool(self.vsearch_path.get())
            and bool(self.blastn_path.get())
            and bool(self.database_path.get())
            and bool(self.database_selector.get())
            and bool(self.samples_path.get())
            and bool(self.outputs_path.get())
        )

        if all_filled:
            self.analyse_button.configure(state="normal")
        else:
            self.analyse_button.configure(state="disabled")

    def open_config(self) -> None:
        """開啟配置視窗

        Open configuration window.
        """
        config_window = ConfigWindow(self)
        config_window.focus()

    def browse_cutadapt(self) -> None:
        """瀏覽選擇 Cutadapt 執行檔

        Browse to select Cutadapt executable.
        """
        filename = filedialog.askopenfilenames()
        if filename:
            self.cutadapt_path.set(filename[0] if isinstance(filename, tuple) else filename)
        self._check_fields()

    def browse_vsearch(self) -> None:
        """瀏覽選擇 Vsearch 執行檔

        Browse to select Vsearch executable.
        """
        filename = filedialog.askopenfilenames()
        if filename:
            self.vsearch_path.set(filename[0] if isinstance(filename, tuple) else filename)
        self._check_fields()

    def browse_blastn(self) -> None:
        """瀏覽選擇 Blastn 執行檔

        Browse to select Blastn executable.
        """
        filename = filedialog.askopenfilenames()
        if filename:
            self.blastn_path.set(filename[0] if isinstance(filename, tuple) else filename)
        self._check_fields()

    def browse_database(self) -> None:
        """瀏覽選擇資料庫資料夾

        Browse to select database folder.
        """
        foldername = filedialog.askdirectory()
        if not foldername:
            return

        self.database_path.set(foldername)

        db_path = Path(foldername)
        taxdb_btd_path = db_path / "taxdb.btd"
        taxdb_bti_path = db_path / "taxdb.bti"

        if not taxdb_btd_path.exists() or not taxdb_bti_path.exists():
            show_warning(
                tr("找不到物種名稱資料"),
                tr("資料庫資料夾內找不到 taxdb.btd 與 taxdb.bti, 結果中的學名會顯示為 N/A。"),
            )

        self._fill_database_choices()
        self._save_state()

    def _fill_database_choices(self) -> None:
        """掃描資料庫資料夾, 把找到的資料庫填進下拉選單並選第一個 (選資料夾與還原上次選擇共用)"""
        db_path = Path(self.database_path.get())
        database_files = []
        for file_path in db_path.iterdir():
            if file_path.is_file():
                if file_path.suffix == ".nal":
                    database_files.append(f"(Combined) {file_path.stem}")
                elif file_path.suffix == ".ndb":
                    # 過濾掉附屬檔案 (如 .00.ndb, .01.ndb 等)
                    # 只保留純正的 .ndb 檔案 (不以 .XX.ndb 結尾)
                    file_name = file_path.name
                    if not re.search(r"\.\d{2}\.ndb$", file_name):
                        database_files.append(file_path.stem)

        if database_files:
            self.database_selector_combo.configure(values=database_files)
            self.database_selector.set(database_files[0])
        else:
            self.database_selector_combo.configure(values=[])
            self.database_selector.set("")
        self._check_fields()

    def browse_samples(self) -> None:
        """瀏覽選擇樣本資料夾

        Browse to select samples folder.
        """
        foldername = filedialog.askdirectory()
        if foldername:
            self.samples_path.set(foldername)
            self._show_samples_feedback()
            self._save_state()
        self._check_fields()

    def _show_samples_feedback(self) -> None:
        """選完樣本資料夾就在提示文字顯示找到幾個樣本, 或配對有什麼問題

        不跳對話框: 使用者可能還沒選完其他欄位; 完整的問題清單在按「開始分析」時才顯示。
        """
        samples_dir = Path(self.samples_path.get())
        try:
            samples = pair_samples(list_sequence_files(samples_dir))
        except SamplePairingError as e:
            # 提示文字只有一行: 顯示第一個有問題的檔案與原因, 其餘的在按下分析時的對話框完整列出
            more = (
                tr(", 另有 {extra} 個問題", extra=len(e.problems) - 1)
                if len(e.problems) > 1
                else ""
            )
            self.instruction.set(
                tr(
                    "{problem}{more} (按「{analyse}」可看完整清單)",
                    problem=e.problems[0],
                    more=more,
                    analyse=tr(TEXT.ANALYSE),
                )
            )
        except OSError as e:
            logger.error(tr("無法讀取樣本資料夾 {path}: {error}", path=samples_dir, error=e))
            self.instruction.set(tr("無法讀取樣本資料夾: {error}", error=e))
        else:
            self.instruction.set(tr("找到 {count} 個樣本", count=len(samples)))

    def browse_outputs(self) -> None:
        """瀏覽選擇輸出資料夾

        Browse to select outputs folder.
        """
        foldername = filedialog.askdirectory()
        if foldername:
            self.outputs_path.set(foldername)
            self._save_state()
        self._check_fields()

    def analyse(self) -> None:
        """開始 NGS 分析; 分析進行中再按一次則要求取消

        Start the NGS analysis; pressing again while it runs requests cancellation.

        所有會擋下分析的檢查 (樣本配對、工具、資料庫、輸出資料夾) 都在這裡先做完,
        通過後才把耗時的流程交給背景執行緒。
        """
        if self.task is not None and self.task.running:
            self.task.cancel()
            self.analyse_button.configure(state="disabled")
            self.instruction.set(tr("取消中: 目前這個步驟結束後就會停止"))
            return
        if BackgroundTask.any_running():
            # 例如上一個分析視窗在分析途中被關掉: 它正在執行的外部指令還沒結束,
            # 這時再開始會兩邊同時讀寫輸出資料夾
            show_warning(tr("上一個分析還在收尾"), tr("上一個分析正在停止中, 請稍候幾秒再開始。"))
            return

        samples_dir = Path(self.samples_path.get())
        outputs_dir = Path(self.outputs_path.get())
        if not samples_dir.is_dir() or not outputs_dir.is_dir():
            logger.error(tr("樣本或輸出資料夾不存在"))
            show_error(tr("資料夾不存在"), tr("樣本或輸出資料夾不存在, 請重新選擇。"))
            return

        try:
            samples = pair_samples(list_sequence_files(samples_dir))
        except SamplePairingError as e:
            logger.error(tr("樣本檔案無法配對: {error}", error=e))
            show_error(tr("樣本檔案無法配對"), str(e))
            return

        tool_statuses = check_tools(
            NGS_TOOLS,
            explicit={
                "cutadapt": self.cutadapt_path.get(),
                "vsearch": self.vsearch_path.get(),
                "blastn": self.blastn_path.get(),
            },
        )
        problems = format_problems(tool_statuses)
        if problems:
            show_error(tr("工具檢查失敗"), problems)
            return

        database_dir = Path(self.database_path.get())
        database_name = get_database_name(self.database_selector.get())
        if not any((database_dir / f"{database_name}{ext}").is_file() for ext in (".nal", ".ndb")):
            message = tr(
                "在資料庫資料夾中找不到 {name}:\n{directory}\n請重新選擇資料庫。",
                name=database_name,
                directory=database_dir,
            )
            logger.error(message)
            show_error(tr("找不到資料庫"), message)
            return

        # 檢查都通過了才記住這次的選擇: 沒過的組合 (例如樣本配不起來) 不值得下次填回去
        self._save_state()

        # 清空輸出資料夾放在所有檢查之後: 前面任何一項沒過, 都不應該先刪掉上一次的結果
        try:
            folders = prepare_output_folders(outputs_dir)
        except OutputFolderError as e:
            logger.error(str(e))
            show_error(tr("無法清空輸出資料夾"), str(e))
            return

        # 複製一份設定: 分析在背景執行期間, 使用者仍可能打開「設定」視窗修改
        config = copy.copy(self.ngs_config)
        write_versions_file(
            outputs_dir / "versions.txt",
            tool_statuses,
            parameters={
                tr("樣本數"): len(samples),
                "Forward primer": config.forward_primer,
                "Reverse primer": config.reverse_primer,
                tr("品質截尾門檻"): config.quality_threshold,
                tr("最短長度"): config.length_threshold,
                tr("Identity 門檻 (%)"): IDENTITY_THRESHOLD,
                tr("資料庫"): f"{database_name} ({database_dir})",
                tr("中文名對照表 (ref)"): config.ref_path or tr("未設定"),
            },
        )

        tools = tool_paths(tool_statuses)
        processor = NGSProcessor(
            cutadapt_path=str(tools["cutadapt"]),
            vsearch_path=str(tools["vsearch"]),
            blastn_path=str(tools["blastn"]),
            database_path=str(database_dir),
            database_selector=self.database_selector.get(),
            config=config,
            folders=folders,
        )
        self.task = BackgroundTask(
            self,
            work=lambda report, cancel: processor.run_analysis(samples, report, cancel),
            on_progress=self._on_progress,
            on_done=self._on_analysis_done,
            on_error=self._on_analysis_error,
            on_cancelled=self._on_analysis_cancelled,
        )
        self.analyse_button.configure(text=tr(TEXT.CANCEL))
        self.progress_bar.set(0)
        self.instruction.set(tr("開始分析 {count} 個樣本", count=len(samples)))
        self.task.start()

    def _on_progress(self, text: str, fraction: float | None) -> None:
        """更新提示文字與進度條; fraction 為 None (這一步無法估計) 時進度條維持原值"""
        self.instruction.set(text)
        if fraction is not None:
            self.progress_bar.set(min(max(fraction, 0.0), 1.0))

    def _reset_after_analysis(self, text: str, succeeded: bool = False) -> None:
        """分析結束 (不論成功、失敗或取消) 後把按鈕、提示文字與進度條復原

        成功時進度條填滿, 其他情況歸零。
        """
        self.analyse_button.configure(text=tr(TEXT.ANALYSE), state="normal")
        self.progress_bar.set(1 if succeeded else 0)
        self.instruction.set(text)

    def _on_analysis_done(self, report: "AnalysisReport") -> None:
        """分析流程跑完: 依每個樣本的結果顯示總結

        有任何樣本失敗、沒有結果, 或有全域警告時用警告對話框, 不可一律顯示成功。
        """
        has_result = any(o.status is SampleStatus.OK for o in report.outcomes)
        self._reset_after_analysis(tr("分析結束"), succeeded=has_result)
        summary = report.summary()
        logger.info(tr("分析結束:\n{summary}", summary=summary))
        if report.all_ok:
            messagebox.showinfo(tr("分析完成"), summary)
        else:
            show_warning(tr("分析結束, 但有需要注意的項目"), summary)
        if has_result:
            ask_open_folder(report.result_dir)

    def _on_analysis_error(self, error: BaseException) -> None:
        """分析流程本身出錯 (不是單一樣本的問題)"""
        self._reset_after_analysis(tr("分析失敗"))
        logger.error(tr("分析過程發生錯誤: {error}", error=error))
        show_error(
            tr("分析失敗"),
            tr("分析過程發生錯誤, 詳細內容請看 logs/trim2sort.log\n\n{error}", error=error),
        )

    def _on_analysis_cancelled(self) -> None:
        """使用者取消分析"""
        self._reset_after_analysis(tr("分析已取消"))
        logger.warning(tr("分析已由使用者取消"))
        show_warning(tr("分析已取消"), tr("分析已取消。輸出資料夾內是未完成的中間檔, 請勿使用。"))


# 合併門檻沿用原流程 usearch 12 的 fastq_mergepairs 預設值 (vsearch 自己的預設較寬鬆),
# 讓換成 vsearch 前後的結果可以直接比較; 2026-12 以 3 個樣本比對, 物種清單完全相同。
VSEARCH_MERGE_OPTIONS = (
    "--fastq_maxdiffs",
    "5",  # usearch 預設 5, vsearch 預設 10
    "--fastq_maxdiffpct",
    "10",  # usearch 預設重疊區相似度 90%, vsearch 預設不限
    "--fastq_minovlen",
    "16",  # usearch 預設 16, vsearch 預設 10
    "--fastq_allowmergestagger",  # usearch 預設會合併交錯的配對, vsearch 預設丟棄
)
# 刻意不加 --fastq_truncqual 2 / --fastq_minlen 64 來對應 usearch 的 fastq_trunctail 2:
# usearch 只截掉「尾端連續」的低品質鹼基, vsearch 的 truncqual 是在「第一個」低品質鹼基就截斷,
# read 中段只要有一個 Q2 就會被截到不足 64 而丟棄 (實測 3CH 樣本因此少合併 6.5% 的 read;
# 拿掉後兩者合併數完全相同)。太短的 read 本來就湊不出 16 bp 重疊, 不需要另外過濾。
# 沿用 usearch -unoise3 的預設值
UNOISE_MINSIZE = "8"
UNOISE_ALPHA = "2.0"
# 沿用 usearch -otutab 的預設相似度門檻
OTUTAB_IDENTITY = "0.97"


# 流程各步驟的輸出資料夾, 依執行順序 (唯一決定點)
OUTPUT_FOLDERS = (
    "A_primer_trimming",
    "B_merged",
    "C_quality",
    "D_length",
    "E_uniques",
    "F_OTUs",
    "G_OTUtable",
    "H_blasts",
    "I_sorted_blasts",
)

# 可當作樣本輸入的副檔名; 只有修剪 (cutadapt) 會讀原始檔, 它能直接讀 .gz
SEQUENCE_SUFFIXES = (".fastq", ".fq", ".fastq.gz", ".fq.gz")

# Identity 低於此值的比對標記為 *FILTERED*
IDENTITY_THRESHOLD = 97

BLAST_COLUMNS = ["OTU", "Identity", "Coverage", "Scientific_name", "Accession_number"]
RESULT_COLUMNS = [
    "OTU",
    "Identity",
    "Coverage",
    "Scientific_name",
    "Stat",
    "Reads",
    "Ratio",
    "Accession_number",
]

# 檔名中標示 R1 / R2 的寫法: 前後不是英數字的 R1 / R2 (例: _R1.fastq, .R1.clean.fastq)
_MATE_TOKEN = re.compile(r"(?<![A-Za-z0-9])R([12])(?![A-Za-z0-9])")
# 另一種常見寫法: 檔名結尾的 _1 / _2 (例: sample_1.fastq)
_MATE_SUFFIX = re.compile(r"(?<=[._-])([12])$")


class SamplePairingError(ValueError):
    """樣本檔案無法配成 R1 / R2, 訊息為可直接顯示給使用者的中文

    problems 是逐項的原因 (每個有問題的檔案一項), 供介面在空間有限的地方只顯示第一項。
    """

    def __init__(self, message: str, problems: Sequence[str] = ()) -> None:
        super().__init__(message)
        self.problems = tuple(problems) or (message,)


class OutputFolderError(OSError):
    """輸出資料夾無法清空, 訊息為可直接顯示給使用者的中文"""


class EmptyResultError(Exception):
    """某個步驟之後沒有剩下任何序列 (不是程式錯誤, 是這個樣本沒有資料可往下做)"""


@dataclass(frozen=True)
class Sample:
    """一個樣本的配對輸入檔"""

    name: str
    r1: Path
    r2: Path


class SampleStatus(StrEnum):
    """樣本的分析結果, 分類依據是「使用者接下來該做什麼」"""

    OK = N_("完成")  # 不用做任何事
    EMPTY = N_("沒有結果")  # 流程沒出錯, 但這個樣本沒有資料: 檢查樣本或引子設定
    FAILED = N_("失敗")  # 流程出錯: 看 log


@dataclass(frozen=True)
class SampleOutcome:
    """單一樣本的結果與原因"""

    sample: str
    status: SampleStatus
    detail: str = ""


@dataclass(frozen=True)
class AnalysisReport:
    """整次分析的結果"""

    outcomes: tuple[SampleOutcome, ...]
    warnings: tuple[str, ...]  # 不屬於單一樣本的注意事項 (例如沒有產生中文名版本)
    result_dir: Path
    # 單純的提醒 (例如對照表該更新了): 會顯示在總結裡, 但不把「全部完成」變成警告
    notes: tuple[str, ...] = ()

    @property
    def all_ok(self) -> bool:
        """是否每個樣本都完成且沒有任何注意事項"""
        return not self.warnings and all(o.status is SampleStatus.OK for o in self.outcomes)

    def summary(self) -> str:
        """給使用者看的中文總結"""
        counts = dict.fromkeys(SampleStatus, 0)
        for outcome in self.outcomes:
            counts[outcome.status] += 1
        breakdown = ", ".join(f"{tr(status.value)} {count}" for status, count in counts.items())
        lines = [
            tr("共 {total} 個樣本: {breakdown}", total=len(self.outcomes), breakdown=breakdown)
        ]
        for status in (SampleStatus.FAILED, SampleStatus.EMPTY):
            for outcome in self.outcomes:
                if outcome.status is status:
                    lines.append(
                        tr(
                            "● {sample} {status}: {detail}",
                            sample=outcome.sample,
                            status=tr(status.value),
                            detail=outcome.detail,
                        )
                    )
        lines.extend(f"※ {warning}" for warning in self.warnings)
        lines.extend(f"・ {note}" for note in self.notes)
        if counts[SampleStatus.OK]:
            lines.append(tr("結果位於: {path}", path=self.result_dir))
        if counts[SampleStatus.FAILED]:
            lines.append(tr("失敗的詳細原因請看 logs/trim2sort.log"))
        return "\n".join(lines)


def list_sequence_files(samples_dir: Path) -> list[Path]:
    """列出樣本資料夾內的序列檔 (依檔名自然排序)"""
    return natsort.natsorted(
        f
        for f in samples_dir.iterdir()
        if f.is_file() and f.name.lower().endswith(SEQUENCE_SUFFIXES)
    )


def _split_mate(file: Path) -> tuple[str, str, str] | None:
    """把檔名拆成 (R1/R2 標記之前, "1" 或 "2", 標記之後); 找不到標記時回傳 None"""
    name = file.name
    stem = name
    for suffix in SEQUENCE_SUFFIXES:
        if name.lower().endswith(suffix):
            stem = name[: -len(suffix)]
            break
    # 檔名中出現多個 R1 / R2 時以最後一個為準 (樣本名本身可能含 R1)
    matches = list(_MATE_TOKEN.finditer(stem)) or list(_MATE_SUFFIX.finditer(stem))
    if not matches:
        return None
    match = matches[-1]
    return name[: match.start()], match.group(1), name[match.end() :]


def pair_samples(files: Sequence[Path]) -> list[Sample]:
    """依檔名把序列檔配成 R1 / R2

    Pair sequence files into R1 / R2 by file name.

    以「去掉 R1 / R2 標記後檔名完全相同」作為同一個樣本的依據, 不依賴檔案在資料夾中的排列順序;
    任何檔案配不上都整批拒絕, 因為靜靜跳過或錯位會讓讀數算到別的樣本頭上。
    樣本名稱取 R1 / R2 標記之前的部分 (例: `Site.1_R1.fastq` → `Site.1`)。

    Args:
        files (Sequence[Path]): 序列檔列表 / Sequence files.

    Returns:
        list[Sample]: 配對後的樣本 (依名稱自然排序) / Paired samples.

    Raises:
        SamplePairingError: 沒有檔案、有檔案配不上, 或樣本名稱重複 / Unpaired files or duplicate names.
    """
    if not files:
        raise SamplePairingError(
            tr(
                "資料夾內沒有序列檔 (支援的副檔名: {suffixes})。",
                suffixes=", ".join(SEQUENCE_SUFFIXES),
            )
        )

    problems: list[str] = []
    groups: dict[tuple[str, str], dict[str, Path]] = {}
    for file in files:
        parts = _split_mate(file)
        if parts is None:
            problems.append(tr("{name}: 檔名中找不到 R1 / R2 (或結尾的 _1 / _2)", name=file.name))
            continue
        prefix, mate, rest = parts
        mates = groups.setdefault((prefix, rest), {})
        if mate in mates:
            problems.append(tr("{name}: 與 {other} 重複", name=file.name, other=mates[mate].name))
        mates[mate] = file

    samples: list[Sample] = []
    for (prefix, _rest), mates in groups.items():
        if set(mates) != {"1", "2"}:
            only = next(iter(mates.values()))
            missing = "R2" if "1" in mates else "R1"
            problems.append(
                tr("{name}: 找不到對應的 {missing} 檔", name=only.name, missing=missing)
            )
            continue
        name = prefix.rstrip("._- ")
        if not name:
            problems.append(tr("{name}: R1 / R2 標記之前沒有樣本名稱", name=mates["1"].name))
            continue
        samples.append(Sample(name=name, r1=mates["1"], r2=mates["2"]))

    names = [sample.name for sample in samples]
    for name in sorted({n for n in names if names.count(n) > 1}):
        problems.append(tr("有多組檔案的樣本名稱都是「{name}」, 輸出會互相覆蓋", name=name))

    if problems:
        raise SamplePairingError(
            tr(
                "以下檔案無法配成 R1 / R2, 請修正檔名或移出樣本資料夾後再分析:\n\n{problems}",
                problems="\n".join(problems),
            ),
            problems,
        )
    return natsort.natsorted(samples, key=lambda sample: sample.name)


def prepare_output_folders(outputs_dir: Path) -> dict[str, Path]:
    """清空並建立各步驟的輸出資料夾

    Clear and create the per-step output folders.

    清不掉 (最常見是上一次的 xlsx 還開在 Excel 裡) 就整個停下來:
    殘留的舊檔會讓使用者把上一次的結果當成這一次的。

    Raises:
        OutputFolderError: 有檔案或資料夾刪不掉 / Something could not be removed.
    """
    failed: list[str] = []
    folders: dict[str, Path] = {}
    for name in OUTPUT_FOLDERS:
        folder = outputs_dir / name
        if folder.exists():
            shutil.rmtree(folder, onexc=lambda _func, path, _exc: failed.append(str(path)))
        folders[name] = folder
    if failed:
        extra = tr("\n… 另有 {extra} 個", extra=len(failed) - 10) if len(failed) > 10 else ""
        raise OutputFolderError(
            tr(
                "以下檔案或資料夾刪不掉, 請關閉正在使用它們的程式 (例如 Excel) 後再試:\n\n{files}",
                files="\n".join(failed[:10]) + extra,
            )
        )
    for folder in folders.values():
        folder.mkdir(parents=True, exist_ok=True)
    return folders


def get_database_name(selector: str) -> str:
    """把 GUI 下拉選單顯示的名稱轉成實際的資料庫名稱 (去掉合併型資料庫的前綴)"""
    return selector.removeprefix("(Combined) ")


@dataclass(frozen=True)
class SampleFiles:
    """一個樣本在各步驟的輸入與輸出路徑

    每個步驟要讀寫哪個檔案都在這裡由樣本決定, 不再靠「列舉資料夾後取第幾個」來對應。
    """

    sample: Sample
    trim_report: Path
    trimmed_r1: Path
    trimmed_r2: Path
    merged: Path
    quality: Path
    length: Path
    uniques: Path
    zotus: Path
    otu_table: Path
    otu_map: Path
    blast: Path
    xlsx: Path
    xlsx_zh: Path

    @classmethod
    def plan(cls, sample: Sample, folders: dict[str, Path]) -> "SampleFiles":
        """由樣本推導出各步驟的檔案路徑"""
        trimmed_r1 = folders["A_primer_trimming"] / f"{sample.r1.name}_TRIMMED_R1.fastq"
        merged = folders["B_merged"] / f"{trimmed_r1.name}_merged.fastq"
        quality = folders["C_quality"] / f"{merged.name}_QUAL.fastq"
        length = folders["D_length"] / f"{quality.name}_LENG.fasta"
        uniques = folders["E_uniques"] / f"{length.name}_UNIQ.fasta"
        zotus = folders["F_OTUs"] / f"{uniques.name}_ZOTU.fasta"
        return cls(
            sample=sample,
            trim_report=folders["A_primer_trimming"] / "report" / f"{sample.name}.cutadapt.json",
            trimmed_r1=trimmed_r1,
            trimmed_r2=folders["A_primer_trimming"] / f"{sample.r2.name}_TRIMMED_R2.fastq",
            merged=merged,
            quality=quality,
            length=length,
            uniques=uniques,
            zotus=zotus,
            otu_table=folders["G_OTUtable"] / f"{zotus.name}_table.txt",
            otu_map=folders["G_OTUtable"] / f"{zotus.name}_map.txt",
            blast=folders["H_blasts"] / f"{zotus.name}_blasted.txt",
            xlsx=folders["I_sorted_blasts"] / f"{sample.name}.xlsx",
            xlsx_zh=folders["I_sorted_blasts"] / f"{sample.name}_zh_added.xlsx",
        )


def read_blast_table(path: Path) -> pd.DataFrame:
    """讀取 blastn 的表格輸出; 沒有任何比對時回傳空表

    keep_default_na=False: BLAST 查不到物種名時輸出的文字就是 "N/A",
    讓 pandas 自動轉成缺值的話, Excel 裡會變成看不出原因的 "nan"。
    """
    if path.stat().st_size == 0:
        empty = pd.DataFrame(columns=pd.Index(BLAST_COLUMNS))
        return empty.astype({"Identity": float, "Coverage": float})
    return pd.read_csv(
        path, sep="\t", header=None, names=BLAST_COLUMNS, encoding="utf-8", keep_default_na=False
    )


def read_otu_table(path: Path) -> pd.DataFrame:
    """讀取 OTU 表格 (第一列是標題)"""
    return pd.read_csv(
        path, sep="\t", header=None, names=["OTU", "Reads"], skiprows=1, encoding="utf-8"
    )


def build_result_table(blast: pd.DataFrame, reads: pd.DataFrame) -> pd.DataFrame:
    """把 BLAST 比對結果與 ZOTU 讀數整理成輸出表格

    Combine BLAST hits and ZOTU read counts into the result table.

    每條 ZOTU 最多有三筆比對 (blastn -max_target_seqs 3):
    - Identity 達門檻的第一筆是代表列, 帶 Reads 與 Ratio; 其餘物種名不同的列標 *DUPE*。
    - 沒有任何一筆達門檻的 ZOTU, 第一筆帶 Reads 並標 *FILTERED*。
    - 有讀數但 BLAST 完全沒有比對的 ZOTU 標 *NO HIT* —— 它們的讀數本來就算在 Ratio 的分母裡,
      不列出來的話, 各列 Ratio 加總不到 1, 使用者也不知道少掉的讀數去了哪裡。

    Args:
        blast (pd.DataFrame): read_blast_table() 的結果 / BLAST hits.
        reads (pd.DataFrame): read_otu_table() 的結果 / ZOTU read counts.

    Returns:
        pd.DataFrame: 欄位為 RESULT_COLUMNS 的結果表 / Result table.
    """
    total_reads = float(reads.Reads.sum())

    grouped_otu = blast[blast.Identity >= IDENTITY_THRESHOLD].reset_index(drop=True)
    drop_filtered = blast[blast.Identity < IDENTITY_THRESHOLD].copy()
    drop_filtered["Stat"] = STAT_FILTERED
    drop_filtered = drop_filtered.drop_duplicates(subset=["OTU", "Scientific_name"], keep="first")

    grouped_otu["Stat"] = np.where(grouped_otu["OTU"].duplicated(), STAT_DUPE, "")
    drop_dupe = grouped_otu[grouped_otu.Stat == STAT_DUPE]
    drop_dupe = drop_dupe.drop_duplicates(subset=["OTU", "Scientific_name"], keep="first")
    clean_data = grouped_otu.drop_duplicates(subset=["OTU"], keep="first")

    csv_data = pd.merge(clean_data, reads, on="OTU")
    csv_data["Ratio"] = csv_data.Reads / total_reads

    main_data = pd.concat([csv_data, drop_dupe], axis=0, ignore_index=True)
    main_data = main_data.sort_values(["OTU", "Stat"], ignore_index=True)
    # 同一條 ZOTU 內物種名相同的列只留第一筆 (代表列排在 *DUPE* 之前, 所以留下的是代表列)
    main_data = main_data.drop_duplicates(subset=["OTU", "Scientific_name"], keep="first")
    main_data = main_data.reset_index(drop=True)

    otus_with_valid_data = set(main_data["OTU"].unique())
    all_filtered_otus = set(drop_filtered["OTU"].unique()) - otus_with_valid_data

    filtered_with_reads = drop_filtered[drop_filtered["OTU"].isin(all_filtered_otus)].copy()
    filtered_with_reads = filtered_with_reads.drop_duplicates(subset=["OTU"], keep="first")
    filtered_with_reads = pd.merge(filtered_with_reads, reads, on="OTU")
    filtered_with_reads["Ratio"] = filtered_with_reads.Reads / total_reads

    filtered_without_reads = drop_filtered[~drop_filtered["OTU"].isin(all_filtered_otus)].copy()
    filtered_without_reads["Reads"] = np.nan
    filtered_without_reads["Ratio"] = np.nan

    no_hit = reads[~reads["OTU"].isin(set(blast["OTU"]))].copy()
    no_hit["Stat"] = STAT_NO_HIT
    no_hit["Ratio"] = no_hit.Reads / total_reads
    no_hit["Scientific_name"] = ""
    no_hit["Accession_number"] = ""

    parts = [main_data, filtered_with_reads, filtered_without_reads, no_hit]
    final = pd.concat([part for part in parts if not part.empty], axis=0, ignore_index=True)
    final = final.reindex(columns=RESULT_COLUMNS)
    # 穩定排序: 同一條 ZOTU 內維持「代表列 → *DUPE* → *FILTERED*」的順序
    # (原本用預設的不穩定排序, 同一條 ZOTU 內各列的先後是隨機的)
    final = final.sort_values("OTU", key=natsort.natsort_keygen(), kind="stable")
    final["Scientific_name"] = final["Scientific_name"].astype(str)
    return final


class NGSProcessor:
    """NGS 分析處理器

    NGS analysis processor.
    """

    def __init__(
        self,
        cutadapt_path: str,
        vsearch_path: str,
        blastn_path: str,
        database_path: str,
        database_selector: str,
        config: NGSConfig,
        folders: dict[str, Path],
    ) -> None:
        """初始化 NGS 處理器

        Initialize NGS processor.

        Args:
            cutadapt_path (str): Cutadapt 執行檔路徑 / Cutadapt executable path.
            vsearch_path (str): Vsearch 執行檔路徑 / Vsearch executable path.
            blastn_path (str): Blastn 執行檔路徑 / Blastn executable path.
            database_path (str): 資料庫路徑 / Database path.
            database_selector (str): 資料庫選擇器 / Database selector.
            config (NGSConfig): NGS 設定 / NGS configuration.
            folders (dict[str, Path]): 資料夾路徑字典 / Folder paths dictionary.
        """
        self.cutadapt_path = cutadapt_path
        self.vsearch_path = vsearch_path
        self.blastn_path = blastn_path
        self.database_path = database_path
        self.database_selector = database_selector
        self.config = config
        self.folders = folders
        self.reference: Reference | None = None

    def run_analysis(
        self,
        samples: Sequence[Sample],
        report: ProgressReporter | None = None,
        cancel: threading.Event | None = None,
    ) -> AnalysisReport:
        """執行完整分析流程

        Execute complete analysis workflow.

        一個樣本在某個步驟失敗或沒有剩下任何序列時, 只有那個樣本停下來並記錄原因,
        其他樣本繼續; 最後回傳每個樣本的結果, 由呼叫端決定如何呈現。

        Args:
            samples (Sequence[Sample]): pair_samples() 配好的樣本 / Paired samples.
            report (ProgressReporter | None): 進度回報 (文字與完成比例) / Progress callback.
            cancel (threading.Event | None): 被 set 時在下一個步驟前停止 / Cancellation flag.

        Returns:
            AnalysisReport: 每個樣本的結果與全域注意事項 / Per-sample outcomes and warnings.

        Raises:
            TaskCancelled: 使用者取消 / Cancelled by the user.
        """
        logger.info(tr("開始 NGS 分析 (共 {count} 個樣本)", count=len(samples)))
        steps: list[tuple[str, Callable[[SampleFiles], None]]] = [
            (N_("修剪 Primers"), self._trim_primers),
            (N_("合併配對序列"), self._merge_pairs),
            (N_("品質控制"), self._quality_control),
            (N_("過濾長度"), self._filter_length),
            (N_("序列去重"), self._cluster),
            (N_("建立 ZOTU"), self._create_otu),
            (N_("建立 OTU 表格"), self._create_otu_table),
            (N_("BLAST 比對"), self._run_blast),
            (N_("整理結果"), self._write_result),
        ]
        self.reference, ref_notes = load_reference(self.config.ref_path, get_user_ref_path())
        warnings_: list[str] = list(ref_notes)
        info = self.reference.info_notes() if self.reference is not None else []
        active = [SampleFiles.plan(sample, self.folders) for sample in samples]
        stopped: dict[str, SampleOutcome] = {}

        for number, (marked_label, step) in enumerate(steps, 1):
            label = tr(marked_label)
            logger.info(
                tr(
                    "步驟 {number}/{total}: {label} (共 {count} 個樣本)",
                    number=number,
                    total=len(steps),
                    label=label,
                    count=len(active),
                )
            )
            step_started = time.perf_counter()
            step_samples = list(active)
            for position, files in enumerate(step_samples):
                if cancel is not None and cancel.is_set():
                    raise TaskCancelled
                name = files.sample.name
                if report is not None:
                    # 每個步驟視為等長 (實際上 BLAST 與修剪最久), 只用來讓使用者看到有在前進
                    fraction = (number - 1 + position / len(step_samples)) / len(steps)
                    report(
                        tr(
                            "步驟 {number}/{total} {label}: {name}",
                            number=number,
                            total=len(steps),
                            label=label,
                            name=name,
                        ),
                        fraction,
                    )
                try:
                    step(files)
                except EmptyResultError as e:
                    logger.warning(f"{name}: {e}")
                    stopped[name] = SampleOutcome(name, SampleStatus.EMPTY, str(e))
                    active.remove(files)
                except Exception as e:
                    # 完整的錯誤與 stack 寫進 log; 總結裡只放一行原因
                    logger.exception(tr("{name}: 步驟「{label}」失敗", name=name, label=label))
                    stopped[name] = SampleOutcome(
                        name,
                        SampleStatus.FAILED,
                        tr("步驟「{label}」: {error}", label=label, error=describe_error(e)),
                    )
                    active.remove(files)
            logger.info(
                tr(
                    "步驟 {number}/{total}: {label} 耗時 {elapsed:.1f} 秒",
                    number=number,
                    total=len(steps),
                    label=label,
                    elapsed=time.perf_counter() - step_started,
                )
            )

        outcomes = tuple(
            stopped.get(sample.name, SampleOutcome(sample.name, SampleStatus.OK))
            for sample in samples
        )
        logger.info(tr("NGS 分析流程結束"))
        return AnalysisReport(
            outcomes=outcomes,
            warnings=tuple(warnings_),
            notes=tuple(info),
            result_dir=self.folders["I_sorted_blasts"],
        )

    @staticmethod
    def _require_output(path: Path, what: str) -> None:
        """確認步驟的輸出不是空的; 空的就讓這個樣本停在這裡並說明原因"""
        if not path.is_file() or path.stat().st_size == 0:
            raise EmptyResultError(what)

    def _trim_primers(self, files: SampleFiles) -> None:
        """修剪 Primers

        Trim primers.

        Args:
            files (SampleFiles): 樣本的檔案路徑 / File paths of the sample.
        """
        forward = self.config.forward_primer
        reverse = self.config.reverse_primer
        rev_comp_forward = reverse_complement(forward)
        rev_comp_reverse = reverse_complement(reverse)
        files.trim_report.parent.mkdir(parents=True, exist_ok=True)

        trimming_cmd = [
            self.cutadapt_path,
            "--cores",
            str(WORKER_THREADS),
            "-a",
            f"{forward}...{reverse}",
            "-A",
            f"{rev_comp_reverse}...{rev_comp_forward}",
            "--discard-untrimmed",
            # 丟棄修剪後長度為 0 的 read (例如 primer dimer): 空 read 不可能合併,
            # 而且曾讓合併工具 (usearch) 因空品質字串直接崩潰。
            "--minimum-length",
            "1",
            "--json",
            str(files.trim_report),
            "-o",
            str(files.trimmed_r1),
            "-p",
            str(files.trimmed_r2),
            str(files.sample.r1),
            str(files.sample.r2),
        ]
        run_command(trimming_cmd)
        self._log_trimming_counts(files.sample.name, files.trim_report)
        self._require_output(
            files.trimmed_r1,
            tr("修剪後沒有任何 read: 找不到引子, 請確認引子設定與樣本是否相符"),
        )

    def _log_trimming_counts(self, sample_name: str, json_report: Path) -> None:
        """把 cutadapt 丟棄的 read 數寫進 log

        Log how many read pairs cutadapt discarded.

        --discard-untrimmed 與 --minimum-length 都會丟資料; 數量不寫出來的話,
        使用者看不出樣本是「本來就少」還是「被濾掉了」。

        Args:
            sample_name (str): 樣本名稱 / Sample name.
            json_report (Path): cutadapt --json 報告路徑 / cutadapt JSON report path.
        """
        try:
            counts = json.loads(json_report.read_text(encoding="utf-8"))["read_counts"]
            total = counts["input"]
            kept = counts["output"]
            too_short = counts["filtered"]["too_short"]
            untrimmed = counts["filtered"]["discard_untrimmed"]
        except (OSError, ValueError, KeyError) as e:
            logger.warning(
                tr(
                    "無法讀取 cutadapt 報告, 未取得丟棄數量: {path} ({error})",
                    path=json_report,
                    error=e,
                )
            )
            return
        logger.info(
            tr(
                "{sample} cutadapt: 輸入 {total} 對, 保留 {kept} 對; "
                "丟棄 {too_short} 對 (修剪後長度為 0), {untrimmed} 對 (找不到 primer)",
                sample=sample_name,
                total=total,
                kept=kept,
                too_short=too_short,
                untrimmed=untrimmed,
            )
        )

    def _merge_pairs(self, files: SampleFiles) -> None:
        """合併配對序列 (原本的 usearch -fastq_mergepairs)"""
        run_command(
            [
                self.vsearch_path,
                "--fastq_mergepairs",
                str(files.trimmed_r1),
                "--reverse",
                str(files.trimmed_r2),
                "--fastqout",
                str(files.merged),
                *VSEARCH_MERGE_OPTIONS,
            ]
        )
        self._require_output(files.merged, tr("沒有任何 read 對合併成功"))

    def _quality_control(self, files: SampleFiles) -> None:
        """品質控制: 在第一個品質低於門檻的鹼基截斷 (原本的 usearch -fastq_filter -fastq_truncqual)"""
        run_command(
            [
                self.vsearch_path,
                "--fastq_filter",
                str(files.merged),
                "--fastq_truncqual",
                str(self.config.quality_threshold),
                "--fastqout",
                str(files.quality),
            ]
        )
        self._require_output(files.quality, tr("品質截尾後沒有任何序列"))

    def _filter_length(self, files: SampleFiles) -> None:
        """過濾長度 (原本的 usearch -fastq_filter -fastq_minlen)"""
        run_command(
            [
                self.vsearch_path,
                "--fastq_filter",
                str(files.quality),
                "--fastq_minlen",
                str(self.config.length_threshold),
                "--fastaout",
                str(files.length),
                "--fasta_width",
                "0",
            ]
        )
        self._require_output(
            files.length,
            tr("沒有任何序列的長度達到 {length} bp", length=self.config.length_threshold),
        )

    def _cluster(self, files: SampleFiles) -> None:
        """序列去重 (原本的 usearch -fastx_uniques)"""
        run_command(
            [
                self.vsearch_path,
                "--fastx_uniques",
                str(files.length),
                "--fastaout",
                str(files.uniques),
                "--sizeout",
                "--relabel",
                "Uniq",
                "--fasta_width",
                "0",
            ]
        )
        self._require_output(files.uniques, tr("去重後沒有任何序列"))

    def _create_otu(self, files: SampleFiles) -> None:
        """建立 ZOTU (原本的 usearch -unoise3 → vsearch --cluster_unoise + --uchime3_denovo)

        usearch 的 unoise3 一個指令同時去噪與去嵌合體; vsearch 拆成兩步。
        兩步都必須加 --sizein: 少了它 vsearch 會把每條 unique 序列的豐度當成 1,
        去噪後的 size 變成「序列條數」而不是讀數, 依豐度比判斷的嵌合體偵測會完全失效
        (實測: 沒加時 0 個嵌合體, 加了之後 1 個, usearch 為 2 個)。
        """
        with tempfile.TemporaryDirectory() as tmp:
            denoised = Path(tmp) / "denoised.fasta"
            run_command(
                [
                    self.vsearch_path,
                    "--cluster_unoise",
                    str(files.uniques),
                    "--sizein",
                    "--minsize",
                    UNOISE_MINSIZE,
                    "--unoise_alpha",
                    UNOISE_ALPHA,
                    "--centroids",
                    str(denoised),
                    "--sizeout",
                    "--fasta_width",
                    "0",
                ]
            )
            self._require_output(
                denoised,
                tr(
                    "沒有任何 ZOTU: 沒有序列重複出現達 {minsize} 次 (讀數太少)",
                    minsize=UNOISE_MINSIZE,
                ),
            )
            run_command(
                [
                    self.vsearch_path,
                    "--uchime3_denovo",
                    str(denoised),
                    "--sizein",
                    "--nonchimeras",
                    str(files.zotus),
                    "--relabel",
                    "Zotu",
                    "--fasta_width",
                    "0",
                ]
            )
        self._require_output(files.zotus, tr("去除嵌合體後沒有任何 ZOTU"))

    def _create_otu_table(self, files: SampleFiles) -> None:
        """建立 OTU 表格 (原本的 usearch -otutab → vsearch --usearch_global --otutabout)

        vsearch 沒有 -mapout, 以 --userout query+target 產生相同內容的 read → ZOTU 對照表。
        """
        run_command(
            [
                self.vsearch_path,
                "--usearch_global",
                str(files.merged),
                "--db",
                str(files.zotus),
                "--id",
                OTUTAB_IDENTITY,
                "--strand",
                "plus",
                "--otutabout",
                str(files.otu_table),
                "--userout",
                str(files.otu_map),
                "--userfields",
                "query+target",
            ]
        )
        self._require_output(files.otu_table, tr("沒有任何 read 對應到 ZOTU"))
        # 沒有任何 read 對應到時 vsearch 仍會寫出只有標題列的表格, 檔案大小不是 0
        if read_otu_table(files.otu_table).empty:
            raise EmptyResultError(tr("沒有任何 read 對應到 ZOTU"))

    def _run_blast(self, files: SampleFiles) -> None:
        """執行 BLAST

        Run BLAST.

        Args:
            files (SampleFiles): 樣本的檔案路徑 / File paths of the sample.
        """
        blast_cmd = [
            self.blastn_path,
            "-query",
            str(files.zotus),
            "-out",
            str(files.blast),
            "-db",
            get_database_name(self.database_selector),
            "-outfmt",
            "6 qseqid pident qcovs sscinames sacc",
            "-max_target_seqs",
            "3",
            "-num_threads",
            str(WORKER_THREADS),
        ]
        run_command(blast_cmd, cwd=self.database_path)

    def _write_result(self, files: SampleFiles) -> None:
        """整理 BLAST 結果與讀數, 輸出 Excel

        Combine BLAST hits with read counts and write the Excel files.

        Args:
            files (SampleFiles): 樣本的檔案路徑 / File paths of the sample.
        """
        table = build_result_table(read_blast_table(files.blast), read_otu_table(files.otu_table))
        with pd.ExcelWriter(files.xlsx, engine="openpyxl") as writer:
            table.style.apply(highlight_row, axis=1).to_excel(
                writer, index=False, sheet_name="Sheet1"
            )

        if self.reference is not None:
            table_zh = self.reference.annotate(table)
            with pd.ExcelWriter(files.xlsx_zh, engine="openpyxl") as writer:
                table_zh.style.apply(highlight_row, axis=1).to_excel(
                    writer, index=False, sheet_name="Sheet1"
                )
        logger.info(tr("已輸出結果: {name}", name=files.xlsx.name))
