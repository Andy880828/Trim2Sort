"""NGS / Sanger 視窗共用的對話框與提示文字小工具

Small dialog and message helpers shared by the NGS and Sanger windows.

錯誤與警告對話框一律經過 show_error / show_warning, 才會統一附上版本標示
(使用者截圖回報時就能帶著版本); 視窗程式碼不可直接呼叫 messagebox.showerror / showwarning。
"""

import os
from pathlib import Path
import tkinter as tk
from tkinter import messagebox

import customtkinter

from src.utils.i18n import tr
from src.utils.logger_utils import get_logger
from src.utils.path_utils import get_project_root, get_window_icon_path
from src.utils.tools import (
    ToolRegistryError,
    append_version,
    check_tools,
    format_diagnostics,
    get_window_title,
    load_registry,
)
from src.utils.ui_config import COLORS, FONTS, LAYOUT, TEXT

logger = get_logger(__name__)


def show_error(title: str, message: str, parent: tk.Misc | None = None) -> None:
    """顯示錯誤對話框 (訊息最後附版本標示)"""
    message = append_version(message)
    # messagebox 的 parent 不接受 None: 沒有指定時就完全不傳
    if parent is None:
        messagebox.showerror(title, message)
    else:
        messagebox.showerror(title, message, parent=parent)


def show_warning(title: str, message: str, parent: tk.Misc | None = None) -> None:
    """顯示警告對話框 (訊息最後附版本標示)"""
    message = append_version(message)
    if parent is None:
        messagebox.showwarning(title, message)
    else:
        messagebox.showwarning(title, message, parent=parent)


def ask_open_folder(folder: Path) -> None:
    """分析結束後詢問是否開啟結果資料夾; 選「是」才用檔案總管開啟

    Ask whether to open the result folder; open it in Explorer on yes.
    """
    if not messagebox.askyesno(tr("開啟結果"), tr("要開啟結果資料夾嗎?\n{folder}", folder=folder)):
        return
    try:
        os.startfile(folder)
    except OSError as e:
        logger.error(tr("無法開啟結果資料夾 {folder}: {error}", folder=folder, error=e))
        show_error(
            tr("無法開啟資料夾"),
            tr("無法開啟結果資料夾:\n{folder}\n\n{error}", folder=folder, error=e),
        )


def first_line(message: str) -> str:
    """取出訊息的第一行 (去掉結尾的冒號), 用於在提示文字顯示簡短原因"""
    lines = [line.strip() for line in message.splitlines() if line.strip()]
    return lines[0].rstrip(":") if lines else message


def copy_diagnostics(widget: tk.Misc) -> None:
    """把版本、環境與工具狀態複製到剪貼簿, 使用者貼給維護者即可

    Copy version, environment and tool status to the clipboard.
    """
    try:
        text = format_diagnostics(check_tools(load_registry().tools))
    except ToolRegistryError as e:
        logger.error(tr("組合診斷資訊失敗: {error}", error=e))
        show_error(tr("無法取得診斷資訊"), str(e), parent=widget)
        return
    widget.clipboard_clear()
    widget.clipboard_append(text)
    widget.update()  # 讓剪貼簿內容在視窗關閉後仍保留
    logger.info(tr("已複製診斷資訊到剪貼簿"))
    messagebox.showinfo(tr("已複製"), tr("診斷資訊已複製, 貼給維護者即可。"), parent=widget)


def show_document(parent: tk.Misc, title: str, path: Path) -> None:
    """在新視窗顯示專案內的文字文件 (使用說明、更新日誌)

    Show a text document of the project in a new window.

    直接顯示資料夾裡的檔案而不是開網頁: 內容一定與正在執行的版本相符, 沒有網路也看得到。
    """
    try:
        text = path.read_text(encoding="utf-8")
    except OSError as e:
        logger.error(tr("無法讀取 {path}: {error}", path=path, error=e))
        show_error(
            tr("無法開啟文件"),
            tr("無法讀取:\n{path}\n\n{error}", path=path, error=e),
            parent=parent,
        )
        return
    window = customtkinter.CTkToplevel(parent)
    window.title(get_window_title(f"{title} - Trim2Sort"))  # title 呼叫端已翻譯
    window.geometry("760x600")
    window.configure(fg_color=COLORS.PRIMARY_BG)
    textbox = customtkinter.CTkTextbox(
        window,
        wrap="word",
        fg_color=COLORS.SECONDARY_BG,
        text_color=COLORS.TEXT_PRIMARY,
        font=(FONTS.FAMILY, FONTS.SIZE_NORMAL),
    )
    textbox.pack(fill="both", expand=True, padx=12, pady=12)
    textbox.insert("1.0", text)
    textbox.configure(state="disabled")
    apply_window_icon(window)
    window.after(100, window.lift)


def add_header_links(frame: tk.Misc) -> None:
    """在視窗標題列加上「使用說明 / 更新日誌 / 回報問題」三個連結 (NGS 與 Sanger 共用)

    Add the three header links shared by the NGS and Sanger windows.

    這三個位置原本是沒有任何作用的按鈕。
    """
    root = get_project_root()
    links = [
        (
            tr(TEXT.HEADER_GUIDE),
            lambda: show_document(frame, tr(TEXT.HEADER_GUIDE), root / "README.md"),
        ),
        (
            tr(TEXT.HEADER_CHANGELOG),
            lambda: show_document(frame, tr(TEXT.HEADER_CHANGELOG), root / "docs" / "CHANGELOG.md"),
        ),
        (tr(TEXT.HEADER_REPORT), lambda: copy_diagnostics(frame)),
    ]
    for index, (text, command) in enumerate(links):
        column = index * 2
        button = customtkinter.CTkButton(
            frame,
            width=100,
            height=LAYOUT.BUTTON_HEIGHT,
            border_width=0,
            text=text,
            fg_color="transparent",
            text_color=COLORS.TEXT_SECONDARY,
            hover_color=COLORS.SECONDARY_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_NORMAL, FONTS.STYLE_BOLD),
            command=command,
        )
        button.grid(row=1, column=column, padx=10)
        if index < len(links) - 1:
            separator = customtkinter.CTkLabel(
                frame,
                text="✦",
                text_color=COLORS.TEXT_SECONDARY,
                font=(FONTS.FAMILY, 10, FONTS.STYLE_BOLD),
            )
            separator.grid(row=1, column=column + 1, padx=10)


# customtkinter 的視窗建立後約 200 毫秒會設定它自己的預設圖示, 要晚於它再設定才不會被蓋掉
WINDOW_ICON_DELAY_MS = 300


def apply_window_icon(window: tk.Tk | tk.Toplevel) -> None:
    """把視窗左上角與工作列的圖示換成 Trim2Sort 的標誌; 設不成只寫 log (圖示不影響功能)

    Use the Trim2Sort logo as the window / taskbar icon.
    """

    def apply() -> None:
        try:
            if window.winfo_exists():
                window.iconbitmap(str(get_window_icon_path()))
        except tk.TclError as e:
            logger.warning(tr("無法設定視窗圖示: {error}", error=e))

    window.after(WINDOW_ICON_DELAY_MS, apply)
