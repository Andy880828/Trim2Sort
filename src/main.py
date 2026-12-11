"""Trim2Sort 主程式

Trim2Sort main application.
"""

import tkinter as tk

import customtkinter
from PIL import Image

from src.ngs import NGS
from src.sanger import Sanger
from src.utils.i18n import tr
from src.utils.logger_utils import get_logger, init_logger
from src.utils.path_utils import get_icon_path, get_log_file
from src.utils.tools import (
    ToolRegistryError,
    check_tools,
    ensure_tools,
    format_outdated_warning,
    format_problems,
    get_app_version,
    get_version_label,
    get_window_title,
    load_registry,
)
from src.utils.ui_config import COLORS, FONTS, LAYOUT
from src.utils.ui_helpers import copy_diagnostics, show_error, show_warning

# 初始化根 Logger(僅在應用程式啟動時執行一次)
init_logger(level="INFO", log_file=get_log_file(), use_color=True)
logger = get_logger(__name__)


def load_app_image() -> customtkinter.CTkImage:
    """載入應用程式圖示

    Load application icon.

    Returns:
        customtkinter.CTkImage: 應用程式圖示 / Application icon.
    """
    icon_path = get_icon_path()
    return customtkinter.CTkImage(light_image=Image.open(icon_path), size=(128, 72))


class App(customtkinter.CTk):
    """Trim2Sort 主應用程式視窗

    Trim2Sort main application window.
    """

    def __init__(self, *args, download_errors: list[str] | None = None, **kwargs) -> None:
        """初始化主應用程式視窗

        Initialize main application window.

        Args:
            *args: 位置參數 / Positional arguments.
            download_errors (list[str] | None): 啟動前自動下載工具的失敗訊息 / Tool download errors.
            **kwargs: 關鍵字參數 / Keyword arguments.
        """
        super().__init__(*args, **kwargs)
        self.download_errors: list[str] = download_errors or []
        self.geometry("300x250")
        self.resizable(False, False)
        self.title(get_window_title("Trim2Sort"))
        self.configure(fg_color=COLORS.PRIMARY_BG)

        self.grid_rowconfigure(0, weight=0)
        self.grid_columnconfigure((0, 1), weight=1)

        self.toplevel_window: customtkinter.CTkToplevel | None = None

        self._setup_ui()
        # 等主視窗畫出來再檢查, 對話框才會疊在視窗上而不是單獨跳出
        self.after(200, self._startup_check)

    def _startup_check(self) -> None:
        """啟動檢查: 程式是否為最新版、外部工具是否齊全且能執行

        Startup check: is the program up to date, and are the external tools usable.

        這裡只警告不擋啟動 (離線時仍可用既有工具分析); 真正擋下分析的是各流程開始前的檢查。
        """
        app_version = get_app_version()
        logger.info(
            tr(
                "Trim2Sort 版本: {label} branch={branch} behind={behind} 本機修改={modified}",
                label=app_version.label,
                branch=app_version.branch,
                behind=app_version.behind,
                modified=list(app_version.modified_files),
            )
        )
        outdated = format_outdated_warning(app_version)
        if outdated:
            logger.warning(outdated)
            show_warning(tr("程式不是最新版本"), outdated, parent=self)

        problems = format_problems(check_tools(load_registry().tools))
        download_text = "\n".join(self.download_errors)
        if problems:
            if download_text:
                problems += tr("\n\n自動下載失敗的原因:\n") + download_text
            show_error(tr("工具檢查失敗"), problems, parent=self)
        elif download_text:
            # 工具能執行但下載 / 更新失敗 (例如 dependencies/ 內的檔案與清單雜湊不符卻換不掉):
            # 目前用的可能不是清單指定的版本, 不能因為「還跑得動」就不說。
            show_warning(
                tr("工具自動下載失敗"),
                tr("工具目前可以執行, 但自動下載 / 更新沒有成功, 使用中的版本可能與清單不同:\n\n")
                + download_text,
                parent=self,
            )

    def _setup_ui(self) -> None:
        """設定使用者介面

        Setup user interface.
        """
        my_image = load_app_image()

        logo = customtkinter.CTkLabel(self, image=my_image, text="")
        logo.grid(row=0, column=0, columnspan=2, padx=20)

        label = customtkinter.CTkLabel(
            self,
            text=tr("步驟 0: 選擇定序資料的種類"),
            fg_color="transparent",
            text_color=COLORS.TEXT_PRIMARY,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        label.grid(row=1, column=0, columnspan=2, padx=20, pady=(10, 5))

        button_sanger = customtkinter.CTkButton(
            self,
            text="Sanger",
            command=self.open_sanger_analysis,
            fg_color=COLORS.SECONDARY_BG,
            hover_color=COLORS.HOVER_BG,
            text_color=COLORS.TEXT_PRIMARY,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
            corner_radius=LAYOUT.CORNER_RADIUS,
        )
        button_sanger.grid(row=2, column=0, padx=(10, 10), pady=(10, 10), sticky="ew")

        button_ngs = customtkinter.CTkButton(
            self,
            text="NGS",
            command=self.open_ngs_analysis,
            fg_color=COLORS.SECONDARY_BG,
            hover_color=COLORS.HOVER_BG,
            text_color=COLORS.TEXT_PRIMARY,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
            corner_radius=LAYOUT.CORNER_RADIUS,
        )
        button_ngs.grid(row=2, column=1, padx=(10, 10), pady=(10, 10), sticky="ew")

        button_diagnostics = customtkinter.CTkButton(
            self,
            text=tr("複製診斷資訊"),
            command=self.copy_diagnostics,
            fg_color="transparent",
            hover_color=COLORS.SECONDARY_BG,
            text_color=COLORS.TEXT_SECONDARY,
            font=(FONTS.FAMILY, FONTS.SIZE_NORMAL, FONTS.STYLE_BOLD),
            corner_radius=LAYOUT.CORNER_RADIUS,
        )
        button_diagnostics.grid(row=3, column=0, columnspan=2, padx=10, pady=(0, 5), sticky="ew")

        version_label = customtkinter.CTkLabel(
            self,
            text=get_version_label(),
            text_color=COLORS.TEXT_SECONDARY,
            font=(FONTS.FAMILY, 10),
            wraplength=280,
        )
        version_label.grid(row=4, column=0, columnspan=2, padx=10, pady=(0, 8))

    def copy_diagnostics(self) -> None:
        """把版本、環境與工具狀態複製到剪貼簿

        Copy version, environment and tool status to the clipboard.
        """
        copy_diagnostics(self)

    def open_sanger_analysis(self) -> None:
        """開啟 Sanger 分析視窗

        Open Sanger analysis window.
        """
        if self.toplevel_window is None or not self.toplevel_window.winfo_exists():
            self.toplevel_window = Sanger(self)
        else:
            self.toplevel_window.focus()

    def open_ngs_analysis(self) -> None:
        """開啟 NGS 分析視窗

        Open NGS analysis window.
        """
        if self.toplevel_window is None or not self.toplevel_window.winfo_exists():
            self.toplevel_window = NGS(self)
        else:
            self.toplevel_window.focus()


def main() -> None:
    """程式進入點

    Application entry point.
    """
    # 缺少的工具在視窗出現前下載: 進度顯示在 console, 不會讓視窗凍住
    try:
        download_errors = ensure_tools()
    except ToolRegistryError as e:
        # 工具清單壞掉時所有工具都找不到, 主視窗開了也不能用: 說明原因後結束
        logger.error(str(e))
        root = tk.Tk()
        root.withdraw()
        show_error(tr("工具清單錯誤"), str(e), parent=root)
        root.destroy()
        return
    app = App(download_errors=download_errors)
    app.mainloop()


if __name__ == "__main__":
    main()
