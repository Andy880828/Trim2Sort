"""UI 相關設定常數

UI-related configuration constants.
"""

from dataclasses import dataclass

from src.utils.i18n import N_


@dataclass(slots=True, frozen=True)
class UIColors:
    """UI 顏色設定

    UI color configurations.
    """

    PRIMARY_BG: str = "#091235"
    SECONDARY_BG: str = "#2B4257"
    HOVER_BG: str = "#4C6A78"
    TEXT_PRIMARY: str = "#DCF3F0"
    TEXT_SECONDARY: str = "#88A9C3"
    ACCENT: str = "#D4AF37"
    ACCENT_HOVER: str = "#F4CF5A"
    BUTTON_HOVER: str = "#5D7B8A"
    DROPDOWN_BG: str = "#4C6A78"


@dataclass(slots=True, frozen=True)
class UIFonts:
    """UI 字型設定

    UI font configurations.
    """

    FAMILY: str = "Consolas"
    SIZE_NORMAL: int = 11
    SIZE_MEDIUM: int = 12
    STYLE_BOLD: str = "bold"


@dataclass(slots=True, frozen=True)
class UILayout:
    """UI 佈局設定

    UI layout configurations.
    """

    BUTTON_HEIGHT: int = 25
    ENTRY_HEIGHT: int = 25
    BORDER_WIDTH: int = 2
    CORNER_RADIUS: int = 8
    PROGRESS_BAR_HEIGHT: int = 10
    INSTRUCTION_WRAP_PX: int = 450  # 提示文字超過這個寬度就換行, 避免被視窗邊緣截斷


@dataclass(slots=True, frozen=True)
class UIText:
    """跨視窗共用的介面文字 (按鈕與提示), 同一個字串只在這裡寫一次

    UI text shared across windows.
    """

    SELECT: str = N_("選擇")
    CONFIG: str = N_("設定")
    ANALYSE: str = N_("開始分析")
    CANCEL: str = N_("取消")
    OK: str = N_("確定")
    DEFAULT_INSTRUCTION: str = N_("全部選好之後, 按「開始分析」")
    HEADER_GUIDE: str = N_("使用說明")
    HEADER_CHANGELOG: str = N_("更新日誌")
    HEADER_REPORT: str = N_("回報問題")


# 建立全域實例
COLORS = UIColors()
FONTS = UIFonts()
LAYOUT = UILayout()
TEXT = UIText()
