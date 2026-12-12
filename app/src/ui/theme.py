"""主題: 由 tokens 組出整個應用程式的 QSS、預設字型與動效常數

Theme: builds the application stylesheet from the design tokens, sets the default font,
and holds the easing curves and the "animations disabled by the system" check.

元件用動態屬性讓 QSS 區分樣式: role (按鈕與標籤的角色)、kind (橫幅)、error (欄位)、
見 widgets.py。QSS 不支援行高, TYPE 的 line 只在自繪與 QLabel 排版時參考。
"""

import ctypes
from pathlib import Path
import sys
import tempfile

from PySide6.QtCore import QEasingCurve, QPointF, Qt
from PySide6.QtGui import QFont, QTransform
from PySide6.QtWidgets import QApplication

from src.ui import icons, tokens
from src.ui.tokens import MONO_FAMILIES, RADIUS, SIZE, TYPE, UI_FAMILIES

# --- 動效 ---


def bezier(x1: float, y1: float, x2: float, y2: float) -> QEasingCurve:
    """CSS 風格的三次貝茲曲線 (起點 0,0 終點 1,1)"""
    curve = QEasingCurve(QEasingCurve.Type.BezierSpline)
    curve.addCubicBezierSegment(QPointF(x1, y1), QPointF(x2, y2), QPointF(1, 1))
    return curve


EASE_OUT = bezier(0.23, 1, 0.32, 1)  # 出現與進度: 快速到位
EASE_IN_OUT = bezier(0.77, 0, 0.175, 1)  # 呼吸
EASE = bezier(0.25, 0.1, 0.25, 1)  # 顏色插值
OUT_CUBIC = QEasingCurve(QEasingCurve.Type.OutCubic)  # 第二版: 換句、換神情、選取塊、選單
IN_OUT_SINE = QEasingCurve(QEasingCurve.Type.InOutSine)  # 第二版: 光暈呼吸
LINEAR = QEasingCurve(QEasingCurve.Type.Linear)  # 第二版: 主要按鈕 hover 換色

# SystemParametersInfoW 的 SPI_GETCLIENTAREAANIMATION
_SPI_GETCLIENTAREAANIMATION = 0x1042


def animations_enabled() -> bool:
    """系統是否允許動畫 (Windows 的「在 Windows 中顯示動畫」); 非 Windows 或查詢失敗視為允許"""
    if sys.platform != "win32":
        return True
    enabled = ctypes.c_int(1)
    ok = ctypes.windll.user32.SystemParametersInfoW(
        _SPI_GETCLIENTAREAANIMATION, 0, ctypes.byref(enabled), 0
    )
    return bool(enabled.value) if ok else True


def motion_ms(key: str) -> int:
    """動效時間 (毫秒); 系統關閉動畫時一律為 0"""
    return tokens.MOTION_MS[key] if animations_enabled() else 0


# --- 字型 ---


def ui_font() -> QFont:
    """預設介面字型 (body 字級)"""
    font = QFont()
    font.setFamilies(UI_FAMILIES)
    font.setPixelSize(TYPE["body"].px)
    return font


def font(role: str) -> QFont:
    """依字級角色 (tokens.TYPE) 建立字型, 供自繪元件使用"""
    style = TYPE[role]
    result = ui_font()
    result.setPixelSize(style.px)
    # 600 字重: 實測自繪 (QPainter) 與 QSS 的筆畫墨量相同 (中英文都是, 見 tests/test_ui_shell.py), 不需特別處理
    result.setWeight(QFont.Weight(style.weight))
    return result


def font_px(px: int, weight: int = 400, mono: bool = False) -> QFont:
    """依像素大小與粗細建立字型 (自繪元件、paint.py 用); mono=True 用等寬字型"""
    result = QFont()
    result.setFamilies(MONO_FAMILIES if mono else UI_FAMILIES)
    result.setPixelSize(px)
    result.setWeight(QFont.Weight(weight))
    return result


def mono_font() -> QFont:
    """等寬字型 (log、Primer 序列、版本雜湊)"""
    font = QFont()
    font.setFamilies(MONO_FAMILIES)
    font.setPixelSize(TYPE["mono"].px)
    font.setStyleHint(QFont.StyleHint.Monospace)
    return font


# --- QSS ---


def _font(role: str) -> str:
    style = TYPE[role]
    return f"font-size: {style.px}px; font-weight: {style.weight};"


def _arrow_files() -> tuple[str, str]:
    """下拉箭頭圖檔 (QSS 的 image 只吃檔案): 由 chevron 圖示轉 90 度後存到暫存資料夾"""
    folder = Path(tempfile.gettempdir()) / "trim2sort_ui"
    folder.mkdir(parents=True, exist_ok=True)
    paths: list[str] = []
    for suffix, color in (("normal", tokens.INK), ("disabled", tokens.TEXT_DISABLED)):
        target = folder / f"arrow_down_{suffix}.png"
        pm = icons.pixmap("chevron", color, SIZE["icon"]).transformed(
            QTransform().rotate(90), Qt.TransformationMode.SmoothTransformation
        )
        pm.save(str(target), "PNG")
        paths.append(target.as_posix())
    return paths[0], paths[1]


def _sort_arrow_files() -> tuple[str, str]:
    """表頭排序箭頭圖檔 (上, 下): 由 chevron 圖示旋轉而來, 存到暫存資料夾"""
    folder = Path(tempfile.gettempdir()) / "trim2sort_ui"
    folder.mkdir(parents=True, exist_ok=True)
    paths: list[str] = []
    for suffix, angle in (("up", 270), ("down", 90)):
        target = folder / f"sort_{suffix}.png"
        pm = icons.pixmap("chevron", tokens.TEXT_MUTED, SIZE["icon"]).transformed(
            QTransform().rotate(angle), Qt.TransformationMode.SmoothTransformation
        )
        pm.save(str(target), "PNG")
        paths.append(target.as_posix())
    return paths[0], paths[1]


def build_qss() -> str:
    """整個應用程式的樣式表"""
    t = tokens
    border = SIZE["border"]
    focus = SIZE["focus_border"]
    r = RADIUS["control"]
    arrow, arrow_disabled = _arrow_files()
    sort_up, sort_down = _sort_arrow_files()
    mono_families = ", ".join(f'"{name}"' for name in MONO_FAMILIES)
    return f"""
QWidget {{ color: {t.INK}; }}
QMainWindow, QDialog, QMessageBox {{ background: {t.BG}; }}
#WorkArea {{ background: {t.BG}; }}
QToolTip {{ background: {t.INK}; color: {t.SURFACE}; border: {border}px solid {t.INK};
    padding: {t.SPACE["xs"]}px {t.SPACE["sm"]}px; {_font("small")} }}

/* label roles */
QLabel[role="page_title"] {{ {_font("page_title")} }}
QLabel[role="section"] {{ {_font("section")} }}
QLabel[role="muted"] {{ color: {t.TEXT_MUTED}; }}
QLabel[role="small"] {{ color: {t.TEXT_MUTED}; {_font("small")} }}
QLabel[role="ok"] {{ color: {t.SUCCESS}; {_font("small")} }}
QLabel[role="warning"] {{ color: {t.WARNING}; {_font("small")} }}
QLabel[role="error"] {{ color: {t.ERROR}; {_font("small")} }}
QLabel[tone="ok"] {{ color: {t.SUCCESS}; }}
QLabel[tone="warning"] {{ color: {t.WARNING}; }}
QLabel[tone="error"] {{ color: {t.ERROR}; }}
QLabel[tone="muted"] {{ color: {t.TEXT_MUTED}; }}
QLabel[tone="default"] {{ color: {t.INK}; }}

/* buttons: no role means secondary (dialog buttons) */
QPushButton {{ background: {t.SURFACE}; color: {t.INK}; border: {border}px solid {t.BORDER_INPUT};
    border-radius: {r}px; padding: 0 {t.SPACE["lg"] - border}px; min-height: {SIZE["button_h"]}px;
    {_font("button")} }}
QPushButton:default {{ background: {t.BRAND_YELLOW}; border-color: {t.YELLOW_EDGE}; }}
QPushButton:hover {{ background: {t.SURFACE_HOVER}; }}
QPushButton:default:hover {{ background: {t.YELLOW_HOVER}; }}
QPushButton:pressed {{ background: {t.SURFACE_PRESS}; }}
QPushButton:default:pressed {{ background: {t.YELLOW_PRESS}; }}
QPushButton:focus {{ border: {focus}px solid {t.FOCUS}; padding: 0 {t.SPACE["lg"] - focus}px; }}
QPushButton:disabled {{ background: {t.BG}; border-color: {t.BORDER_SUBTLE}; color: {t.TEXT_DISABLED}; }}

QPushButton[role="primary"] {{ background: {t.BRAND_YELLOW}; border: {border}px solid {t.YELLOW_EDGE};
    min-height: {SIZE["primary_h"]}px; min-width: {SIZE["primary_min_w"] - 2 * (t.SPACE["lg"] - border)}px; }}
QPushButton[role="primary"]:hover {{ background: {t.YELLOW_HOVER}; }}
QPushButton[role="primary"]:pressed {{ background: {t.YELLOW_PRESS}; }}
QPushButton[role="primary"]:focus {{ border: {focus}px solid {t.FOCUS}; padding: 0 {t.SPACE["lg"] - focus}px; }}
QPushButton[role="primary"]:disabled {{ background: {t.SURFACE_PRESS}; border: {border}px solid {t.SURFACE_PRESS};
    color: {t.TEXT_DISABLED}; }}

QPushButton[role="text"] {{ background: transparent; border: {border}px solid transparent;
    border-radius: {RADIUS["step"]}px; padding: 0 {t.SPACE["xs"]}px; min-height: {SIZE["link_h"]}px;
    text-decoration: underline; }}
QPushButton[role="text"]:hover {{ background: {t.SURFACE_HOVER}; }}
QPushButton[role="text"]:pressed {{ background: {t.SURFACE_PRESS}; }}
QPushButton[role="text"]:focus {{ border: {focus}px solid {t.FOCUS}; padding: 0 {t.SPACE["xs"] - 1}px; }}
QPushButton[role="text"]:disabled {{ background: transparent; border-color: transparent; color: {t.TEXT_DISABLED}; }}

/* rail buttons and links (dark background) */
QPushButton[role="rail"] {{ background: transparent; color: {t.RAIL_TEXT}; border: {border}px solid {t.RAIL_EDGE};
    padding: 0 {t.SPACE["sm"] - border}px; min-height: {SIZE["rail_button_h"]}px; {_font("small")} font-weight: 600; }}
QPushButton[role="rail"]:hover {{ background: {t.RAIL_HOVER}; }}
QPushButton[role="rail"]:pressed {{ background: {t.RAIL_PRESS}; }}
QPushButton[role="rail"]:focus {{ border: {focus}px solid {t.BRAND_YELLOW}; padding: 0 {t.SPACE["sm"] - focus}px; }}
QPushButton[role="rail"]:disabled {{ background: transparent; color: {t.RAIL_MUTED}; border-color: {t.RAIL_HOVER}; }}
QPushButton[role="rail_link"] {{ background: transparent; color: {t.RAIL_MUTED}; border: {border}px solid transparent;
    border-radius: {RADIUS["step"]}px; padding: 0 {t.SPACE["sm"] - border}px; text-align: left;
    min-height: {SIZE["link_h"]}px; {_font("small")} font-weight: 400; }}
QPushButton[role="rail_link"]:hover {{ background: {t.RAIL_HOVER}; color: {t.RAIL_TEXT}; }}
QPushButton[role="rail_link"]:pressed {{ background: {t.RAIL_PRESS}; color: {t.RAIL_TEXT}; }}
QPushButton[role="rail_link"]:focus {{ border: {focus}px solid {t.BRAND_YELLOW}; padding: 0 {t.SPACE["sm"] - focus}px; }}
QPushButton[role="seg"] {{ background: transparent; color: {t.RAIL_MUTED}; border: {border}px solid {t.RAIL_EDGE};
    border-radius: 0; padding: 0 {t.SPACE["md"] - border}px; min-height: {SIZE["seg_h"]}px; {_font("small")} font-weight: 400; }}
QPushButton[role="seg"]:hover {{ background: {t.RAIL_HOVER}; color: {t.RAIL_TEXT}; }}
QPushButton[role="seg"]:checked {{ background: {t.RAIL_TEXT}; color: {t.INK}; border-color: {t.RAIL_TEXT}; font-weight: 600; }}
QPushButton[role="seg"]:focus {{ border: {focus}px solid {t.BRAND_YELLOW}; padding: 0 {t.SPACE["md"] - focus}px; }}
QPushButton[role="seg"]:disabled {{ color: {t.RAIL_EDGE}; border-color: {t.RAIL_HOVER}; background: transparent; }}
QPushButton[role="seg"]:checked:disabled {{ background: {t.RAIL_EDGE}; color: {t.RAIL_BG}; border-color: {t.RAIL_EDGE}; }}
QPushButton[role="seg"][position="first"] {{ border-top-left-radius: {r}px; border-bottom-left-radius: {r}px; }}
QPushButton[role="seg"][position="last"] {{ border-top-right-radius: {r}px; border-bottom-right-radius: {r}px; }}

/* status bar */
QStatusBar {{ background: {t.BG}; border-top: {border}px solid {t.BORDER_SUBTLE}; {_font("small")} }}
QStatusBar::item {{ border: none; }}
QStatusBar QLabel {{ {_font("small")} }}
QPushButton[role="status"] {{ background: transparent; border: {border}px solid transparent;
    border-radius: {RADIUS["step"]}px; padding: 0 {t.SPACE["sm"] - border}px; min-height: {SIZE["statusbar_h"] - 4}px; {_font("small")} }}
QPushButton[role="status"]:hover {{ background: {t.SURFACE_HOVER}; }}
QPushButton[role="status"]:pressed, QPushButton[role="status"]:checked {{ background: {t.SURFACE_PRESS}; }}
QPushButton[role="status"]:focus {{ border: {focus}px solid {t.FOCUS}; padding: 0 {t.SPACE["sm"] - focus}px; }}

/* fields and combo boxes */
QLineEdit, QComboBox {{ background: {t.SURFACE}; color: {t.INK}; border: {border}px solid {t.BORDER_INPUT};
    border-radius: {r}px; padding: 0 {t.SPACE["md"] - 2 - border}px; min-height: {SIZE["field_h"] - 2 * border}px;
    selection-background-color: {t.SELECTION_BG}; selection-color: {t.INK}; {_font("body")} }}
QLineEdit[role="mono"] {{ font-family: {mono_families}; font-size: {TYPE["mono"].px}px; }}
QLineEdit:hover, QComboBox:hover {{ border-color: {t.INK}; }}
QLineEdit:focus, QComboBox:focus {{ border: {focus}px solid {t.FOCUS}; padding: 0 {t.SPACE["md"] - 2 - focus}px; }}
QLineEdit[error="true"], QComboBox[error="true"] {{ border-color: {t.ERROR}; }}
QLineEdit[error="true"]:focus, QComboBox[error="true"]:focus {{ border-color: {t.ERROR}; }}
/* path field (PathField): painted by hand unless focused; QSS only styles the focused edit */
QLineEdit[role="path"] {{ background: transparent; color: {t.TEXT_MUTED}; border: {border}px solid transparent;
    border-radius: {RADIUS["path"]}px; padding: 0 {t.SPACE["xs"]}px; {_font("small")} }}
QLineEdit[role="path"]:hover {{ border-color: transparent; }}
QLineEdit[role="path"]:focus {{ background: {t.SURFACE}; color: {t.INK}; border: {focus}px solid {t.FOCUS};
    padding: 0 {t.SPACE["xs"] - 1}px; }}
QLineEdit[role="path"][error="true"]:focus {{ border-color: {t.ERROR}; }}
QLineEdit:disabled, QComboBox:disabled {{ background: {t.BG}; color: {t.TEXT_MUTED}; border-color: {t.BORDER_SUBTLE}; }}
QLineEdit:read-only {{ background: {t.BG}; color: {t.TEXT_MUTED}; border-color: {t.BORDER_SUBTLE}; }}
QComboBox::drop-down {{ border: none; width: {SIZE["field_h"] - 8}px; }}
QComboBox::down-arrow {{ image: url({arrow}); width: {SIZE["icon"]}px; height: {SIZE["icon"]}px; }}
QComboBox::down-arrow:disabled {{ image: url({arrow_disabled}); }}
QComboBox QAbstractItemView {{ background: {t.SURFACE}; border: {border}px solid {t.BORDER_INPUT}; outline: 0;
    selection-background-color: {t.SELECTION_BG}; selection-color: {t.INK}; }}

/* banner */
QFrame#Banner {{ border: {border}px solid {t.BORDER_SUBTLE}; border-radius: {RADIUS["banner"]}px; background: {t.SURFACE}; }}
QFrame#Banner[kind="warning"] {{ background: {t.WARNING_BG}; border-color: {t.WARNING_EDGE}; }}
QFrame#Banner[kind="error"] {{ background: {t.ERROR_BG}; border-color: {t.ERROR_EDGE}; }}
QFrame#Banner QLabel {{ background: transparent; }}
QFrame#Banner[kind="warning"] QLabel[role="title"] {{ color: {t.WARNING}; {_font("section")} font-weight: 700; }}
QFrame#Banner[kind="error"] QLabel[role="title"] {{ color: {t.ERROR}; {_font("section")} font-weight: 700; }}
QFrame#Banner QPushButton[role="text"] {{ min-height: {SIZE["banner_link_h"]}px; }}
QFrame#Banner QPlainTextEdit {{ background: {t.SURFACE}; border: {border}px solid {t.BORDER_SUBTLE}; }}

#LogPanel {{ background: {t.BG}; border-top: {border}px solid {t.BORDER_SUBTLE}; }}

/* rail */
QFrame#Rail {{ background: {t.RAIL_BG}; }}
QFrame#Rail QLabel {{ color: {t.RAIL_TEXT}; background: transparent; {_font("small")} }}
QFrame#Rail QLabel[role="section"] {{ color: {t.RAIL_MUTED}; {_font("small")} font-weight: 600; }}
QFrame#Rail QLabel[role="muted"] {{ color: {t.RAIL_MUTED}; }}
QFrame#Rail QLabel[role="warning"], QFrame#Rail QLabel[role="error"] {{ color: {t.RAIL_TEXT}; }}
QFrame#Rail QFrame[role="divider"] {{ background: {t.RAIL_HOVER}; max-height: {border}px; min-height: {border}px; border: none; }}
QFrame[role="divider"] {{ background: {t.BORDER_SUBTLE}; max-height: {border}px; min-height: {border}px; border: none; }}

/* scroll bars */
QScrollBar:vertical {{ background: transparent; width: {SIZE["scrollbar_w"]}px; margin: 0; }}
QScrollBar:horizontal {{ background: transparent; height: {SIZE["scrollbar_w"]}px; margin: 0; }}
QScrollBar::handle {{ background: {t.BORDER_INPUT}; border-radius: {SIZE["scrollbar_w"] // 2}px; }}
QScrollBar::handle:vertical {{ min-height: {SIZE["scrollbar_min_h"]}px; }}
QScrollBar::handle:horizontal {{ min-width: {SIZE["scrollbar_min_h"]}px; }}
QScrollBar::handle:hover {{ background: {t.TEXT_MUTED}; }}
QScrollBar::add-line, QScrollBar::sub-line {{ width: 0; height: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}
QScrollArea {{ border: none; background: transparent; }}

/* text areas (log, documents) */
QPlainTextEdit, QTextBrowser, QTextEdit {{ background: {t.SURFACE}; color: {t.INK};
    border: {border}px solid {t.BORDER_SUBTLE}; selection-background-color: {t.SELECTION_BG}; selection-color: {t.INK}; }}
QLabel {{ selection-background-color: {t.SELECTION_BG}; selection-color: {t.INK}; }}

/* tables */
QTableView {{ background: {t.SURFACE}; border: {border}px solid {t.BORDER_SUBTLE}; gridline-color: {t.BORDER_SUBTLE};
    selection-background-color: {t.SELECTION_BG}; selection-color: {t.INK}; outline: 0; }}
QTableView::item {{ padding: 0 {t.SPACE["sm"]}px; }}
QTableView::item:hover {{ background: {t.SURFACE_HOVER}; }}
QTableView::item:selected {{ background: {t.SELECTION_BG}; color: {t.INK}; }}
QTableView[role="results"]::item {{ border-bottom: {border}px solid {t.BORDER_SUBTLE}; }}
QHeaderView::section {{ background: {t.BG}; color: {t.TEXT_MUTED}; border: none;
    border-bottom: {border}px solid {t.BORDER_SUBTLE}; padding: 0 {t.SPACE["sm"]}px; min-height: {SIZE["table_row_h"]}px; {_font("section")} }}
QHeaderView::section:hover {{ color: {t.INK}; }}
QHeaderView::up-arrow {{ image: url({sort_up}); width: {SIZE["icon"]}px; height: {SIZE["icon"]}px; }}
QHeaderView::down-arrow {{ image: url({sort_down}); width: {SIZE["icon"]}px; height: {SIZE["icon"]}px; }}

/* tab bar */
QFrame#TabRow {{ background: transparent; border: none; border-bottom: {border}px solid {t.BORDER_SUBTLE}; }}
QTabBar {{ background: transparent; }}
QTabBar::tab {{ color: {t.TEXT_MUTED}; padding: 0 {t.SPACE["md"]}px; min-height: {SIZE["tab_h"] - 3}px;
    min-width: {SIZE["tab_min_w"]}px;
    border-bottom: 2px solid transparent; {_font("body")} }}
QTabBar::tab:hover {{ color: {t.INK}; }}
QTabBar::tab:selected {{ color: {t.INK}; border-bottom: 2px solid {t.INK}; font-weight: 600; }}
QTabBar::tab:disabled {{ color: {t.TEXT_DISABLED}; }}
QTabBar::tab:focus {{ border: {focus}px solid {t.FOCUS}; border-radius: {RADIUS["step"]}px; }}

/* progress bar */
QProgressBar {{ background: {t.PROGRESS_TRACK}; border: none; max-height: {SIZE["progress_h"]}px;
    min-height: {SIZE["progress_h"]}px; text-align: center; color: transparent; }}
QProgressBar::chunk {{ background: {t.PROGRESS_FILL}; }}
"""


def apply_theme(app: QApplication) -> None:
    """套用字型與樣式表 (啟動時呼叫一次)"""
    app.setStyle("Fusion")  # 跨平台一致的底層繪製; 外觀完全由 QSS 決定
    app.setFont(ui_font())
    app.setStyleSheet(build_qss())
