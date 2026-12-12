"""主題: 由 tokens 組出整個應用程式的 QSS、調色盤、預設字型與動效常數 (深色)

Theme: builds the dark application stylesheet and palette from the design tokens, sets the
default font, and holds the easing curves and the "animations disabled by the system" check.

元件用動態屬性讓 QSS 區分樣式: role (按鈕與標籤的角色)、kind (橫幅)、error (欄位),
見 widgets.py。QSS 不支援行高, TYPE 的 line 只在自繪與 QLabel 排版時參考。
"""

import ctypes
from pathlib import Path
import sys
import tempfile

from PySide6.QtCore import QEasingCurve, QPointF, Qt
from PySide6.QtGui import QColor, QFont, QPalette, QTransform
from PySide6.QtWidgets import QApplication

from src.ui import icons, tokens
from src.ui.tokens import MONO_FAMILIES, RADIUS, SIZE, TYPE, UI_FAMILIES

# --- 動效 ---


def bezier(x1: float, y1: float, x2: float, y2: float) -> QEasingCurve:
    """CSS 風格的三次貝茲曲線 (起點 0,0 終點 1,1)"""
    curve = QEasingCurve(QEasingCurve.Type.BezierSpline)
    curve.addCubicBezierSegment(QPointF(x1, y1), QPointF(x2, y2), QPointF(1, 1))
    return curve


OUT_CUBIC = QEasingCurve(QEasingCurve.Type.OutCubic)  # 換句、換神情、選單、Log 開合、進度
IN_OUT_SINE = QEasingCurve(QEasingCurve.Type.InOutSine)  # 光暈呼吸
LINEAR = QEasingCurve(QEasingCurve.Type.Linear)  # 按鈕 hover 換色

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

ALLOWED_WEIGHTS = (400, 700)  # 正黑體只有 Regular 與 Bold


def ui_font() -> QFont:
    """預設介面字型 (body 字級)"""
    font = QFont()
    font.setFamilies(UI_FAMILIES)
    font.setPixelSize(TYPE["body"].px)
    return font


def font(role: str) -> QFont:
    """依字級角色 (tokens.TYPE) 建立字型, 供自繪元件使用"""
    style = TYPE[role]
    return font_px(style.px, style.weight)


def font_px(px: int, weight: int = 400, mono: bool = False) -> QFont:
    """依像素大小與粗細建立字型 (自繪元件、paint.py 用); mono=True 用等寬字型"""
    if weight not in ALLOWED_WEIGHTS:
        raise ValueError(f"font weight {weight} not allowed; use one of {ALLOWED_WEIGHTS}")
    result = QFont()
    result.setFamilies(MONO_FAMILIES if mono else UI_FAMILIES)
    result.setPixelSize(px)
    result.setWeight(QFont.Weight(weight))
    return result


def mono_font() -> QFont:
    """等寬字型 (log、原文、Primer 序列)"""
    font = QFont()
    font.setFamilies(MONO_FAMILIES)
    font.setPixelSize(TYPE["mono"].px)
    font.setStyleHint(QFont.StyleHint.Monospace)
    return font


# --- QSS ---


def _font(role: str) -> str:
    style = TYPE[role]
    return f"font-size: {style.px}px; font-weight: {style.weight};"


def _rotated_arrow(name: str, color: str, angle: int) -> str:
    """QSS 的 image 只吃檔案: 由 chevron 圖示旋轉後存到暫存資料夾, 回傳路徑"""
    folder = Path(tempfile.gettempdir()) / "trim2sort_ui"
    folder.mkdir(parents=True, exist_ok=True)
    target = folder / f"{name}.png"
    pm = icons.pixmap("chev_r", color, SIZE["icon"]).transformed(
        QTransform().rotate(angle), Qt.TransformationMode.SmoothTransformation
    )
    pm.save(str(target), "PNG")
    return target.as_posix()


def build_palette() -> QPalette:
    """沒有 QSS 規則的元件 (原生對話框、未樣式化的控制項) 也要是深色的"""
    palette = QPalette()
    roles = {
        QPalette.ColorRole.Window: tokens.BG,
        QPalette.ColorRole.WindowText: tokens.INK,
        QPalette.ColorRole.Base: tokens.PANEL,
        QPalette.ColorRole.AlternateBase: tokens.PANEL,
        QPalette.ColorRole.Text: tokens.INK,
        QPalette.ColorRole.Button: tokens.RAISED,
        QPalette.ColorRole.ButtonText: tokens.INK,
        QPalette.ColorRole.BrightText: tokens.INK,
        QPalette.ColorRole.ToolTipBase: tokens.RAISED,
        QPalette.ColorRole.ToolTipText: tokens.INK,
        QPalette.ColorRole.PlaceholderText: tokens.TEXT_FAINT,
        QPalette.ColorRole.Highlight: tokens.SELECTION,
        QPalette.ColorRole.HighlightedText: tokens.INK,
        QPalette.ColorRole.Link: tokens.INK,
        QPalette.ColorRole.LinkVisited: tokens.TEXT_MUTED,
    }
    for role, value in roles.items():
        palette.setColor(role, QColor(value))
    for role in (
        QPalette.ColorRole.WindowText,
        QPalette.ColorRole.Text,
        QPalette.ColorRole.ButtonText,
    ):
        palette.setColor(QPalette.ColorGroup.Disabled, role, QColor(tokens.TEXT_DISABLED))
    return palette


def build_qss() -> str:
    """整個應用程式的樣式表"""
    t = tokens
    border = SIZE["border"]
    focus = SIZE["focus_border"]
    r = RADIUS["button"]
    arrow = _rotated_arrow("arrow_down_ink", t.INK, 90)
    arrow_disabled = _rotated_arrow("arrow_down_disabled", t.TEXT_DISABLED, 90)
    sort_up = _rotated_arrow("sort_up", t.TEXT_MUTED, 270)
    sort_down = _rotated_arrow("sort_down", t.TEXT_MUTED, 90)
    mono_families = ", ".join(f'"{name}"' for name in MONO_FAMILIES)
    handle = SIZE["scrollbar_w"] - 2 * SIZE["scrollbar_inset"]
    inset = SIZE["scrollbar_inset"]
    return f"""
QWidget {{ color: {t.INK}; }}
QMainWindow {{ background: {t.BG}; }}
QDialog, QMessageBox {{ background: {t.RAISED}; }}
QDialog#SettingsDialog {{ background: transparent; }}
#WorkArea {{ background: {t.BG}; }}
QToolTip {{ background: {t.RAISED}; color: {t.INK}; border: {border}px solid {t.CONTROL_EDGE};
    padding: {t.SPACE["xs"]}px {t.SPACE["sm"]}px; {_font("meta")} }}

/* label roles */
QLabel[role="section"] {{ color: {t.TEXT_FAINT}; {_font("section")} }}
QLabel[role="muted"] {{ color: {t.TEXT_MUTED}; }}
QLabel[role="meta"] {{ color: {t.TEXT_MUTED}; {_font("meta")} }}
QLabel[role="ok"] {{ color: {t.SUCCESS}; {_font("feedback")} }}
QLabel[role="warning"] {{ color: {t.WARNING}; {_font("feedback")} }}
QLabel[role="error"] {{ color: {t.ERROR}; {_font("feedback")} }}
QLabel[role="title"] {{ {_font("panel_title")} }}

/* buttons (dialogs, message boxes): no role means secondary */
QPushButton {{ background: {t.RAISED}; color: {t.INK}; border: {border}px solid {t.CONTROL_EDGE};
    border-radius: {r}px; padding: 0 {SIZE["btn_pad"] - border}px; min-height: {SIZE["btn_h"] - 2 * border}px;
    min-width: {SIZE["btn_secondary_min_w"] - 2 * SIZE["btn_pad"]}px; {_font("button")} }}
QPushButton:default {{ background: {t.BRAND_YELLOW}; border-color: {t.BRAND_YELLOW}; color: {t.ON_YELLOW};
    {_font("button_primary")} }}
QPushButton:hover {{ background: {t.CONTROL_HOVER}; }}
QPushButton:default:hover {{ background: {t.YELLOW_HOVER}; }}
QPushButton:pressed {{ background: {t.CONTROL_PRESS}; }}
QPushButton:default:pressed {{ background: {t.YELLOW_PRESS}; }}
QPushButton:focus {{ border: {focus}px solid {t.INK}; padding: 0 {SIZE["btn_pad"] - focus}px; }}
QPushButton:disabled {{ background: {t.RAISED}; border-color: {t.CONTROL_EDGE}; color: {t.TEXT_DISABLED}; }}
QPushButton[role="primary"] {{ background: {t.BRAND_YELLOW}; border-color: {t.BRAND_YELLOW}; color: {t.ON_YELLOW};
    min-width: {SIZE["primary_min_w"] - 2 * SIZE["btn_primary_pad"]}px; {_font("button_primary")} }}
QPushButton[role="primary"]:hover {{ background: {t.YELLOW_HOVER}; }}
QPushButton[role="primary"]:pressed {{ background: {t.YELLOW_PRESS}; }}
QPushButton[role="primary"]:disabled {{ background: {t.RAISED}; border-color: {t.RAISED}; color: {t.TEXT_DISABLED}; }}
QPushButton[role="text"] {{ background: transparent; border: {border}px solid transparent; min-width: 0;
    border-radius: {RADIUS["small"]}px; padding: 0 {t.SPACE["xs"]}px; min-height: {SIZE["link_h"]}px;
    text-decoration: underline; }}
QPushButton[role="text"]:hover {{ background: {t.CONTROL_HOVER}; }}
QPushButton[role="text"]:pressed {{ background: {t.CONTROL_PRESS}; }}
QPushButton[role="text"]:disabled {{ background: transparent; border-color: transparent; color: {t.TEXT_DISABLED}; }}

/* fields and combo boxes */
QLineEdit, QComboBox {{ background: {t.PANEL}; color: {t.INK}; border: {border}px solid {t.CONTROL_EDGE};
    border-radius: {r}px; padding: 0 {t.SPACE["md"] - 2 - border}px; min-height: {SIZE["field_h"] - 2 * border}px;
    selection-background-color: {t.SELECTION}; selection-color: {t.INK}; {_font("body")} }}
QLineEdit[role="mono"] {{ font-family: {mono_families}; font-size: {TYPE["mono"].px}px; }}
QLineEdit:hover, QComboBox:hover {{ border-color: {t.INPUT_EDGE}; }}
QLineEdit:focus, QComboBox:focus {{ border: {focus}px solid {t.INK}; padding: 0 {t.SPACE["md"] - 2 - focus}px; }}
QLineEdit[error="true"], QComboBox[error="true"] {{ border-color: {t.ERROR}; }}
QLineEdit[error="true"]:focus, QComboBox[error="true"]:focus {{ border-color: {t.ERROR}; }}
/* path field (PathField): painted by hand unless focused; QSS only styles the focused edit */
QLineEdit[role="path"] {{ background: transparent; color: {t.TEXT_MUTED}; border: {border}px solid transparent;
    border-radius: {RADIUS["path"]}px; padding: 0 {t.SPACE["xs"]}px; {_font("meta")} }}
QLineEdit[role="path"]:hover {{ border-color: transparent; }}
QLineEdit[role="path"]:focus {{ background: {t.PANEL}; color: {t.INK}; border: {focus}px solid {t.INK};
    padding: 0 {t.SPACE["xs"] - 1}px; }}
QLineEdit[role="path"][error="true"]:focus {{ border-color: {t.ERROR}; }}
QLineEdit:disabled, QComboBox:disabled {{ background: {t.BG}; color: {t.TEXT_DISABLED}; border-color: {t.EDGE}; }}
QLineEdit:read-only {{ background: {t.BG}; color: {t.TEXT_MUTED}; border-color: {t.EDGE}; }}
QLineEdit[plain="true"] {{ background: transparent; border: none; padding: 0; color: {t.INK}; }}
QComboBox::drop-down {{ border: none; width: {SIZE["field_h"] - 8}px; }}
QComboBox::down-arrow {{ image: url({arrow}); width: {SIZE["icon"]}px; height: {SIZE["icon"]}px; }}
QComboBox::down-arrow:disabled {{ image: url({arrow_disabled}); }}
QComboBox QAbstractItemView {{ background: {t.RAISED}; color: {t.INK}; border: {border}px solid {t.MENU_EDGE};
    outline: 0; selection-background-color: {t.MENU_HOVER}; selection-color: {t.INK}; }}

/* banner */
QFrame#Banner {{ border: {border}px solid {t.EDGE}; border-radius: {RADIUS["banner"]}px; background: {t.PANEL}; }}
QFrame#Banner[kind="warning"] {{ background: {t.WARNING_BG}; border-color: {t.WARNING_EDGE}; }}
QFrame#Banner[kind="error"] {{ background: {t.ERROR_BG}; border-color: {t.ERROR_EDGE}; }}
QFrame#Banner QLabel {{ background: transparent; border: none; }}
QFrame#Banner[kind="warning"] QLabel[role="title"] {{ color: {t.WARNING}; {_font("body")} font-weight: 700; }}
QFrame#Banner[kind="error"] QLabel[role="title"] {{ color: {t.ERROR}; {_font("body")} font-weight: 700; }}
QFrame#Banner QPlainTextEdit {{ background: {t.LOG_BG}; border: {border}px solid {t.EDGE}; padding: {t.SPACE["xs"]}px {t.SPACE["sm"]}px; }}

/* sidebar */
QFrame#Rail {{ background: {t.SIDEBAR}; border: none; border-right: {border}px solid {t.EDGE}; }}
QFrame#Rail QLabel {{ background: transparent; }}

/* log panel */
#LogPanel {{ background: {t.BG}; border-top: {border}px solid {t.EDGE}; }}
#LogPanel QLabel[role="title"] {{ {_font("body")} font-weight: 700; }}
#LogPanel QPlainTextEdit {{ background: {t.LOG_BG}; border: {border}px solid {t.EDGE}; border-radius: {RADIUS["panel"]}px;
    padding: {t.SPACE["xs"]}px {t.SPACE["sm"]}px; }}

/* scroll bars */
QScrollBar:vertical {{ background: transparent; width: {SIZE["scrollbar_w"]}px; margin: 0; }}
QScrollBar:horizontal {{ background: transparent; height: {SIZE["scrollbar_w"]}px; margin: 0; }}
QScrollBar::handle {{ background: {t.CONTROL_EDGE}; border-radius: {handle / 2}px; }}
QScrollBar::handle:vertical {{ min-height: {SIZE["scrollbar_min_h"]}px; margin: 0 {inset}px; }}
QScrollBar::handle:horizontal {{ min-width: {SIZE["scrollbar_min_h"]}px; margin: {inset}px 0; }}
QScrollBar::handle:hover {{ background: {t.TEXT_FAINT}; }}
QScrollBar::add-line, QScrollBar::sub-line {{ width: 0; height: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}
QScrollArea {{ border: none; background: transparent; }}

/* text areas (log, documents) */
QPlainTextEdit, QTextBrowser, QTextEdit {{ background: {t.LOG_BG}; color: {t.INK};
    border: {border}px solid {t.EDGE}; selection-background-color: {t.SELECTION}; selection-color: {t.INK}; }}
QLabel {{ selection-background-color: {t.SELECTION}; selection-color: {t.INK}; }}

/* tables */
QTableView {{ background: {t.PANEL}; border: {border}px solid {t.EDGE}; gridline-color: {t.SEP};
    selection-background-color: {t.SELECTION}; selection-color: {t.INK}; outline: 0; }}
QTableView::item {{ padding: 0 {t.SPACE["sm"]}px; }}
QTableView::item:hover {{ background: {t.ROW_HOVER}; }}
QTableView::item:selected {{ background: {t.SELECTION}; color: {t.INK}; }}
/* results table (results_view.py): cells, header and the rounded frame are painted by hand; only the viewport background and no border come from here */
QTableView[role="results"] {{ background: {t.PANEL}; border: none; }}
QTableView[role="results"]::item {{ padding: 0; }}
QTableView[role="results"]::item:hover {{ background: transparent; }}
QHeaderView::section {{ background: {t.PANEL}; color: {t.TEXT_FAINT}; border: none;
    border-bottom: {border}px solid {t.SEP}; padding: 0 {t.SPACE["sm"]}px; {_font("table_head")} }}
QHeaderView::section:hover {{ color: {t.INK}; }}
QHeaderView::up-arrow {{ image: url({sort_up}); width: {SIZE["icon"]}px; height: {SIZE["icon"]}px; }}
QHeaderView::down-arrow {{ image: url({sort_down}); width: {SIZE["icon"]}px; height: {SIZE["icon"]}px; }}
"""


def apply_theme(app: QApplication) -> None:
    """套用字型、調色盤與樣式表 (啟動時呼叫一次)"""
    app.setStyle("Fusion")  # 跨平台一致的底層繪製; 外觀完全由 QSS 決定
    app.setFont(ui_font())
    app.setPalette(build_palette())
    app.setStyleSheet(build_qss())
