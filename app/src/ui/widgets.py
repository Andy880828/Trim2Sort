"""共用元件: 自繪按鈕、圖示鈕、路徑欄、橫幅、面板、彈出選單、短暫提示

Shared widgets. Look and feel comes from theme.py's QSS through dynamic properties
(role / kind / error); this file only sets the properties and the behavior.
"""

from dataclasses import dataclass
from enum import StrEnum
from itertools import pairwise
import math
import time
from typing import TYPE_CHECKING

from PySide6.QtCore import (
    QDir,
    QEvent,
    QMimeData,
    QPoint,
    QPointF,
    QRect,
    QRectF,
    QSize,
    Qt,
    QTimer,
    QUrl,
    QVariantAnimation,
    Signal,
)
from PySide6.QtGui import (
    QColor,
    QDesktopServices,
    QDragEnterEvent,
    QDropEvent,
    QEnterEvent,
    QFocusEvent,
    QFontMetrics,
    QFontMetricsF,
    QHideEvent,
    QKeyEvent,
    QMouseEvent,
    QPainter,
    QPaintEvent,
    QPen,
    QPixmap,
    QResizeEvent,
)
from PySide6.QtWidgets import (
    QAbstractButton,
    QFrame,
    QGraphicsOpacityEffect,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QScrollArea,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
)

from src.ui import icons, paint, theme, tokens
from src.ui.help_cards import CARDS as HELP_CARDS
from src.ui.paint import text_width
from src.ui.tokens import RADIUS, SIZE, SPACE, TYPE
from src.utils.i18n import tr

if TYPE_CHECKING:
    from collections.abc import Callable

# 橫幅種類 → 圖示與標題顏色 (唯一決定點)
BANNER_COLORS = {"warning": tokens.WARNING, "error": tokens.ERROR}


def set_prop(widget: QWidget, name: str, value: object) -> None:
    """設定動態屬性並讓 QSS 重新套用 (屬性改變後 Qt 不會自動重算樣式)"""
    widget.setProperty(name, value)
    style = widget.style()
    style.unpolish(widget)
    style.polish(widget)
    widget.update()


def set_role(widget: QWidget, role: str) -> None:
    """設定標籤 / 按鈕的樣式角色 (見 theme.build_qss)"""
    set_prop(widget, "role", role)


def chain_tab_order(chain: list[QWidget]) -> None:
    """依序串起 Tab 順序

    還不在同一個視窗的那一段先略過: Qt 會拒絕並印出警告 (頁面的表單與底部動作列是分開掛進外殼的),
    外殼把兩者都掛好後會再呼叫一次頁面的 setup_tab_order()。
    """
    for first, second in pairwise(chain):
        if first.window() is second.window():
            QWidget.setTabOrder(first, second)


def open_url(url: QUrl) -> bool:
    """用系統預設程式開啟網址或檔案 (測試會換掉這個函式, 不會真的開啟)

    說明視窗與說明卡片的連結共用這一個; 跨平台的差異由 Qt 處理。
    """
    return QDesktopServices.openUrl(url)


def label(text: str, role: str | None = None, wrap: bool = False) -> QLabel:
    """建立標籤; text 呼叫端已翻譯"""
    widget = QLabel(text)
    if role:
        set_role(widget, role)
    widget.setWordWrap(wrap)
    return widget


def fit_wrapped_height(note: QLabel, width: int) -> None:
    """折行標籤固定成這個寬度下的高度 (外層版面不做 height-for-width, 不固定第二行起會被下方元件蓋住)

    空標籤的 heightForWidth 回 -1 (沒有內容就沒有「高度隨寬度」); 此時不動高度, 否則
    setFixedHeight(-1) 會讓 Qt 每次都在 Log 印出 Negative sizes 警告。
    """
    if width <= 0 or not note.wordWrap():
        return
    height = note.heightForWidth(width)
    if height >= 0 and note.minimumHeight() != height:
        note.setFixedHeight(height)


def divider() -> QFrame:
    """1px 分隔線 (顏色依所在區域由 QSS 決定)"""
    line = QFrame()
    line.setProperty("role", "divider")
    line.setFrameShape(QFrame.Shape.NoFrame)
    return line


# --- 按鈕 (自繪) ---


class ButtonKind(StrEnum):
    """按鈕種類"""

    PRIMARY = "primary"  # 黃底, 高 30, 寬 >= 112
    SECONDARY = "secondary"  # RAISED 底、框, 高 30
    SMALL = "small"  # RAISED 底、框, 高 28 (列內的「選擇」)
    GHOST = "ghost"  # 透明, 圖示 + 文字 (Log、複製路徑)
    LINK = "link"  # 底線文字 (詳細、清單)


_BUTTON_FONT = {
    ButtonKind.PRIMARY: "button_primary",
    ButtonKind.SECONDARY: "button",
    ButtonKind.SMALL: "button_small",
    ButtonKind.GHOST: "button",
    ButtonKind.LINK: "button",
}


def _focus_ring(painter: QPainter, rect: QRectF, radius: float) -> None:
    """焦點框: 2px INK 色, 畫在元件邊緣內側 (外擴 2px 會被父元件裁掉)"""
    half = SIZE["focus_border"] / 2
    painter.setPen(QPen(QColor(tokens.INK), SIZE["focus_border"]))
    painter.setBrush(Qt.BrushStyle.NoBrush)
    painter.drawRoundedRect(rect.adjusted(half, half, -half, -half), radius, radius)


def section_label(text: str) -> QLabel:
    """區段標題 (12/400 faint, 高 16)"""
    widget = QLabel(text)
    set_role(widget, "section")
    widget.setFixedHeight(SIZE["section_h"])
    return widget


class SectionHeader(QWidget):
    """區段標題列: 標題在左; 有 help_id 時標題右側放說明「?」(點開說明卡片), 高度與 section_label 相同

    「?」只佔標題右側的空位 (標題列高度不變、標題位置不動)。
    """

    def __init__(
        self, text: str, help_id: str | None = None, parent: QWidget | None = None
    ) -> None:
        super().__init__(parent)
        self.setFixedHeight(SIZE["section_h"])
        self.trailing = QHBoxLayout(self)
        self.trailing.setContentsMargins(0, 0, 0, 0)
        self.trailing.setSpacing(SPACE["xs"])
        self.title = section_label(text)
        self.trailing.addWidget(self.title)
        self.help_button: HelpButton | None = None
        if help_id is not None:
            self.help_button = HelpButton(help_id)
            self.help_button.region = self.region_rect
            self.trailing.addWidget(self.help_button)
        self.trailing.addStretch(1)

    def region_rect(self) -> QRect:
        """這個「?」說明的區塊 (全域座標): 標題列加上同一個版面裡緊接在下面的元件 (面板、卡片)"""
        rect = QRect(self.mapToGlobal(QPoint(0, 0)), self.size())
        parent = self.parentWidget()
        host = parent.layout() if parent is not None else None
        if host is None:
            return rect
        seen = False
        for i in range(host.count()):
            item = host.itemAt(i)
            widget = item.widget() if item is not None else None
            if widget is self:
                seen = True
            elif seen and widget is not None:
                if widget.isVisibleTo(self.window()):
                    rect = rect.united(QRect(widget.mapToGlobal(QPoint(0, 0)), widget.size()))
                break
        return rect


class Button(QAbstractButton):
    """按鈕: 主要 / 次要 / 小 / ghost / 連結; 外觀全部自繪, 顏色只讀 tokens

    主要按鈕 hover 換色用 100ms 線性插值; 其餘狀態直接切換。
    只有鍵盤 Tab 會停在按鈕上 (滑鼠點過不留焦點框)。
    """

    def __init__(
        self,
        text: str,
        kind: ButtonKind = ButtonKind.SECONDARY,
        icon_name: str | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.kind = ButtonKind(kind)
        self.on_raised = (
            False  # 放在 RAISED 底的容器 (對話框) 上: 停用的主要按鈕要換底色才看得出外形
        )
        self.icon_name = icon_name
        self.setText(text)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)
        self._fill = QColor(tokens.BRAND_YELLOW)
        self._anim = QVariantAnimation(self)
        self._anim.setEasingCurve(theme.LINEAR)
        self._anim.valueChanged.connect(self._on_fade)
        policy = QSizePolicy.Policy.Fixed
        self.setSizePolicy(policy, policy)

    # --- 尺寸 ---

    def _style(self) -> tokens.TypeStyle:
        return tokens.TYPE[_BUTTON_FONT[self.kind]]

    def _text_w(self) -> float:
        style = self._style()
        return text_width(self.text(), style.px, style.weight)

    def _icon_w(self) -> int:
        return SIZE["icon"] + SIZE["ghost_gap"] if self.icon_name else 0

    def sizeHint(self) -> QSize:
        text_w = self._text_w()
        match self.kind:
            case ButtonKind.PRIMARY:
                w, h = (
                    max(SIZE["primary_min_w"], text_w + 2 * SIZE["btn_primary_pad"]),
                    SIZE["btn_h"],
                )
            case ButtonKind.SECONDARY:
                w = max(SIZE["btn_secondary_min_w"], text_w + self._icon_w() + 2 * SIZE["btn_pad"])
                h = SIZE["btn_h"]
            case ButtonKind.SMALL:
                w, h = text_w + 2 * SIZE["btn_pad"], SIZE["btn_small_h"]
            case ButtonKind.GHOST:
                w, h = text_w + self._icon_w() + 2 * SIZE["ghost_pad"], SIZE["btn_h"]
            case _:
                w, h = text_w, SIZE["link_h"]
        return QSize(math.ceil(w), h)

    def minimumSizeHint(self) -> QSize:
        return self.sizeHint()

    # --- 狀態與色彩 ---

    def _target_fill(self) -> str:
        if self.kind == ButtonKind.PRIMARY:
            if not self.isEnabled():
                return tokens.DISABLED_FILL_ON_RAISED if self.on_raised else tokens.RAISED
            if self.isDown():
                return tokens.YELLOW_PRESS
            return tokens.YELLOW_HOVER if self.underMouse() else tokens.BRAND_YELLOW
        if self.kind == ButtonKind.LINK or not self.isEnabled():
            return tokens.RAISED if self.kind in (ButtonKind.SECONDARY, ButtonKind.SMALL) else ""
        if self.isDown():
            return tokens.CONTROL_PRESS
        if self.underMouse():
            return tokens.CONTROL_HOVER if self.kind != ButtonKind.GHOST else tokens.RAISED
        return tokens.RAISED if self.kind in (ButtonKind.SECONDARY, ButtonKind.SMALL) else ""

    def _fade_to(self, target: str) -> None:
        ms = theme.motion_ms("hover")
        self._anim.stop()
        if ms == 0 or not self.isEnabled():
            self._fill = QColor(target)
            self.update()
            return
        self._anim.setDuration(ms)
        self._anim.setStartValue(self._fill)
        self._anim.setEndValue(QColor(target))
        self._anim.start()

    def _on_fade(self, value: object) -> None:
        if isinstance(value, QColor):
            self._fill = value
            self.update()

    @property
    def fading(self) -> bool:
        """是否正在做 hover 換色 (主要按鈕)"""
        return self._anim.state() == QVariantAnimation.State.Running

    def enterEvent(self, event: QEnterEvent) -> None:
        if self.kind == ButtonKind.PRIMARY:
            self._fade_to(tokens.YELLOW_HOVER)
        super().enterEvent(event)

    def leaveEvent(self, event: QEvent) -> None:
        if self.kind == ButtonKind.PRIMARY:
            self._fade_to(tokens.BRAND_YELLOW)
        super().leaveEvent(event)

    def mousePressEvent(self, event: QMouseEvent) -> None:
        self._anim.stop()
        self._fill = QColor(tokens.YELLOW_PRESS)
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        super().mouseReleaseEvent(event)
        if self.kind == ButtonKind.PRIMARY:
            self._fill = QColor(tokens.YELLOW_HOVER if self.underMouse() else tokens.BRAND_YELLOW)
            self.update()

    def changeEvent(self, event: QEvent) -> None:
        if event.type() == QEvent.Type.EnabledChange:
            self._anim.stop()
            self._fill = QColor(self._target_fill() or tokens.BRAND_YELLOW)
        super().changeEvent(event)

    # --- 繪製 ---

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = QRectF(self.rect())
        enabled = self.isEnabled()
        kind = self.kind
        radius = RADIUS["small"] if kind == ButtonKind.SMALL else RADIUS["button"]
        if kind == ButtonKind.PRIMARY:
            fill = self._fill if self.fading or self.isDown() else QColor(self._target_fill())
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(fill)
            painter.drawRoundedRect(rect, radius, radius)
        elif kind in (ButtonKind.SECONDARY, ButtonKind.SMALL):
            painter.setPen(QPen(QColor(tokens.CONTROL_EDGE), 1))
            painter.setBrush(QColor(self._target_fill()))
            painter.drawRoundedRect(rect.adjusted(0.5, 0.5, -0.5, -0.5), radius, radius)
        elif kind == ButtonKind.GHOST and (fill_hex := self._target_fill()):
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(fill_hex))
            painter.drawRoundedRect(rect, radius, radius)
        if kind == ButtonKind.PRIMARY:
            fg = tokens.ON_YELLOW if enabled else tokens.TEXT_DISABLED
        elif kind == ButtonKind.GHOST:
            fg = tokens.TEXT_MUTED if enabled else tokens.TEXT_DISABLED
        else:
            fg = tokens.INK if enabled else tokens.TEXT_DISABLED
        style = self._style()
        font = theme.font_px(style.px, style.weight)
        font.setUnderline(kind == ButtonKind.LINK)
        painter.setFont(font)
        painter.setPen(QColor(fg))
        text_w = self._text_w()
        content_w = text_w + self._icon_w()
        left = (rect.width() - content_w) / 2
        if kind == ButtonKind.GHOST:
            left = SIZE["ghost_pad"]
        if self.icon_name:
            icons.paint(
                painter, self.icon_name, left, (rect.height() - SIZE["icon"]) / 2,
                SIZE["icon"], fg,
            )  # fmt: skip
            left += self._icon_w()
        painter.drawText(
            QRectF(left, 0, text_w + 2, rect.height()),
            int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter),
            self.text(),
        )
        if self.hasFocus():
            _focus_ring(painter, rect, radius)


class IconButton(QAbstractButton):
    """純圖示鈕 (28x28, 圖示 16): 名稱同時是 tooltip 與無障礙名稱 (純圖示鈕一定要有 tooltip)"""

    def __init__(self, icon_name: str, name: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.icon_name = icon_name
        self.setToolTip(name)
        self.setAccessibleName(name)
        self.setFixedSize(SIZE["icon_btn"], SIZE["icon_btn"])
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = QRectF(self.rect())
        fill = tokens.CONTROL_HOVER if self.isDown() else tokens.RAISED if self.underMouse() else ""
        if fill:
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(fill))
            painter.drawRoundedRect(rect, RADIUS["button"], RADIUS["button"])
        offset = (SIZE["icon_btn"] - SIZE["icon"]) / 2
        icons.paint(painter, self.icon_name, offset, offset, SIZE["icon"], tokens.TEXT_MUTED)
        if self.hasFocus():
            _focus_ring(painter, rect, RADIUS["button"])


class ElidedLabel(QLabel):
    """單行標籤: 放不下時尾端省略 (不放 tooltip; tooltip 只給被省略的文字、被縮寫的內容與純圖示鈕)"""

    def __init__(self, text: str = "", parent: QWidget | None = None) -> None:
        super().__init__(text, parent)
        self.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.setMinimumWidth(0)

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setFont(self.font())
        painter.setPen(self.palette().windowText().color())
        text = painter.fontMetrics().elidedText(
            self.text(), Qt.TextElideMode.ElideRight, self.width()
        )
        painter.drawText(
            self.rect(), int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter), text
        )

    def is_elided(self) -> bool:
        return QFontMetrics(self.font()).horizontalAdvance(self.text()) > self.width()


# --- 路徑欄 ---


def dropped_folder(mime: QMimeData) -> str:
    """拖放內容裡的第一個本機資料夾 (系統分隔符號); 沒有則為空字串。列與路徑欄共用"""
    for url in mime.urls():
        if url.isLocalFile():
            path = url.toLocalFile()
            if QDir(path).exists():
                return QDir.toNativeSeparators(path)
    return ""


def dropped_path(mime: QMimeData) -> str:
    """拖放內容裡的第一個本機檔案或資料夾 (系統分隔符號); 沒有則為空字串。檔案列用"""
    for url in mime.urls():
        if url.isLocalFile():
            return QDir.toNativeSeparators(url.toLocalFile())
    return ""


class PathField(QLineEdit):
    """無框路徑欄: 平時右對齊顯示中段省略的路徑, hover 出現框, 取得焦點時顯示完整路徑可編輯

    按 Enter 或離開欄位時發 committed(text); 離開欄位時只在內容改過才發, Enter 一律發。
    set_path() 是程式填值, 不發訊號。被省略時才有 tooltip (完整路徑)。接受把資料夾拖進來。
    執行中請 setEnabled(False): 字變 DISABLED 色、不再有 hover 框。
    """

    committed = Signal(str)

    def __init__(self, placeholder: str | None = None, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setProperty("role", "path")
        self.setPlaceholderText(placeholder if placeholder is not None else tr("尚未選擇"))
        self.setClearButtonEnabled(False)
        self.setAcceptDrops(True)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)
        self.setMinimumWidth(SIZE["path_min_w"])
        self.setFixedHeight(SIZE["path_h"])
        self._committed = ""
        # 長路徑的省略方式: 預設中段省略; 檔案路徑 (工具) 用左側省略 + 等寬字, 保留最能區分的尾段
        self.elide_mode = Qt.TextElideMode.ElideMiddle
        self.mono = False
        self.returnPressed.connect(self._on_enter)
        self.editingFinished.connect(self._on_leave)
        self.textChanged.connect(lambda _text: self._sync_tooltip())

    def path(self) -> str:
        """目前文字 (去掉前後空白與貼上時常帶的引號; 一律是系統分隔符號, Windows 為反斜線)"""
        return QDir.toNativeSeparators(self.text().strip().strip('"'))

    def set_path(self, text: str) -> None:
        """程式填值 (不發 committed); 顯示與回傳都用系統分隔符號, 記錄裡讀回的正斜線也會轉"""
        self.setText(QDir.toNativeSeparators(text))
        self._committed = self.path()

    def set_error(self, error: bool) -> None:
        """標示錯誤 (路徑文字改紅色, 不加外框; 下方的錯誤文字由頁面自己顯示)"""
        set_prop(self, "error", error)

    # --- 省略與 tooltip ---

    def _text_rect(self) -> QRectF:
        pad = SIZE["border"] + SPACE["xs"] + 1
        return QRectF(self.rect()).adjusted(pad, 0, -pad, 0)

    def is_elided(self) -> bool:
        """未取得焦點且路徑放不下時為 True (此時才有 tooltip)"""
        if self.hasFocus() or not self.text():
            return False
        metrics = QFontMetricsF(theme.mono_font() if self.mono else self.font())
        return metrics.horizontalAdvance(self.text()) > self._text_rect().width()

    def _sync_tooltip(self) -> None:
        self.setToolTip(self.text() if self.is_elided() else "")

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self._sync_tooltip()

    def focusInEvent(self, event: QFocusEvent) -> None:
        super().focusInEvent(event)
        self.setToolTip("")
        self.update()

    def focusOutEvent(self, event: QFocusEvent) -> None:
        super().focusOutEvent(event)
        self._sync_tooltip()
        self.update()

    def enterEvent(self, event: QEnterEvent) -> None:
        super().enterEvent(event)
        self.update()

    def leaveEvent(self, event: QEvent) -> None:
        super().leaveEvent(event)
        self.update()

    def paintEvent(self, event: QPaintEvent) -> None:
        if self.hasFocus():
            super().paintEvent(event)  # 焦點: 2px 焦點框 + 完整路徑 (QSS 的 path 樣式)
            return
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        enabled = self.isEnabled()
        invalid = self.property("error") is True
        if enabled and self.underMouse():
            painter.setPen(QPen(QColor(tokens.INPUT_EDGE), SIZE["border"]))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRoundedRect(
                QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5), RADIUS["path"], RADIUS["path"]
            )
        text = self.text()
        if text:
            fg = tokens.TEXT_MUTED if enabled else tokens.TEXT_DISABLED
            if invalid:
                fg = tokens.ERROR  # 錯誤只靠編號圓、紅字回饋行與路徑文字色表示, 不加外框
        else:
            text, fg = (
                self.placeholderText(),
                tokens.TEXT_FAINT if enabled else tokens.TEXT_DISABLED,
            )
        painter.setFont(theme.mono_font() if self.mono else self.font())
        painter.setPen(QColor(fg))
        rect = self._text_rect()
        shown = painter.fontMetrics().elidedText(text, self.elide_mode, math.floor(rect.width()))
        painter.drawText(
            rect, int(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter), shown
        )

    # --- 確認 ---

    def _normalize_display(self) -> None:
        """使用者貼上正斜線路徑時, 確認後把欄位內容改成系統分隔符號"""
        native = self.path()
        if native and self.text() != native:
            self.setText(native)

    def _on_enter(self) -> None:
        self._normalize_display()
        self._committed = self.path()
        self.committed.emit(self._committed)

    def _on_leave(self) -> None:
        self._normalize_display()
        if self.path() != self._committed:
            self._committed = self.path()
            self.committed.emit(self._committed)

    # --- 拖放 ---

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if dropped_folder(event.mimeData()):
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:
        folder = dropped_folder(event.mimeData())
        if not folder:
            super().dropEvent(event)
            return
        event.acceptProposedAction()
        self.setText(folder)
        self._committed = folder
        self.committed.emit(folder)


# --- 分段選項 ---


class Segment(QAbstractButton):
    """分段選項的一格 (自繪): 選取 = RAISED 底 + INK 字, 其餘 TEXT_MUTED"""

    def __init__(self, text: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setText(text)
        self.setCheckable(True)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)
        style = TYPE["button_small"]
        self.setFixedSize(
            round(text_width(text, style.px, style.weight)) + 2 * SIZE["btn_pad"],
            SIZE["btn_small_h"],
        )

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = self.rect()
        fill = (
            tokens.RAISED if self.isChecked() else tokens.CONTROL_HOVER if self.underMouse() else ""
        )
        if fill:
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(fill))
            painter.drawRoundedRect(rect, RADIUS["small"], RADIUS["small"])
        style = TYPE["button_small"]
        painter.setFont(theme.font_px(style.px, style.weight))
        painter.setPen(QColor(tokens.INK if self.isChecked() else tokens.TEXT_MUTED))
        painter.drawText(rect, int(Qt.AlignmentFlag.AlignCenter), self.text())
        if self.hasFocus():
            half = SIZE["focus_border"] / 2
            painter.setPen(QPen(QColor(tokens.INK), SIZE["focus_border"]))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRoundedRect(
                rect.adjusted(round(half), round(half), -round(half), -round(half)),
                RADIUS["small"],
                RADIUS["small"],
            )


# --- 橫幅 ---


class Banner(QFrame):
    """內容欄頂端的提醒橫幅 (warning / error): 圖示、粗體標題、一句說明、「詳細」、關閉

    單行高 SIZE["banner_h"]; 按「詳細」在下方展開內容 (整條變高)。寬度由放它的容器決定。
    """

    dismissed = Signal()

    def __init__(
        self,
        kind: str,
        title: str,
        detail: str = "",
        dismissible: bool = True,
        message: str = "",
        parent: QWidget | None = None,
        icon: str = "warn",
    ) -> None:
        super().__init__(parent)
        if kind not in BANNER_COLORS:
            raise ValueError(f"unsupported banner kind: {kind!r}")
        self.setObjectName("Banner")
        self.setProperty("kind", kind)
        self.kind = kind
        self.setMinimumHeight(SIZE["banner_h"])

        outer = QVBoxLayout(self)
        outer.setContentsMargins(
            SIZE["banner_pad"], 0, SPACE["sm"] if dismissible else SIZE["banner_pad"], 0
        )
        outer.setSpacing(0)
        row = QHBoxLayout()
        row.setSpacing(SPACE["sm"])
        outer.addLayout(row)

        self.icon_label = QLabel()
        self.icon_label.setPixmap(icons.pixmap(icon, BANNER_COLORS[kind]))
        self.icon_label.setFixedSize(SIZE["icon"], SIZE["icon"])
        self.title_label = label(title, "title")
        self.title_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.message_label = ElidedLabel(message)
        row.addWidget(self.icon_label)
        row.addWidget(self.title_label)
        row.addWidget(self.message_label, 1)
        if not message:
            row.addStretch(1)

        self.detail_button: Button | None = None
        self.detail_edit: QPlainTextEdit | None = None
        if detail:
            self.detail_button = Button(tr("詳細"), ButtonKind.LINK)
            self.detail_button.clicked.connect(self.toggle_detail)
            row.addWidget(self.detail_button)
            self.detail_edit = QPlainTextEdit(detail)
            self.detail_edit.setReadOnly(True)
            self.detail_edit.setFont(theme.mono_font())
            # 高度依行數估算, 最多 banner_detail_lines 行 (更長的內容在框內捲動); 此時元件還沒排版
            lines = min(detail.count("\n") + 1, SIZE["banner_detail_lines"])
            self.detail_edit.setFixedHeight(lines * tokens.TYPE["mono"].line + 2 * SPACE["sm"])
            self.detail_edit.hide()
            outer.addWidget(self.detail_edit)
            outer.addSpacing(SPACE["sm"])

        self.close_button: IconButton | None = None
        if dismissible:
            self.close_button = IconButton("x", tr("這次不再顯示"))
            self.close_button.setToolTip("")  # 關閉鈕不放 tooltip; 名稱只給無障礙
            self.close_button.setFixedSize(
                SIZE["icon"] + SPACE["sm"], SIZE["icon"] + SPACE["sm"]
            )  # 圖示右緣距橫幅右緣 12
            self.close_button.clicked.connect(self._dismiss)
            row.addWidget(self.close_button)

    @property
    def expanded(self) -> bool:
        """詳細內容是否展開"""
        return self.detail_edit is not None and not self.detail_edit.isHidden()

    def toggle_detail(self) -> None:
        """展開或收合詳細內容 (不做動畫)"""
        if self.detail_edit is None or self.detail_button is None:
            return
        show = not self.expanded
        self.detail_edit.setVisible(show)
        self.detail_button.setText(tr("收合") if show else tr("詳細"))
        self.detail_button.updateGeometry()

    def _dismiss(self) -> None:
        self.hide()
        self.dismissed.emit()


# --- 動作列左側的提示 ---


class Toast(QLabel):
    """動作列左側的短暫提示 (由頁面放進自己的底部列): 淡入 150ms、停 2.5s、淡出 200ms; 再次觸發時重設停留時間"""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setMaximumWidth(SIZE["toast_max_w"])
        self._effect = QGraphicsOpacityEffect(self)
        self._effect.setOpacity(0.0)
        self.setGraphicsEffect(self._effect)
        self._anim = QVariantAnimation(self)
        self._anim.setEasingCurve(theme.OUT_CUBIC)
        self._anim.valueChanged.connect(self._set_opacity)
        self._anim.finished.connect(self._on_anim_finished)
        self._hold = QTimer(self)
        self._hold.setSingleShot(True)
        self._hold.timeout.connect(self._fade_out)
        self._phase = "idle"  # idle / in / hold / out

    def _set_opacity(self, value: object) -> None:
        if isinstance(value, float):
            self._effect.setOpacity(value)

    def _run(self, target: float, ms: int) -> None:
        # stop() 本身可能發出 finished: 先斷開, 免得把「被打斷」當成「播完了」
        self._anim.finished.disconnect(self._on_anim_finished)
        self._anim.stop()
        self._anim.finished.connect(self._on_anim_finished)
        if ms == 0:
            self._effect.setOpacity(target)
            self._on_anim_finished()
            return
        self._anim.setDuration(ms)
        self._anim.setStartValue(self._effect.opacity())
        self._anim.setEndValue(target)
        self._anim.start()

    def show_text(self, text: str) -> None:
        """顯示提示 (text 已翻譯)"""
        self.setText(text)
        self._hold.stop()
        self._phase = "in"
        self._run(1.0, theme.motion_ms("toast_in"))

    def _on_anim_finished(self) -> None:
        if self._phase == "in":
            self._phase = "hold"
            self._hold.start(tokens.MOTION_MS["toast_hold"])
        elif self._phase == "out":
            self._phase = "idle"
            self.setText("")

    def _fade_out(self) -> None:
        self._phase = "out"
        self._run(0.0, theme.motion_ms("toast_out"))


# --- 面板 ---


class GroupCard(QWidget):
    """工作區面板 (Linear 式): PANEL 底、1px EDGE 外框、圓角 6、無陰影; 列之間 1px SEP 分隔線

    用 add_row() 加列 (每列一個透明背景的元件); 分隔線畫在每個可見列的上緣 (第一列除外), 全寬。
    進度面板、結果表等單一內容的面板也繼承它 (自己用 card_layout() 加內容)。
    """

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._rows: list[QWidget] = []
        self._layout = QVBoxLayout(self)
        border = SIZE["border"]
        self._layout.setContentsMargins(border, border, border, border)
        self._layout.setSpacing(0)

    def card_layout(self) -> QVBoxLayout:
        """面板的版面 (單一內容的面板自己加元件時用)"""
        return self._layout

    def add_row(self, widget: QWidget) -> None:
        """加一列; 列之間自動有分隔線"""
        self._rows.append(widget)
        self._layout.addWidget(widget)

    def separator_ys(self) -> list[int]:
        """目前會畫分隔線的 y 座標 (每個可見列的上緣, 第一個可見列除外)"""
        visible = [row for row in self._rows if not row.isHidden()]
        return [row.y() for row in visible[1:]]

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        radius = RADIUS["panel"]
        painter.setPen(QPen(QColor(tokens.EDGE), SIZE["border"]))
        painter.setBrush(QColor(tokens.PANEL))
        painter.drawRoundedRect(QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5), radius, radius)
        painter.setPen(QPen(QColor(tokens.SEP), SIZE["border"]))
        for y in self.separator_ys():
            painter.drawLine(QPointF(1, y + 0.5), QPointF(self.width() - 1, y + 0.5))


# --- 彈出選單 ---


@dataclass(frozen=True)
class MenuEntry:
    """選單的一列: item (可點)、separator、note (底部說明; 可帶狀態點)"""

    kind: str
    key: str = ""
    title: str = ""
    subtitle: str = ""
    checked: bool = False
    shortcut: str = ""
    enabled: bool = True
    dot: str = ""  # note 前面的狀態點顏色 (空字串表示沒有)
    bold: bool = False


# 選單視窗四周為陰影預留的邊
_MENU_MARGIN = 20


class PopupMenu(QWidget):
    """彈出選單: 自訂的無框彈出視窗, 全部自繪

    不用 QMenu: 要的外觀 (圓角 8、1px 框、menu 陰影、左側勾、兩行項目、底部說明列)
    與 120ms 縮放 + 淡入, QSS 的 QMenu 都做不到。項目用 add_item / add_separator / add_note 加,
    popup(anchor, up=True) 向上展開; 點選後淡出 80ms 並發 triggered(key)。支援上下鍵、Enter、Esc。
    """

    triggered = Signal(str)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowFlags(
            Qt.WindowType.Popup
            | Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.NoDropShadowWindowHint
        )
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        self.setMouseTracking(True)
        self._entries: list[MenuEntry] = []
        self._hover = -1
        self._origin = QPointF(0, 0)  # 縮放原點 (視窗座標)
        self._anim = QVariantAnimation(self)
        self._anim.setEasingCurve(theme.OUT_CUBIC)
        self._anim.valueChanged.connect(self._on_step)
        self._anim.finished.connect(self._on_anim_done)
        self._phase = "idle"  # idle / in / out
        self._t = 1.0
        self._snapshot: QPixmap | None = None
        self._pending_key = ""
        self.min_width = 0  # 選單本體最小寬 (例如版本選單 300)

    # --- 內容 ---

    def clear(self) -> None:
        self._entries.clear()
        self._hover = -1

    def add_item(
        self,
        key: str,
        title: str,
        subtitle: str = "",
        checked: bool = False,
        shortcut: str = "",
        enabled: bool = True,
    ) -> None:
        self._entries.append(MenuEntry("item", key, title, subtitle, checked, shortcut, enabled))

    def add_separator(self) -> None:
        self._entries.append(MenuEntry("separator"))

    def add_note(self, text: str, dot: str = "", bold: bool = False) -> None:
        self._entries.append(MenuEntry("note", title=text, dot=dot, bold=bold))

    def entries(self) -> list[MenuEntry]:
        return list(self._entries)

    # --- 幾何 ---

    def _row_h(self, entry: MenuEntry) -> int:
        if entry.kind == "separator":
            return SIZE["menu_sep_h"]
        if entry.kind == "note":
            return SIZE["menu_note_h"]
        return SIZE["menu_item_h2"] if entry.subtitle else SIZE["menu_item_h"]

    def _body_w(self) -> int:
        t, s = tokens.TYPE["menu_title"], tokens.TYPE["menu_sub"]
        widest = 0.0
        for e in self._entries:
            if e.kind == "separator":
                continue
            if e.kind == "note":
                width = text_width(e.title, s.px, 700 if e.bold else 400) + SPACE["lg"]
                width += SIZE["dot"] + SPACE["sm"] if e.dot else 0
            else:
                width = SIZE["menu_text_x"] + max(
                    text_width(e.title, t.px, t.weight), text_width(e.subtitle, s.px, s.weight)
                )
                if e.shortcut:
                    width += SPACE["xxl"] + text_width(e.shortcut, s.px, 400)
                width += SPACE["md"]
            widest = max(widest, width)
        return math.ceil(max(SIZE["menu_min_w"], self.min_width, widest + 2 * SIZE["menu_pad"]))

    def body_size(self) -> QSize:
        """選單本體 (含框, 不含陰影留邊) 的大小"""
        height = sum(self._row_h(e) for e in self._entries) + 2 * SIZE["menu_pad"]
        return QSize(self._body_w(), height)

    def _row_rects(self) -> list[QRectF]:
        pad = SIZE["menu_pad"]
        y = float(_MENU_MARGIN + pad)
        width = self._body_w() - 2 * pad
        rects = []
        for entry in self._entries:
            height = self._row_h(entry)
            rects.append(QRectF(_MENU_MARGIN + pad, y, width, height))
            y += height
        return rects

    # --- 顯示 ---

    def popup(self, anchor: QWidget, align: str = "left", up: bool = False) -> None:
        """顯示在 anchor 下方 (up=True 時在上方); align: left 對齊左緣, right 對齊右緣"""
        body = self.body_size()
        self.resize(body.width() + 2 * _MENU_MARGIN, body.height() + 2 * _MENU_MARGIN)
        gap = SIZE["menu_gap"]
        if up:
            edge = anchor.mapToGlobal(QPoint(0, -gap - body.height()))
        else:
            edge = anchor.mapToGlobal(QPoint(0, anchor.height() + gap))
        left = edge.x() if align == "left" else edge.x() + anchor.width() - body.width()
        self.move(left - _MENU_MARGIN, edge.y() - _MENU_MARGIN)
        anchor_x = anchor.width() / 2 if align == "left" else body.width() - anchor.width() / 2
        origin_y = _MENU_MARGIN + (body.height() if up else 0)
        self._origin = QPointF(_MENU_MARGIN + min(anchor_x, body.width()), origin_y)
        self._hover = -1
        self.show()
        self._begin("in")

    def _begin(self, phase: str) -> None:
        self._anim.stop()
        self._phase = phase
        ms = theme.motion_ms("menu_in" if phase == "in" else "menu_out")
        if ms == 0:
            self._t = 1.0 if phase == "in" else 0.0
            self._on_anim_done()
            return
        self._snapshot = self._render_snapshot()
        self._t = 0.0 if phase == "in" else 1.0
        self._anim.setDuration(ms)
        self._anim.setStartValue(self._t)
        self._anim.setEndValue(1.0 if phase == "in" else 0.0)
        self._anim.start()

    def _render_snapshot(self) -> QPixmap:
        ratio = self.devicePixelRatioF()
        pixmap = QPixmap(round(self.width() * ratio), round(self.height() * ratio))
        pixmap.setDevicePixelRatio(ratio)
        pixmap.fill(Qt.GlobalColor.transparent)
        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        self._paint_content(painter)
        painter.end()
        return pixmap

    @property
    def animating(self) -> bool:
        return self._anim.state() == QVariantAnimation.State.Running

    def _on_step(self, value: object) -> None:
        if isinstance(value, float):
            self._t = value
            self.update()

    def _on_anim_done(self) -> None:
        self._snapshot = None
        if self._phase == "out":
            self._phase = "idle"
            self.hide()
            key, self._pending_key = self._pending_key, ""
            if key:
                self.triggered.emit(key)
        else:
            self._phase = "idle"
            self._t = 1.0
        self.update()

    def _activate(self, index: int) -> None:
        entry = self._entries[index]
        if entry.kind != "item" or not entry.enabled or self._phase == "out":
            return
        self._pending_key = entry.key
        self._begin("out")

    # --- 互動 ---

    def _item_at(self, pos: QPointF) -> int:
        for i, rect in enumerate(self._row_rects()):
            if self._entries[i].kind == "item" and rect.contains(pos):
                return i
        return -1

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        index = self._item_at(event.position())
        if index != self._hover:
            self._hover = index
            self.update()

    def leaveEvent(self, event: QEvent) -> None:
        self._hover = -1
        self.update()

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        index = self._item_at(event.position())
        if index >= 0:
            self._activate(index)

    def keyPressEvent(self, event: QKeyEvent) -> None:
        key = event.key()
        if key == Qt.Key.Key_Escape:
            self.hide()
        elif key in (Qt.Key.Key_Down, Qt.Key.Key_Up):
            step = 1 if key == Qt.Key.Key_Down else -1
            index = self._hover
            for _ in self._entries:
                index = (index + step) % len(self._entries)
                if self._entries[index].kind == "item" and self._entries[index].enabled:
                    self._hover = index
                    break
            self.update()
        elif key in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and self._hover >= 0:
            self._activate(self._hover)
        else:
            super().keyPressEvent(event)

    # --- 繪製 ---

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        if self._snapshot is not None and self._phase != "idle":
            scale = tokens.MENU_SCALE_FROM + (1 - tokens.MENU_SCALE_FROM) * self._t
            painter.setOpacity(self._t)
            painter.translate(self._origin)
            painter.scale(scale, scale)
            painter.translate(-self._origin)
            painter.drawPixmap(0, 0, self._snapshot)
            return
        self._paint_content(painter)

    def _paint_content(self, painter: QPainter) -> None:
        body = self.body_size()
        rect = QRectF(_MENU_MARGIN, _MENU_MARGIN, body.width(), body.height())
        paint.soft_shadow(
            painter, rect.x(), rect.y(), rect.width(), rect.height(),
            RADIUS["menu"], tokens.SHADOW["menu"],
        )  # fmt: skip
        painter.setPen(QPen(QColor(tokens.MENU_EDGE), 1))
        painter.setBrush(QColor(tokens.RAISED))
        painter.drawRoundedRect(rect.adjusted(0.5, 0.5, -0.5, -0.5), RADIUS["menu"], RADIUS["menu"])
        t, s = tokens.TYPE["menu_title"], tokens.TYPE["menu_sub"]
        for i, (entry, row) in enumerate(zip(self._entries, self._row_rects(), strict=True)):
            if entry.kind == "separator":
                painter.setPen(QPen(QColor(tokens.MENU_EDGE), 1))
                painter.drawLine(
                    QPointF(row.left(), row.center().y()), QPointF(row.right(), row.center().y())
                )
                continue
            if entry.kind == "note":
                self._paint_note(painter, entry, row)
                continue
            if i == self._hover and entry.enabled:
                painter.setPen(Qt.PenStyle.NoPen)
                painter.setBrush(QColor(tokens.MENU_HOVER))
                painter.drawRoundedRect(row, RADIUS["menu_item"], RADIUS["menu_item"])
            fg = tokens.INK if entry.enabled else tokens.TEXT_DISABLED
            text_x = row.left() + SIZE["menu_text_x"] - SIZE["menu_pad"]
            if entry.checked:
                icons.paint(
                    painter, "check", _MENU_MARGIN + SIZE["menu_check_x"],
                    row.center().y() - SIZE["icon"] / 2, SIZE["icon"], tokens.BRAND_YELLOW,
                )  # fmt: skip
            if entry.subtitle:
                top = row.center().y() - (t.line + s.line) / 2
                paint.draw_text(painter, text_x, top, entry.title, t.px, fg, t.weight, h=t.line)
                paint.draw_text(
                    painter, text_x, top + t.line, entry.subtitle, s.px,
                    tokens.TEXT_MUTED if entry.enabled else tokens.TEXT_DISABLED,
                    s.weight, h=s.line,
                )  # fmt: skip
            else:
                paint.draw_text(
                    painter, text_x, row.top(), entry.title, t.px, fg, 400, h=row.height()
                )
            if entry.shortcut:
                paint.draw_text(
                    painter, row.right() - SPACE["md"], row.top(), entry.shortcut, s.px,
                    tokens.TEXT_FAINT, 400, h=row.height(), align="r",
                )  # fmt: skip

    def _paint_note(self, painter: QPainter, entry: MenuEntry, row: QRectF) -> None:
        s = tokens.TYPE["menu_sub"]
        x = row.left() + SPACE["sm"]
        if entry.dot:
            radius = SIZE["dot"] / 2
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(entry.dot))
            painter.drawEllipse(QPointF(x + radius, row.center().y()), radius, radius)
            x += SIZE["dot"] + SPACE["xs"] + 2
        paint.draw_text(
            painter, x, row.top(), entry.title, s.px,
            tokens.INK if entry.bold else tokens.TEXT_MUTED,
            700 if entry.bold else 400, h=row.height(),
        )  # fmt: skip


# --- 說明卡片 ---


def place_card(
    size: QSize, anchor: QRect, bounds: QRect, gap: int, edge: int | None = None
) -> tuple[QPoint, int]:
    """說明卡片本體的位置 (全域座標) 與允許的高度: 優先在 anchor 下方、左緣對齊; 放不下改放上方

    gap 是卡片與 anchor 的間距, edge 是卡片距 bounds (視窗) 四邊的最小距離 (沒給就等於 gap)。
    卡片永遠不蓋住 anchor (「?」或它說明的區塊): 上下都放不下時取空間較大的一側,
    回傳的高度比 size.height() 小, 呼叫端要把內文改成捲動來符合這個高度。
    """
    edge = gap if edge is None else edge
    x = min(anchor.left(), bounds.right() + 1 - edge - size.width())
    x = max(x, bounds.left() + edge)
    below = anchor.bottom() + 1 + gap
    room_below = bounds.bottom() + 1 - edge - below
    room_above = anchor.top() - gap - (bounds.top() + edge)
    height = size.height()
    if height <= room_below:
        return QPoint(x, below), height
    if height <= room_above:
        return QPoint(x, anchor.top() - gap - height), height
    if room_below >= room_above:
        return QPoint(x, below), max(room_below, 0)
    return QPoint(x, bounds.top() + edge), max(room_above, 0)


class _LinkButton(Button):
    """卡片裡的連結: Enter 也能觸發 (一般按鈕只有 Space)"""

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            self.click()
        else:
            super().keyPressEvent(event)


class HelpPopup(QWidget):
    """說明卡片: 標題、內文、0–3 個外部連結; 自訂無框彈出視窗, 外觀沿用選單 (框、底、陰影)

    內容由 help_cards.CARDS 的編號取得。點卡片外、按 Esc 都會關閉 (Qt.Popup 的行為);
    Esc 關閉時 closed(True), 呼叫端把焦點還給「?」。連結用 open_url 開啟; 開不了時在卡片裡寫出網址。
    視窗小到放不下整張卡片時, 內文區改成捲動 (標題與連結固定), 卡片仍不超出視窗、不蓋住「?」。
    """

    closed = Signal(bool)  # 參數: 是否由 Esc 關閉
    MIN_BODY_H = 48  # 內文捲動區的最小高度
    used_region = False  # 最近一次放置是否以區塊為參考 (False: 區塊上下都放不下, 退回貼著「?」)

    def __init__(self, card_id: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.card_id = card_id
        self.setWindowFlags(
            Qt.WindowType.Popup
            | Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.NoDropShadowWindowHint
        )
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self._escaped = False
        entry = HELP_CARDS[card_id]
        edge = _MENU_MARGIN + SIZE["help_pad"]
        self._layout = QVBoxLayout(self)
        self._layout.setContentsMargins(edge, edge, edge, edge)
        self._layout.setSpacing(SPACE["sm"])
        self.title_label = QLabel(tr(entry.title))
        set_role(self.title_label, "title")
        self.title_label.setContentsMargins(0, 0, 0, SPACE["xs"])  # 標題與內文的間距: sm → md
        # 內文每一行 (流程類一行一個步驟) 一個 QLabel, 項目之間留小段距
        self.body_box = QWidget()
        self._body_layout = QVBoxLayout(self.body_box)
        self._body_layout.setContentsMargins(0, 0, 0, 0)
        self._body_layout.setSpacing(SPACE["xs"])
        self.body_labels: list[QLabel] = []
        for line in tr(entry.body).split("\n"):
            item = QLabel(line)
            item.setWordWrap(True)
            item.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)
            item.setTextInteractionFlags(Qt.TextInteractionFlag.NoTextInteraction)
            self._body_layout.addWidget(item)
            self.body_labels.append(item)
        self.body_scroll = QScrollArea()
        self.body_scroll.setWidgetResizable(True)
        self.body_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.body_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.body_scroll.setStyleSheet(
            "QScrollArea, QScrollArea > QWidget > QWidget { background: transparent; }"
        )
        self.body_scroll.setWidget(self.body_box)
        self._layout.addWidget(self.title_label)
        self._layout.addWidget(self.body_scroll)
        self.link_buttons: list[Button] = []
        for link in entry.links:
            button = _LinkButton(tr(link.label), ButtonKind.LINK)
            button.clicked.connect(lambda _checked=False, url=link.url: self._open(url))
            self._layout.addWidget(button, 0, Qt.AlignmentFlag.AlignLeft)
            self.link_buttons.append(button)
        self.error_label = QLabel("")
        self.error_label.setWordWrap(True)
        self.error_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        set_role(self.error_label, "error")
        self.error_label.hide()
        self._layout.addWidget(self.error_label)
        self._sync_size()

    def body_size(self) -> QSize:
        """卡片本體 (含框, 不含陰影留邊) 的大小"""
        return QSize(self.width() - 2 * _MENU_MARGIN, self.height() - 2 * _MENU_MARGIN)

    def _sync_size(self, max_height: int | None = None) -> None:
        """寬度固定、高度依內容; max_height (本體高) 給了且內容放不下時縮短內文捲動區"""
        width = SIZE["help_w"] + 2 * _MENU_MARGIN
        self.setFixedWidth(width)
        inner = SIZE["help_w"] - 2 * SIZE["help_pad"]
        cuts = self._line_bottoms(inner)
        natural = cuts[-1]
        self.body_scroll.setFixedHeight(natural)
        total = self._layout_height(width)
        if max_height is not None and total - 2 * _MENU_MARGIN > max_height:
            excess = total - 2 * _MENU_MARGIN - max_height
            visible = max(self.MIN_BODY_H, natural - excess)
            # 捲動區高度取整行: 可見的最後一行不被切半
            fitting = [y for y in cuts if y <= visible]
            self.body_scroll.setFixedHeight(fitting[-1] if fitting else cuts[0])
            total = self._layout_height(width)
        self.setFixedHeight(total)

    def _line_bottoms(self, inner: int) -> list[int]:
        """內文每一行下緣的 y (由小到大, 最後一個是內文總高)"""
        bottoms: list[int] = []
        y = 0
        for label in self.body_labels:
            height = label.heightForWidth(inner)
            line = max(1, label.fontMetrics().lineSpacing())
            lines = max(1, round(height / line))
            bottoms.extend(y + round(height * k / lines) for k in range(1, lines + 1))
            y += height + self._body_layout.spacing()
        return bottoms

    def _layout_height(self, width: int) -> int:
        """版面在這個寬度下的高度 (沒有元件需要「高度隨寬度」時 totalHeightForWidth 回 -1)"""
        height = self._layout.totalHeightForWidth(width)
        return height if height >= 0 else self._layout.sizeHint().height()

    def _open(self, url: str) -> None:
        if open_url(QUrl(url)):
            self.close()
            return
        self.error_label.setText(tr("無法開啟瀏覽器，網址：{url}", url=url))
        self.error_label.show()
        self._sync_size()

    def popup(self, anchor: QWidget, region: QRect | None = None) -> None:
        """顯示在 anchor (「?」鈕) 旁; 以最外層主視窗的範圍為界

        region 是「?」說明的區塊 (全域座標): 卡片以它為參考 (放在下緣之下、左緣對齊, 不行改上緣之上),
        不蓋住它; 上下都放不下整張卡片時退回以「?」為參考。
        """
        outer = anchor.window()
        while (parent := outer.parentWidget()) is not None:
            outer = parent.window()
        bounds = QRect(outer.mapToGlobal(QPoint(0, 0)), outer.size())
        anchor_rect = QRect(anchor.mapToGlobal(QPoint(0, 0)), anchor.size())
        # 字型與樣式要等 polish 後才定案: 先套用再量高度, 否則放上方時算出的位置會偏
        self.ensurePolished()
        for child in self.findChildren(QWidget):
            child.ensurePolished()
        self._escaped = False
        self._place(anchor_rect, region, bounds)
        self.show()
        self._place(anchor_rect, region, bounds)  # 顯示後的實際版面可能與顯示前不同, 再放一次
        self.setFocus(Qt.FocusReason.PopupFocusReason)

    def _place(self, anchor_rect: QRect, region: QRect | None, bounds: QRect) -> None:
        self._sync_size()
        gap, edge = SIZE["menu_gap"], SIZE["help_edge"]
        size = self.body_size()
        self.used_region = False
        if region is not None:
            spot, allowed = place_card(size, region, bounds, gap, edge)
            self.used_region = allowed >= size.height()
        if not self.used_region:
            spot, allowed = place_card(size, anchor_rect, bounds, gap, edge)
            if allowed < size.height():
                self._sync_size(allowed)
        self.move(spot - QPoint(_MENU_MARGIN, _MENU_MARGIN))

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if event.key() == Qt.Key.Key_Escape:
            self._escaped = True
            self.close()
        else:
            super().keyPressEvent(event)

    def hideEvent(self, event: QHideEvent) -> None:
        super().hideEvent(event)
        self.closed.emit(self._escaped)

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        body = self.body_size()
        rect = QRectF(_MENU_MARGIN, _MENU_MARGIN, body.width(), body.height())
        paint.soft_shadow(
            painter, rect.x(), rect.y(), rect.width(), rect.height(),
            RADIUS["menu"], tokens.SHADOW["menu"],
        )  # fmt: skip
        painter.setPen(QPen(QColor(tokens.MENU_EDGE), 1))
        painter.setBrush(QColor(tokens.RAISED))
        painter.drawRoundedRect(rect.adjusted(0.5, 0.5, -0.5, -0.5), RADIUS["menu"], RADIUS["menu"])


class HelpButton(QAbstractButton):
    """區塊標題旁的「?」: 16x16 純圖示鈕, 平時淡 (TEXT_FAINT), hover 或卡片開著時 TEXT_MUTED; 點擊開關說明卡片

    同時只會有一張卡片開著 (Qt.Popup 的行為)。卡片開著時再點「?」是關閉: 這一下點擊同時是
    「點卡片外」(關閉) 與按鈕自己的點擊, 所以剛被關閉的 CLOSE_GRACE 秒內的按下不重開。
    """

    CLOSE_GRACE = 0.3

    def __init__(self, card_id: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        if card_id not in HELP_CARDS:
            raise KeyError(f"unknown help card: {card_id!r}")
        self.card_id = card_id
        self.popup: HelpPopup | None = None
        # 回傳這個「?」說明的區塊 (全域座標); None: 沒有明確區塊, 卡片貼著「?」
        self.region: Callable[[], QRect | None] | None = None
        self._closed_at = float("-inf")
        self._swallow = False
        name = tr(HELP_CARDS[card_id].title)
        # 沒有 tooltip: 懸停提示只留三種 (被省略的文字、純圖示鈕、物種欄「+n」), 說明卡片是點擊式的; 名稱只給無障礙
        self.setAccessibleName(tr("說明：{title}", title=name))
        self.setFixedSize(SIZE["help_btn"], SIZE["help_btn"])
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)
        self.clicked.connect(self._on_clicked)

    def is_open(self) -> bool:
        return self.popup is not None and self.popup.isVisible()

    def _on_clicked(self) -> None:
        if self._swallow:
            return
        if self.is_open():
            assert self.popup is not None
            self.popup.close()
            return
        if self.popup is None:
            self.popup = HelpPopup(self.card_id, self.window())
            self.popup.closed.connect(self._on_closed)
        self._reveal()
        self.popup.popup(self, self.region() if self.region is not None else None)
        self.update()

    def _reveal(self) -> None:
        """在捲動區裡且被捲出視野時先捲進來 (卡片才有看得見的錨點)"""
        parent = self.parentWidget()
        while parent is not None:
            if isinstance(parent, QScrollArea):
                parent.ensureWidgetVisible(self)
                return
            parent = parent.parentWidget()

    def _on_closed(self, escaped: bool) -> None:
        self._closed_at = time.monotonic()
        if escaped:
            self.setFocus(Qt.FocusReason.PopupFocusReason)
        self.update()

    def mousePressEvent(self, event: QMouseEvent) -> None:
        self._swallow = time.monotonic() - self._closed_at < self.CLOSE_GRACE
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        super().mouseReleaseEvent(event)  # clicked 在這裡送出
        self._swallow = False

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            self.click()
        else:
            super().keyPressEvent(event)

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        color = tokens.TEXT_MUTED if self.underMouse() or self.is_open() else tokens.TEXT_FAINT
        offset = (SIZE["help_btn"] - SIZE["help_icon"]) / 2
        icons.paint(painter, "help", offset, offset, SIZE["help_icon"], color)
        if self.hasFocus():
            _focus_ring(painter, QRectF(self.rect()), RADIUS["button"])


# 動作列文字片段的樣式 → (顏色, 字重) (唯一決定點)
PART_STYLES: dict[str, tuple[str, int]] = {
    "strong": (tokens.INK, 700),
    "muted": (tokens.TEXT_MUTED, 400),
    "error": (tokens.ERROR, 400),
    "warning": (tokens.WARNING, 400),
}
PART_GAP = SPACE["sm"]
ICON_GAP = SPACE["sm"]


class StatusLine(QWidget):
    """狀態文字行 (動作列左側、結果分頁錯誤列): 可選的圖示加幾段文字 (放不下時最後一段尾端省略)"""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.icon_name: str | None = None
        self.icon_color = tokens.SUCCESS
        self.parts: list[tuple[str, str]] = []
        self.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.setMinimumWidth(0)

    @property
    def text(self) -> str:
        return " ".join(text for _style, text in self.parts)

    def set_content(
        self, parts: list[tuple[str, str]], icon_name: str | None = None, icon_color: str = ""
    ) -> None:
        self.parts = parts
        self.icon_name = icon_name
        self.icon_color = icon_color or tokens.SUCCESS
        self.update()

    def paintEvent(self, event: QPaintEvent) -> None:
        p = QPainter(self)
        h, x = self.height(), 0.0
        if self.icon_name:
            icons.paint(p, self.icon_name, 0, (h - SIZE["icon"]) / 2, SIZE["icon"], self.icon_color)
            x += SIZE["icon"] + ICON_GAP
        for style, text in self.parts:
            room = self.width() - x
            if room < SIZE["path_min_w"] // 3:
                break
            color, weight = PART_STYLES[style]
            x += paint.draw_text(p, x, 0, text, 13, color, weight, h=h, elide=room) + PART_GAP
