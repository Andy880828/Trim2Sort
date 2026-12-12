"""共用元件: 按鈕 (舊 QSS 版與第二版自繪版)、路徑欄、狀態圓點、橫幅、卡片、小魚與泡泡、分段控制、彈出選單、狀態列提示

Shared widgets. Look and feel comes from theme.py's QSS through dynamic properties
(role / kind / error); this file only sets the properties and the behavior.
"""

from dataclasses import dataclass
from enum import StrEnum
import math
from typing import ClassVar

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
    QVariantAnimation,
    Signal,
)
from PySide6.QtGui import (
    QColor,
    QDragEnterEvent,
    QDropEvent,
    QEnterEvent,
    QFocusEvent,
    QFontMetrics,
    QFontMetricsF,
    QIcon,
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
    QButtonGroup,
    QFrame,
    QGraphicsOpacityEffect,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
)

from src.ui import icons, paint, theme, tokens
from src.ui.paint import FishMood, text_width
from src.ui.tokens import ANALYSIS_SIZE, RADIUS, SIZE, SPACE
from src.utils.i18n import tr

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


def label(text: str, role: str | None = None, wrap: bool = False) -> QLabel:
    """建立標籤; text 呼叫端已翻譯"""
    widget = QLabel(text)
    if role:
        set_role(widget, role)
    widget.setWordWrap(wrap)
    return widget


def divider() -> QFrame:
    """1px 分隔線 (顏色依所在區域由 QSS 決定)"""
    line = QFrame()
    line.setProperty("role", "divider")
    line.setFrameShape(QFrame.Shape.NoFrame)
    return line


# --- 按鈕 ---


class PrimaryButton(QPushButton):
    """主要按鈕 (黃色): hover 時底色以 100ms 插值; 其餘狀態由 QSS 直接切換

    插值期間由 paintEvent 自繪底色, 不改樣式表 (每格 setStyleSheet 會重算整顆按鈕的樣式)。
    """

    def __init__(self, text: str, parent: QWidget | None = None) -> None:
        super().__init__(text, parent)
        self.setProperty("role", "primary")
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self._color = QColor(tokens.BRAND_YELLOW)
        self._anim = QVariantAnimation(self)
        self._anim.setEasingCurve(theme.EASE)
        self._anim.valueChanged.connect(self._apply)
        self._anim.finished.connect(self.update)

    @property
    def fading(self) -> bool:
        """是否正在做 hover 底色插值"""
        return self._anim.state() == QVariantAnimation.State.Running

    def _apply(self, value: object) -> None:
        if isinstance(value, QColor):
            self._color = value
            self.update()

    def _fade_to(self, target: str) -> None:
        ms = theme.motion_ms("hover")
        if ms == 0 or not self.isEnabled():
            return
        self._anim.stop()
        self._anim.setDuration(ms)
        self._anim.setStartValue(self._color)
        self._anim.setEndValue(QColor(target))
        self._anim.start()

    def paintEvent(self, event: QPaintEvent) -> None:
        if not self.fading:
            super().paintEvent(event)  # 靜止時完全交給 QSS (含 hover / pressed / focus / disabled)
            return
        # 插值期間 (只在可用且未按下時發生): 自繪底色、框線與文字, 外觀與 QSS 的 primary 相同
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        focused = self.hasFocus()
        width = float(SIZE["focus_border"] if focused else SIZE["border"])
        rect = QRectF(self.rect()).adjusted(width / 2, width / 2, -width / 2, -width / 2)
        painter.setBrush(self._color)
        painter.setPen(QPen(QColor(tokens.FOCUS if focused else tokens.YELLOW_EDGE), width))
        painter.drawRoundedRect(rect, tokens.RADIUS["control"], tokens.RADIUS["control"])
        painter.setPen(QColor(tokens.INK))
        painter.setFont(theme.font("button"))
        painter.drawText(self.rect(), Qt.AlignmentFlag.AlignCenter, self.text())

    def _stop_fade(self) -> None:
        self._anim.stop()
        self.update()

    def enterEvent(self, event: QEnterEvent) -> None:
        self._fade_to(tokens.YELLOW_HOVER)
        super().enterEvent(event)

    def leaveEvent(self, event: QEvent) -> None:
        self._fade_to(tokens.BRAND_YELLOW)
        super().leaveEvent(event)

    def mousePressEvent(self, event: QMouseEvent) -> None:
        self._stop_fade()
        super().mousePressEvent(event)

    def changeEvent(self, event: QEvent) -> None:
        if event.type() == QEvent.Type.EnabledChange:
            self._stop_fade()
            self._color = QColor(tokens.BRAND_YELLOW)
        super().changeEvent(event)


def _padded_icon(name: str, color: str) -> QIcon:
    """圖示右側補透明留白 (圖示與文字的間距 QSS 無法設定, 只能放在圖示本身)"""
    gap = SIZE["icon_text_gap"]
    result = QIcon()
    for mode, tint in ((QIcon.Mode.Normal, color), (QIcon.Mode.Disabled, tokens.TEXT_DISABLED)):
        source = icons.pixmap(name, tint)
        ratio = source.devicePixelRatio()
        canvas = QPixmap(round(source.width() + gap * ratio), source.height())
        canvas.setDevicePixelRatio(ratio)
        canvas.fill(Qt.GlobalColor.transparent)
        painter = QPainter(canvas)
        painter.drawPixmap(0, 0, source)
        painter.end()
        result.addPixmap(canvas, mode)
    return result


def make_button(
    text: str,
    role: str = "secondary",
    icon_name: str | None = None,
    icon_color: str = tokens.INK,
    tooltip: str = "",
    parent: QWidget | None = None,
) -> QPushButton:
    """建立按鈕; role: primary / secondary / text / rail / rail_link / status (text 已翻譯)"""
    button: QPushButton = (
        PrimaryButton(text, parent) if role == "primary" else QPushButton(text, parent)
    )
    if role != "primary":
        button.setProperty("role", role)
    if icon_name:
        button.setIcon(_padded_icon(icon_name, icon_color))
        button.setIconSize(QSize(SIZE["icon"] + SIZE["icon_text_gap"], SIZE["icon"]))
    if tooltip:
        button.setToolTip(tooltip)
    button.setCursor(Qt.CursorShape.PointingHandCursor)
    if role != "primary":
        # 只有鍵盤 Tab 會停在按鈕上: 滑鼠點過不留焦點框 (程式主動 setFocus 仍會顯示)
        button.setFocusPolicy(Qt.FocusPolicy.TabFocus)
    return button


def primary_button(text: str, tooltip: str = "") -> QPushButton:
    """主要按鈕 (開始分析)"""
    return make_button(text, "primary", tooltip=tooltip)


def secondary_button(text: str, icon_name: str | None = None, tooltip: str = "") -> QPushButton:
    """次要按鈕 (選擇、設定、取消、開啟)"""
    return make_button(text, "secondary", icon_name, tooltip=tooltip)


def text_button(text: str, icon_name: str | None = None, tooltip: str = "") -> QPushButton:
    """文字按鈕 (查看清單、詳細、複製路徑)"""
    return make_button(text, "text", icon_name, tooltip=tooltip)


# --- 第二版按鈕 (自繪) ---


class ButtonKind(StrEnum):
    """第二版按鈕種類 (規格 §4 元件狀態)"""

    PRIMARY = "primary"  # 黃底, 高 36, 寬 >= 128
    SECONDARY = "secondary"  # 白底框, 高 36
    SMALL = "small"  # 白底框, 高 28 (列內的「選擇」)
    GHOST = "ghost"  # 透明, 圖示 + 文字 (Log、複製路徑)
    LINK = "link"  # 底線文字 (詳細、清單)


_BUTTON_FONT = {
    ButtonKind.PRIMARY: "primary",
    ButtonKind.SECONDARY: "button",
    ButtonKind.SMALL: "small_btn",
    ButtonKind.GHOST: "button",
    ButtonKind.LINK: "button",
}


def _focus_ring(painter: QPainter, rect: QRectF, radius: float) -> None:
    """焦點框: 2px FOCUS 色, 畫在元件邊緣內側 (外擴 2px 會被父元件裁掉)"""
    half = SIZE["focus_border"] / 2
    painter.setPen(QPen(QColor(tokens.FOCUS), SIZE["focus_border"]))
    painter.setBrush(Qt.BrushStyle.NoBrush)
    painter.drawRoundedRect(rect.adjusted(half, half, -half, -half), radius, radius)


class Button(QAbstractButton):
    """第二版按鈕: 主要 / 次要 / 小 / ghost / 連結; 外觀全部自繪, 顏色只讀 tokens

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
                w, h = text_w + 2 * SIZE["btn_small_pad"], SIZE["btn_small_h"]
            case ButtonKind.GHOST:
                w, h = text_w + self._icon_w() + 2 * SIZE["ghost_pad"], SIZE["btn_h"]
            case _:
                w, h = text_w, SIZE["banner_link_h"]
        return QSize(math.ceil(w), h)

    def minimumSizeHint(self) -> QSize:
        return self.sizeHint()

    # --- 狀態與色彩 ---

    def _target_fill(self) -> str:
        if self.kind == ButtonKind.PRIMARY:
            if not self.isEnabled():
                return tokens.DISABLED_FILL
            if self.isDown():
                return tokens.YELLOW_PRESS
            return tokens.YELLOW_HOVER if self.underMouse() else tokens.BRAND_YELLOW
        if self.kind == ButtonKind.LINK or not self.isEnabled():
            return tokens.CARD_BG if self.kind in (ButtonKind.SECONDARY, ButtonKind.SMALL) else ""
        if self.isDown():
            return tokens.PRESS
        if self.underMouse():
            return tokens.HOVER
        return tokens.CARD_BG if self.kind in (ButtonKind.SECONDARY, ButtonKind.SMALL) else ""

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
            fg = tokens.INK if enabled else tokens.TEXT_DISABLED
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
    """頂端列的純圖示鈕 (32x32, 圖示 16): 名稱同時是 tooltip 與無障礙名稱 (規格 §8 第 2 項)"""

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
        fill = tokens.PRESS if self.isDown() else tokens.HOVER if self.underMouse() else ""
        if fill:
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(fill))
            painter.drawRoundedRect(rect, RADIUS["button"], RADIUS["button"])
        offset = (SIZE["icon_btn"] - SIZE["icon"]) / 2
        icons.paint(painter, self.icon_name, offset, offset, SIZE["icon"], tokens.TEXT_MUTED)
        if self.hasFocus():
            _focus_ring(painter, rect, RADIUS["button"])


class ElidedLabel(QLabel):
    """單行標籤: 放不下時尾端省略 (不放 tooltip; 規格 §8 只允許三種)"""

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
        """切換錯誤框 (紅框, 平時也顯示; 下方的錯誤文字由頁面自己顯示)"""
        set_prop(self, "error", error)

    # --- 省略與 tooltip ---

    def _text_rect(self) -> QRectF:
        pad = SIZE["border"] + SPACE["xs"] + 1
        return QRectF(self.rect()).adjusted(pad, 0, -pad, 0)

    def is_elided(self) -> bool:
        """未取得焦點且路徑放不下時為 True (此時才有 tooltip)"""
        if self.hasFocus() or not self.text():
            return False
        metrics = QFontMetricsF(self.font())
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
        if invalid or (enabled and self.underMouse()):
            edge = tokens.ERROR if invalid else tokens.INPUT_EDGE
            painter.setPen(QPen(QColor(edge), SIZE["border"]))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRoundedRect(
                QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5), RADIUS["path"], RADIUS["path"]
            )
        text = self.text()
        if text:
            fg = tokens.TEXT_MUTED if enabled else tokens.TEXT_DISABLED
        else:
            text, fg = (
                self.placeholderText(),
                tokens.TEXT_FAINT if enabled else tokens.TEXT_DISABLED,
            )
        painter.setFont(self.font())
        painter.setPen(QColor(fg))
        rect = self._text_rect()
        shown = painter.fontMetrics().elidedText(
            text, Qt.TextElideMode.ElideMiddle, math.floor(rect.width())
        )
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


# --- 狀態圓點 ---


class StatusDot(QWidget):
    """狀態圓點 (直徑 8): 與文字並用, 不單靠顏色傳達意思"""

    def __init__(self, color: str = tokens.TEXT_MUTED, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._color = QColor(color)
        self.setFixedSize(SIZE["dot"], SIZE["dot"])

    def set_color(self, color: str) -> None:
        self._color = QColor(color)
        self.update()

    def color(self) -> str:
        return self._color.name().upper()

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(self._color)
        painter.drawEllipse(self.rect())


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
    ) -> None:
        super().__init__(parent)
        if kind not in BANNER_COLORS:
            raise ValueError(f"unsupported banner kind: {kind!r}")
        self.setObjectName("Banner")
        self.setProperty("kind", kind)
        self.kind = kind
        self.setMinimumHeight(SIZE["banner_h"])

        outer = QVBoxLayout(self)
        outer.setContentsMargins(SPACE["md"] + 2, 0, SPACE["md"] + 2, 0)
        outer.setSpacing(0)
        row = QHBoxLayout()
        row.setSpacing(SPACE["sm"])
        outer.addLayout(row)

        self.icon_label = QLabel()
        self.icon_label.setPixmap(icons.pixmap("warn", BANNER_COLORS[kind]))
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
            self.detail_edit.setFont(self.font())
            # 高度依行數估算, 最多 banner_detail_lines 行 (更長的內容在框內捲動); 此時元件還沒排版
            lines = min(detail.count("\n") + 1, ANALYSIS_SIZE["banner_detail_lines"])
            self.detail_edit.setFixedHeight(lines * tokens.TYPE["body"].line + 2 * SPACE["sm"])
            self.detail_edit.hide()
            outer.addWidget(self.detail_edit)
            outer.addSpacing(SPACE["sm"])

        self.close_button: IconButton | None = None
        if dismissible:
            self.close_button = IconButton("x", tr("這次不再顯示"))
            self.close_button.setToolTip("")  # 不在 §8 允許清單; 名稱只給無障礙
            self.close_button.setFixedSize(SIZE["icon"] + SPACE["sm"], SIZE["icon"] + SPACE["sm"])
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


# --- 分段切換 (語言) ---


class Segmented(QWidget):
    """分段按鈕: 互斥選一個; 選擇時發 selected(code)"""

    selected = Signal(str)

    def __init__(
        self, items: list[tuple[str, str]], current: str, parent: QWidget | None = None
    ) -> None:
        super().__init__(parent)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)
        self._group = QButtonGroup(self)
        self._group.setExclusive(True)
        self._buttons: dict[str, QPushButton] = {}
        for index, (code, text) in enumerate(items):
            button = make_button(text, "seg")
            button.setCheckable(True)
            button.setProperty(
                "position", "first" if index == 0 else "last" if index == len(items) - 1 else "mid"
            )
            self._group.addButton(button)
            layout.addWidget(button)
            self._buttons[code] = button
            button.clicked.connect(lambda _checked=False, c=code: self.selected.emit(c))
        self.set_current(current)

    def current(self) -> str:
        """目前選的代碼"""
        return next(code for code, button in self._buttons.items() if button.isChecked())

    def set_current(self, code: str) -> None:
        """程式切換 (不發 selected)"""
        self._buttons[code].setChecked(True)

    def button(self, code: str) -> QAbstractButton:
        return self._buttons[code]


# --- 狀態列提示 ---


class Toast(QLabel):
    """狀態列右側的短暫提示: 淡入 150ms、停 2.5s、淡出 200ms; 再次觸發時重設停留時間"""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setMaximumWidth(SIZE["toast_max_w"])
        self._effect = QGraphicsOpacityEffect(self)
        self._effect.setOpacity(0.0)
        self.setGraphicsEffect(self._effect)
        self._anim = QVariantAnimation(self)
        self._anim.setEasingCurve(theme.EASE_OUT)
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


# --- 卡片 ---


class ShadowHost(QWidget):
    """卡片陰影的承載者: 替所有後代 GroupCard 在自己的背景上畫靜態 card 陰影

    GroupCard 的幾何就是可見卡片, 版面不必替陰影留邊; 陰影畫在這個祖先上 (它要比卡片寬一點)。
    捲動區的內容容器與對話框的內容容器請用 ShadowHost; 沒有 ShadowHost 祖先的卡片沒有陰影。
    """

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        for card in self.findChildren(GroupCard):
            if not card.isVisibleTo(self):
                continue
            origin = card.mapTo(self, QPoint(0, 0))
            paint.soft_shadow(
                painter, origin.x(), origin.y(), card.width(), card.height(),
                RADIUS["card"], tokens.SHADOW["card"],
            )  # fmt: skip


# 陰影最遠延伸的距離 (層數 * 0.5 + 下移), 取整數留邊
_SHADOW_REACH = 8


class GroupCard(QWidget):
    """分組卡片: 白底、圓角 12、無框線; 列之間畫 1px 分隔線 (從標題左緣到卡片右緣)

    用 add_row() 加列 (每列一個透明背景的元件); 列由上而下排, 分隔線畫在每個可見列的上緣
    (第一列除外)。陰影由祖先 ShadowHost 畫 (不用 QGraphicsDropShadowEffect)。
    進度卡、結果卡等單一內容的卡片也繼承它 (自己用 card_layout() 加內容)。
    """

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._rows: list[QWidget] = []
        self._layout = QVBoxLayout(self)
        self._layout.setContentsMargins(0, 0, 0, 0)
        self._layout.setSpacing(0)

    def card_layout(self) -> QVBoxLayout:
        """卡片的版面 (單一內容的卡片自己加元件時用)"""
        return self._layout

    def add_row(self, widget: QWidget) -> None:
        """加一列; 列之間自動有分隔線"""
        self._rows.append(widget)
        self._layout.addWidget(widget)

    def separator_ys(self) -> list[int]:
        """目前會畫分隔線的 y 座標 (每個可見列的上緣, 第一個可見列除外)"""
        visible = [row for row in self._rows if not row.isHidden()]
        return [row.y() for row in visible[1:]]

    def _shadow_host(self) -> ShadowHost | None:
        node = self.parentWidget()
        while node is not None:
            if isinstance(node, ShadowHost):
                return node
            node = node.parentWidget()
        return None

    def _invalidate_shadow(self) -> None:
        host = self._shadow_host()
        if host is not None:
            origin = self.mapTo(host, QPoint(0, 0))
            host.update(
                QRect(origin, self.size()).adjusted(
                    -_SHADOW_REACH, -_SHADOW_REACH, _SHADOW_REACH, _SHADOW_REACH
                )
            )

    def event(self, event: QEvent) -> bool:
        result = super().event(event)
        if event.type() in (
            QEvent.Type.Resize,
            QEvent.Type.Move,
            QEvent.Type.Show,
            QEvent.Type.Hide,
        ):
            self._invalidate_shadow()
        return result

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(tokens.CARD_BG))
        painter.drawRoundedRect(QRectF(self.rect()), RADIUS["card"], RADIUS["card"])
        painter.setPen(QPen(QColor(tokens.SEPARATOR), 1))
        for y in self.separator_ys():
            painter.drawLine(QPointF(SIZE["row_text_x"], y + 0.5), QPointF(self.width(), y + 0.5))


# --- 小魚與泡泡 ---


class FishView(QWidget):
    """顯示某種神情的小魚; 換神情時 160ms 交叉淡化

    width 是魚本體寬; 元件比魚大一圈 (泡泡與星星會超出本體), 以 pad_right / pad_y 表示。
    美術由 paint.fish_art() 提供, 這個元件只認 FishMood。
    """

    def __init__(
        self, width: int, mood: FishMood = FishMood.IDLE, parent: QWidget | None = None
    ) -> None:
        super().__init__(parent)
        self._mood = FishMood(mood)
        self._old: FishMood | None = None
        self._t = 1.0
        self._width = 0
        self._anim = QVariantAnimation(self)
        self._anim.setEasingCurve(theme.OUT_CUBIC)
        self._anim.setStartValue(0.0)
        self._anim.setEndValue(1.0)
        self._anim.valueChanged.connect(self._on_step)
        self._anim.finished.connect(self._on_done)
        self.set_fish_width(width)

    @property
    def mood(self) -> FishMood:
        return self._mood

    @property
    def fish_width(self) -> int:
        return self._width

    @property
    def pad_right(self) -> int:
        return math.ceil(paint.fish_art().overflow_right * self._width)

    @property
    def pad_y(self) -> int:
        return math.ceil(paint.fish_art().overflow_y * self._width)

    def set_fish_width(self, width: int) -> None:
        self._width = width
        art = paint.fish_art()
        self.setFixedSize(width + self.pad_right, math.ceil(width * art.aspect) + 2 * self.pad_y)
        self.update()

    def set_mood(self, mood: FishMood, animate: bool = True) -> None:
        """換神情 (相同神情不動作)"""
        mood = FishMood(mood)
        if mood == self._mood:
            return
        self._anim.stop()
        self._old = self._mood
        self._mood = mood
        ms = theme.motion_ms("fish") if animate else 0
        if ms == 0:
            self._on_done()
            return
        self._t = 0.0
        self._anim.setDuration(ms)
        self._anim.start()

    @property
    def fading(self) -> bool:
        return self._old is not None

    def _on_step(self, value: object) -> None:
        if isinstance(value, float):
            self._t = value
            self.update()

    def _on_done(self) -> None:
        self._old = None
        self._t = 1.0
        self.update()

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        if self._old is not None:
            painter.setOpacity(1 - self._t)
            paint.fish(painter, 0, self.pad_y, self._width, self._old)
            painter.setOpacity(self._t)
        paint.fish(painter, 0, self.pad_y, self._width, self._mood)


class Bubble(QWidget):
    """對話泡泡 (最多兩行); 換句時舊句淡出、新句淡入 (共 200ms)

    tail: "left" (指向左邊的小魚) 或 "up" (空白大插圖, 在小魚下方)。
    max_width 是本體 (不含尾巴) 的最大寬; 由 FishLine 依可用寬度設定。
    """

    def __init__(
        self, tail: str = "left", max_width: int = 560, parent: QWidget | None = None
    ) -> None:
        super().__init__(parent)
        self._tail = tail
        self._max_w = max_width
        self._text = ""
        self._shown = ""
        self._opacity = 1.0
        self._anim = QVariantAnimation(self)
        self._anim.setEasingCurve(theme.OUT_CUBIC)
        self._anim.setStartValue(0.0)
        self._anim.setEndValue(1.0)
        self._anim.valueChanged.connect(self._on_step)

    @property
    def text(self) -> str:
        """目前 (淡入後) 的句子"""
        return self._text

    @property
    def tail(self) -> str:
        return self._tail

    def set_tail(self, tail: str) -> None:
        if tail != self._tail:
            self._tail = tail
            self.updateGeometry()
            self.update()

    def set_max_width(self, width: int) -> None:
        if width != self._max_w:
            self._max_w = width
            self.updateGeometry()
            self.update()

    def lines(self) -> list[str]:
        """目前句子在 max_width 下的換行 (最多 2 行)"""
        return paint.bubble_lines(self._text, self._max_w) if self._text else []

    def body_size(self) -> tuple[float, float]:
        """本體寬高 (不含尾巴); 沒有文字時為 (0, 0)"""
        return paint.bubble_size(self._text, self._max_w) if self._text else (0.0, 0.0)

    def sizeHint(self) -> QSize:
        w, h = self.body_size()
        tail = SIZE["bubble_tail"]
        if self._tail == "left":
            return QSize(math.ceil(w) + tail, math.ceil(h))
        return QSize(math.ceil(w), math.ceil(h) + tail)

    def set_text(self, text: str, animate: bool = True) -> None:
        """換句 (相同句子不動作)"""
        if text == self._text:
            return
        self._anim.stop()
        self._text = text
        ms = theme.motion_ms("bubble") if animate and self._shown else 0
        if ms == 0:
            self._shown = text
            self._opacity = 1.0
            self.updateGeometry()
            self.update()
            return
        self._anim.setDuration(ms)
        self._anim.start()

    @property
    def fading(self) -> bool:
        return self._anim.state() == QVariantAnimation.State.Running

    def _on_step(self, value: object) -> None:
        if not isinstance(value, float):
            return
        if value < 0.5:
            self._opacity = 1 - value * 2
        else:
            self._shown = self._text
            self._opacity = (value - 0.5) * 2
        self.update()

    def paintEvent(self, event: QPaintEvent) -> None:
        if not self._shown:
            return
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        tail = SIZE["bubble_tail"]
        x, y = (tail, 0) if self._tail == "left" else (0, tail)
        paint.bubble(painter, x, y, self._max_w, self._shown, self._tail, self._opacity)


class FishLine(QWidget):
    """小魚 + 泡泡的組合列

    row: 小魚在左 (56, 緊湊 44), 泡泡從小魚右緣 + 18 開始。
    hero: 空白狀態的大插圖 (84), 泡泡在下方置中、尾巴朝上; 緊湊模式自動改成 row (44)。
    card: 進度卡用 (64, 緊湊 56), 排法同 row。
    用 set_say(mood, text) 更新; set_compact(bool) 由頁面在緊湊模式變化時呼叫。
    高度由寬度決定 (泡泡換行), 版面請用 QVBoxLayout 讓它取得 heightForWidth。
    """

    _SIZES: ClassVar[dict[str, tuple[str, str]]] = {
        "row": ("fish_row", "fish_row_compact"),
        "hero": ("fish_hero", "fish_row_compact"),
        "card": ("fish_card", "fish_card_compact"),
    }

    def __init__(self, kind: str = "row", parent: QWidget | None = None) -> None:
        super().__init__(parent)
        if kind not in self._SIZES:
            raise ValueError(f"unsupported FishLine kind: {kind!r}")
        self.kind = kind
        self._compact = False
        self.fish_view = FishView(SIZE[self._SIZES[kind][0]], parent=self)
        self.bubble = Bubble("up" if kind == "hero" else "left", parent=self)
        policy = QSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        policy.setHeightForWidth(True)
        self.setSizePolicy(policy)

    @property
    def is_hero(self) -> bool:
        return self.kind == "hero" and not self._compact

    def set_compact(self, compact: bool) -> None:
        """緊湊模式 (規格 §1): 小魚縮小; hero 改成一般小魚列"""
        self._compact = compact
        key = self._SIZES[self.kind][1 if compact else 0]
        self.fish_view.set_fish_width(SIZE[key])
        self.updateGeometry()
        self._relayout(self.width())

    def set_say(self, mood: FishMood, text: str, animate: bool = True) -> None:
        """小魚神情與泡泡句子; 各自只在改變時才動"""
        self.fish_view.set_mood(mood, animate)
        self.bubble.set_text(text, animate)
        self.updateGeometry()
        self._relayout(self.width())

    def _layout_for(self, width: int) -> tuple[QRect, QRect, int]:
        """(小魚元件矩形, 泡泡元件矩形, 總高); 順便設定泡泡的最大寬與尾巴"""
        fv = self.fish_view
        tail = SIZE["bubble_tail"]
        if self.is_hero:
            self.bubble.set_tail("up")
            self.bubble.set_max_width(width)
            bw, bh = self.bubble.body_size()
            fish_rect = QRect((width - fv.fish_width) // 2, 0, fv.width(), fv.height())
            top = fv.height() - fv.pad_y + SPACE["sm"]
            bubble_rect = QRect(round((width - bw) / 2), top, math.ceil(bw), math.ceil(bh) + tail)
            return fish_rect, bubble_rect, top + math.ceil(bh) + tail
        body_x = fv.fish_width + SIZE["fish_gap"]
        self.bubble.set_tail("left")
        self.bubble.set_max_width(max(width - body_x, 4 * SIZE["bubble_pad_x"]))
        bw, bh = self.bubble.body_size()
        total = max(fv.height(), math.ceil(bh))
        fish_rect = QRect(0, (total - fv.height()) // 2, fv.width(), fv.height())
        bubble_rect = QRect(
            body_x - tail, (total - math.ceil(bh)) // 2, math.ceil(bw) + tail, math.ceil(bh)
        )
        return fish_rect, bubble_rect, total

    def _relayout(self, width: int) -> None:
        fish_rect, bubble_rect, _ = self._layout_for(width)
        self.fish_view.setGeometry(fish_rect)
        self.bubble.setGeometry(bubble_rect)

    def hasHeightForWidth(self) -> bool:
        return True

    def heightForWidth(self, width: int) -> int:
        return self._layout_for(width)[2]

    def sizeHint(self) -> QSize:
        width = self.width() if self.width() > 1 else SIZE["window_min_w"]
        return QSize(width, self.heightForWidth(width))

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self._relayout(self.width())


# --- 分段控制 ---


class SegControl(QWidget):
    """分段控制 (頂端分頁用): 選取塊 180ms 滑動

    items 是 [(標籤, 是否可選)]; 點擊可選項發 selected(index)。set_current() 是程式切換 (不發訊號)。
    寬度 = max(200, 項數 * 最長標籤 + 48); 停用項字 DISABLED 色、點不動。
    """

    selected = Signal(int)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._items: list[tuple[str, bool]] = []
        self._current = 0
        self._hover = -1
        self._block_x = 0.0
        self._anim = QVariantAnimation(self)
        self._anim.setEasingCurve(theme.OUT_CUBIC)
        self._anim.valueChanged.connect(self._on_slide)
        self.setMouseTracking(True)
        self.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self.setFixedHeight(SIZE["seg_track_h"])

    # --- 內容 ---

    def set_items(self, items: list[tuple[str, bool]], current: int | None = None) -> None:
        """重設全部項目 (標籤與可選狀態); 選取塊直接就位, 不動畫"""
        self._items = list(items)
        if current is not None:
            self._current = current
        self._current = min(self._current, max(len(self._items) - 1, 0))
        self.setFixedWidth(self._wanted_width())
        self._anim.stop()
        self._block_x = self._cell_x(self._current)
        self.update()

    def items(self) -> list[tuple[str, bool]]:
        return list(self._items)

    def current(self) -> int:
        return self._current

    def set_current(self, index: int, animate: bool = True) -> None:
        """程式切換目前項 (不發 selected)"""
        if index == self._current:
            return
        self._current = index
        target = self._cell_x(index)
        ms = theme.motion_ms("segment") if animate else 0
        self._anim.stop()
        if ms == 0:
            self._block_x = target
            self.update()
            return
        self._anim.setDuration(ms)
        self._anim.setStartValue(self._block_x)
        self._anim.setEndValue(target)
        self._anim.start()

    @property
    def sliding(self) -> bool:
        return self._anim.state() == QVariantAnimation.State.Running

    # --- 幾何 ---

    def _wanted_width(self) -> int:
        style = tokens.TYPE["label"]
        longest = max((text_width(text, style.px, 700) for text, _ in self._items), default=0.0)
        return math.ceil(max(SIZE["seg_min_w"], len(self._items) * longest + SIZE["seg_extra_w"]))

    def _cell_w(self) -> float:
        return (self.width() - 2 * SIZE["seg_pad"]) / max(len(self._items), 1)

    def _cell_x(self, index: int) -> float:
        return SIZE["seg_pad"] + index * self._cell_w()

    def _index_at(self, x: float) -> int:
        if not self._items:
            return -1
        index = int((x - SIZE["seg_pad"]) // self._cell_w())
        return index if 0 <= index < len(self._items) else -1

    def _on_slide(self, value: object) -> None:
        if isinstance(value, float):
            self._block_x = value
            self.update()

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        if not self.sliding:
            self._block_x = self._cell_x(self._current)

    # --- 互動 ---

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        self._hover = self._index_at(event.position().x())
        self.update()

    def leaveEvent(self, event: QEvent) -> None:
        self._hover = -1
        self.update()

    def mousePressEvent(self, event: QMouseEvent) -> None:
        index = self._index_at(event.position().x())
        if index >= 0 and self._items[index][1] and index != self._current:
            self.set_current(index)
            self.selected.emit(index)

    def keyPressEvent(self, event: QKeyEvent) -> None:
        step = {Qt.Key.Key_Left: -1, Qt.Key.Key_Right: 1}.get(Qt.Key(event.key()), 0)
        index = self._current + step
        if step and 0 <= index < len(self._items) and self._items[index][1]:
            self.set_current(index, animate=False)
            self.selected.emit(index)
        elif not step:
            super().keyPressEvent(event)

    # --- 繪製 ---

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        track = QRectF(self.rect())
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(tokens.SEG_TRACK))
        painter.drawRoundedRect(track, RADIUS["seg"], RADIUS["seg"])
        pad = SIZE["seg_pad"]
        cell_w = self._cell_w()
        height = self.height() - 2 * pad
        if self._hover >= 0 and self._hover != self._current and self._items[self._hover][1]:
            painter.setBrush(QColor(tokens.SEG_HOVER))
            painter.drawRoundedRect(
                QRectF(self._cell_x(self._hover), pad, cell_w, height),
                RADIUS["seg_block"], RADIUS["seg_block"],
            )  # fmt: skip
        if self._items:
            block = QRectF(self._block_x, pad, cell_w, height)
            paint.soft_shadow(
                painter, block.x(), block.y(), block.width(), block.height(),
                RADIUS["seg_block"], tokens.SHADOW["seg"],
            )  # fmt: skip
            painter.setBrush(QColor(tokens.CARD_BG))
            painter.drawRoundedRect(block, RADIUS["seg_block"], RADIUS["seg_block"])
        style = tokens.TYPE["label"]
        for i, (text, enabled) in enumerate(self._items):
            paint.draw_text(
                painter, self._cell_x(i), 0, text, style.px,
                tokens.INK if enabled else tokens.TEXT_DISABLED,
                700 if i == self._current else 400, w=cell_w, h=self.height(), align="c",
            )  # fmt: skip
        if self.hasFocus():
            _focus_ring(painter, track, RADIUS["seg"])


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
_MENU_MARGIN = 16


class PopupMenu(QWidget):
    """彈出選單 (規格 §2): 自訂的無框彈出視窗, 全部自繪

    不用 QMenu: 要的外觀 (圓角 10、1px 框、menu 陰影、左側勾、兩行項目、底部說明列)
    與 120ms 縮放 + 淡入, QSS 的 QMenu 都做不到。項目用 add_item / add_separator / add_note 加,
    popup(anchor) 顯示; 點選後淡出 80ms 並發 triggered(key)。支援上下鍵、Enter、Esc。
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
                width = text_width(e.title, s.px, 600 if e.bold else 400) + SPACE["lg"]
                width += SIZE["dot"] + SPACE["sm"] if e.dot else 0
            else:
                width = SIZE["menu_text_x"] + max(
                    text_width(e.title, t.px, t.weight), text_width(e.subtitle, s.px, s.weight)
                )
                if e.shortcut:
                    width += SPACE["xxl"] + text_width(e.shortcut, s.px, 400)
                width += SPACE["md"]
            widest = max(widest, width)
        return math.ceil(max(SIZE["menu_min_w"], widest + 2 * SIZE["menu_pad"]))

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

    def popup(self, anchor: QWidget, align: str = "left") -> None:
        """顯示在 anchor 下方 (align: left 對齊左緣, right 對齊右緣)"""
        body = self.body_size()
        self.resize(body.width() + 2 * _MENU_MARGIN, body.height() + 2 * _MENU_MARGIN)
        below = anchor.mapToGlobal(QPoint(0, anchor.height() + SPACE["xs"]))
        left = below.x() if align == "left" else below.x() + anchor.width() - body.width()
        self.move(left - _MENU_MARGIN, below.y() - _MENU_MARGIN)
        anchor_x = anchor.width() / 2 if align == "left" else body.width() - anchor.width() / 2
        self._origin = QPointF(_MENU_MARGIN + min(anchor_x, body.width()), _MENU_MARGIN)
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
        painter.setBrush(QColor(tokens.CARD_BG))
        painter.drawRoundedRect(rect.adjusted(0.5, 0.5, -0.5, -0.5), RADIUS["menu"], RADIUS["menu"])
        t, s = tokens.TYPE["menu_title"], tokens.TYPE["menu_sub"]
        for i, (entry, row) in enumerate(zip(self._entries, self._row_rects(), strict=True)):
            if entry.kind == "separator":
                painter.setPen(QPen(QColor(tokens.SEPARATOR), 1))
                painter.drawLine(
                    QPointF(row.left(), row.center().y()), QPointF(row.right(), row.center().y())
                )
                continue
            if entry.kind == "note":
                self._paint_note(painter, entry, row)
                continue
            if i == self._hover and entry.enabled:
                painter.setPen(Qt.PenStyle.NoPen)
                painter.setBrush(QColor(tokens.HOVER))
                painter.drawRoundedRect(row, RADIUS["menu_item"], RADIUS["menu_item"])
            fg = tokens.INK if entry.enabled else tokens.TEXT_DISABLED
            text_x = row.left() + SIZE["menu_text_x"] - SIZE["menu_pad"]
            if entry.checked:
                icons.paint(
                    painter, "check", _MENU_MARGIN + SIZE["menu_check_x"],
                    row.center().y() - SIZE["icon"] / 2, SIZE["icon"], fg,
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
            600 if entry.bold else 400, h=row.height(),
        )  # fmt: skip
