"""共用元件: 按鈕、路徑欄、狀態圓點、橫幅、分段切換、狀態列提示

Shared widgets. Look and feel comes from theme.py's QSS through dynamic properties
(role / kind / error); this file only sets the properties and the behavior.
"""

from PySide6.QtCore import QDir, QEvent, QRectF, QSize, Qt, QTimer, QVariantAnimation, Signal
from PySide6.QtGui import (
    QColor,
    QEnterEvent,
    QIcon,
    QMouseEvent,
    QPainter,
    QPaintEvent,
    QPen,
    QPixmap,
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
    QVBoxLayout,
    QWidget,
)

from src.ui import icons, theme, tokens
from src.ui.tokens import ANALYSIS_SIZE, SIZE, SPACE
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


# --- 路徑欄 ---


class PathField(QLineEdit):
    """可直接貼上路徑的欄位: 按 Enter 或離開欄位時發 committed(text)

    離開欄位時只在內容改過才發; Enter 一律發 (使用者想重新驗證)。
    set_path() 是程式填值, 不發訊號。
    """

    committed = Signal(str)

    def __init__(self, placeholder: str | None = None, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setPlaceholderText(placeholder if placeholder is not None else tr("尚未選擇"))
        self.setClearButtonEnabled(False)
        self._committed = ""
        self.returnPressed.connect(self._on_enter)
        self.editingFinished.connect(self._on_leave)

    def path(self) -> str:
        """目前文字 (去掉前後空白與貼上時常帶的引號; 一律是系統分隔符號, Windows 為反斜線)"""
        return QDir.toNativeSeparators(self.text().strip().strip('"'))

    def set_path(self, text: str) -> None:
        """程式填值 (不發 committed); 顯示與回傳都用系統分隔符號, 記錄裡讀回的正斜線也會轉"""
        self.setText(QDir.toNativeSeparators(text))
        self._committed = self.path()

    def _normalize_display(self) -> None:
        """使用者貼上正斜線路徑時, 確認後把欄位內容改成系統分隔符號"""
        native = self.path()
        if native and self.text() != native:
            self.setText(native)

    def set_error(self, error: bool) -> None:
        """切換錯誤框 (下方的錯誤文字由頁面自己顯示)"""
        set_prop(self, "error", error)

    def _on_enter(self) -> None:
        self._normalize_display()
        self._committed = self.path()
        self.committed.emit(self._committed)

    def _on_leave(self) -> None:
        self._normalize_display()
        if self.path() != self._committed:
            self._committed = self.path()
            self.committed.emit(self._committed)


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
    """工作區頂端的提醒橫幅 (warning / error): 標題、可展開的詳細內容、可關閉"""

    dismissed = Signal()

    def __init__(
        self,
        kind: str,
        title: str,
        detail: str = "",
        dismissible: bool = True,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        if kind not in BANNER_COLORS:
            raise ValueError(f"unsupported banner kind: {kind!r}")
        self.setObjectName("Banner")
        self.setProperty("kind", kind)
        self.kind = kind
        self.setMinimumHeight(SIZE["banner_min_h"])

        outer = QVBoxLayout(self)
        outer.setContentsMargins(SPACE["md"], SPACE["sm"], SPACE["md"], SPACE["sm"])
        outer.setSpacing(SPACE["sm"])
        row = QHBoxLayout()
        row.setSpacing(SPACE["sm"])
        outer.addLayout(row)

        self.icon_label = QLabel()
        self.icon_label.setPixmap(icons.pixmap("alert", BANNER_COLORS[kind]))
        self.icon_label.setFixedSize(SIZE["icon"], SIZE["icon"])
        self.title_label = label(title, "title", wrap=True)
        self.title_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        row.addWidget(self.icon_label, 0, Qt.AlignmentFlag.AlignVCenter)
        row.addWidget(self.title_label, 1)

        self.detail_button: QPushButton | None = None
        self.detail_edit: QPlainTextEdit | None = None
        if detail:
            self.detail_button = text_button(tr("詳細"))
            self.detail_button.clicked.connect(self.toggle_detail)
            row.addWidget(self.detail_button)
            self.detail_edit = QPlainTextEdit(detail)
            self.detail_edit.setReadOnly(True)
            self.detail_edit.setFont(self.font())
            # 高度依行數估算, 最多 banner_detail_lines 行 (更長的內容在框內捲動); 此時元件還沒排版, 量不到實際高度
            lines = min(detail.count("\n") + 1, ANALYSIS_SIZE["banner_detail_lines"])
            self.detail_edit.setFixedHeight(lines * tokens.TYPE["body"].line + 2 * SPACE["sm"])
            self.detail_edit.hide()
            outer.addWidget(self.detail_edit)

        self.close_button: QPushButton | None = None
        if dismissible:
            self.close_button = make_button("", "text", "cross", tooltip=tr("這次不再顯示"))
            self.close_button.setFixedSize(SIZE["button_h"] - 4, SIZE["button_h"] - 4)
            self.close_button.clicked.connect(self._dismiss)
            row.addWidget(self.close_button)

    @property
    def expanded(self) -> bool:
        """詳細內容是否展開"""
        return self.detail_edit is not None and not self.detail_edit.isHidden()

    def toggle_detail(self) -> None:
        """展開或收合詳細內容 (不做動畫: 版面高度動畫會讓整個 layout 每格重算)"""
        if self.detail_edit is None or self.detail_button is None:
            return
        show = not self.expanded
        self.detail_edit.setVisible(show)
        self.detail_button.setText(tr("收合") if show else tr("詳細"))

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

    @property
    def phase(self) -> str:
        """目前階段 (idle / in / hold / out), 測試用"""
        return self._phase
