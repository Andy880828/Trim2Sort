"""側邊欄: 標誌、模式標題、導覽項目、切換入口、蝦虎陪伴區、頁尾

Sidebar: logo, mode title, navigation items, mode switch entry, goby companion zone, footer.

側邊欄只負責畫與發訊號; 內容 (分頁清單、句子、版本) 都由主視窗用 set_* 餵進來。
標誌的高度由 SVG 的 viewBox 比例算出, 導覽項目接在標誌下方 (版面不假設標誌高度)。
"""

from dataclasses import dataclass

from PySide6.QtCore import QEvent, QPointF, QRectF, QSize, Qt, QTimer, QVariantAnimation, Signal
from PySide6.QtGui import (
    QColor,
    QEnterEvent,
    QImage,
    QMouseEvent,
    QPainter,
    QPaintEvent,
    QPen,
    QPixmap,
    QResizeEvent,
)
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import QAbstractButton, QFrame, QHBoxLayout, QLabel, QVBoxLayout, QWidget

from src.ui import icons, paint, theme, tokens
from src.ui.fish_lines import Mood, Say
from src.ui.page_base import TAB_ANALYSIS, TAB_DATABASE, TAB_RESULTS, TabSpec
from src.ui.tokens import RADIUS, SIZE, SPACE
from src.ui.widgets import IconButton, label
from src.utils.i18n import tr
from src.utils.path_utils import get_logo_path

# --- 標誌 ---


def load_logo() -> QPixmap:
    """標誌: SVG 依實際像素繪製成寬 SIZE["logo_w"] (高 DPI 下保持清晰), 高依 viewBox 比例"""
    renderer = QSvgRenderer(str(get_logo_path()))
    scale = icons.screen_scale()
    size = renderer.defaultSize()
    width = round(SIZE["logo_w"] * scale)
    height = round(width * size.height() / size.width())
    image = QImage(width, height, QImage.Format.Format_ARGB32_Premultiplied)
    image.fill(Qt.GlobalColor.transparent)
    painter = QPainter(image)
    renderer.render(painter, QRectF(0, 0, width, height))
    painter.end()
    result = QPixmap.fromImage(image)
    result.setDevicePixelRatio(scale)
    return result


TAB_ICONS = {
    TAB_ANALYSIS: "flask",
    TAB_RESULTS: "grid",
    TAB_DATABASE: "database",
}  # 分頁代碼 → 側邊欄圖示

# --- 導覽項目 ---


class NavItem(QAbstractButton):
    """側邊欄的一個項目 (自繪)

    一般項目 (分析、結果): 高 30, 圖示 16 在 x 18、文字在 x 42; 選取 = RAISED 底 + 黃色圖示 + INK 字;
    右側可有灰字計數或執行中黃點。小項目 (切換到 …): 高 28, 14px 圖示、12px faint 字。
    停用時字與圖示變 DISABLED、不能點、沒有 hover。
    """

    def __init__(self, key: str, text: str, icon_name: str, small: bool = False) -> None:
        super().__init__()
        self.key = key
        self.icon_name = icon_name
        self.small = small
        self.selected = False
        self.count: int | None = None
        self.running = False
        self.setText(text)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)
        self.setFixedSize(self.sizeHint())

    def sizeHint(self) -> QSize:
        height = SIZE["nav_switch_h"] if self.small else SIZE["nav_h"]
        return QSize(SIZE["sidebar_w"] - 2 * SIZE["nav_inset"], height)

    def set_state(self, selected: bool, count: int | None, running: bool) -> None:
        """更新選取、右側計數與執行中黃點; 只在有變時重畫"""
        if (selected, count, running) != (self.selected, self.count, self.running):
            self.selected, self.count, self.running = selected, count, running
            self.update()

    def changeEvent(self, event: QEvent) -> None:
        if event.type() == QEvent.Type.EnabledChange:
            self.update()
        super().changeEvent(event)

    def enterEvent(self, event: QEnterEvent) -> None:
        self.update()
        super().enterEvent(event)

    def leaveEvent(self, event: QEvent) -> None:
        self.update()
        super().leaveEvent(event)

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = QRectF(self.rect())
        enabled = self.isEnabled()
        fill = ""
        if (self.selected and not self.small) or (enabled and self.isDown()):
            fill = tokens.RAISED
        elif enabled and self.underMouse():
            fill = tokens.NAV_HOVER
        if fill:
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(fill))
            painter.drawRoundedRect(rect, RADIUS["nav"], RADIUS["nav"])
        style = tokens.TYPE["nav_small" if self.small else "nav"]
        if not enabled:
            fg = icon_color = tokens.TEXT_DISABLED
        elif self.small:
            fg = icon_color = tokens.TEXT_FAINT
        else:
            fg = tokens.INK if self.selected else tokens.TEXT_MUTED
            icon_color = tokens.BRAND_YELLOW if self.selected else tokens.TEXT_MUTED
        inset = SIZE["nav_inset"]
        icon_size = SIZE["nav_switch_icon"] if self.small else SIZE["icon"]
        icon_x = SIZE["nav_icon_x"] - inset + (SIZE["icon"] - icon_size) / 2
        icons.paint(
            painter, self.icon_name, icon_x, (rect.height() - icon_size) / 2, icon_size, icon_color
        )
        text_x = SIZE["nav_text_x"] - inset
        right_pad = SIZE["nav_count_right"] - inset
        paint.draw_text(
            painter, text_x, 0, self.text(), style.px, fg, style.weight,
            w=rect.width() - text_x - SPACE["md"], h=rect.height(), elide=rect.width() - text_x - right_pad,
        )  # fmt: skip
        if enabled and self.count is not None and not self.running:
            meta = tokens.TYPE["meta"]
            paint.draw_text(
                painter, 0, 0, str(self.count), meta.px, tokens.TEXT_FAINT, meta.weight,
                w=rect.width() - right_pad, h=rect.height(), align="r",
            )  # fmt: skip
        if self.running:
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(tokens.BRAND_YELLOW))
            r = SIZE["running_dot"] / 2
            cx = rect.width() - (SIZE["nav_dot_right"] - inset)
            painter.drawEllipse(QPointF(cx, rect.height() / 2), r, r)
        if self.hasFocus():
            half = SIZE["focus_border"] / 2
            painter.setPen(QPen(QColor(tokens.INK), SIZE["focus_border"]))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRoundedRect(
                rect.adjusted(half, half, -half, -half), RADIUS["nav"], RADIUS["nav"]
            )


# --- 蝦虎陪伴區 ---


@dataclass(frozen=True)
class Placement:
    """陪伴區某一刻的版面 (元件座標): 蝦虎圖的矩形、泡泡本體的矩形、尾巴位置 (泡泡寬的比例)"""

    fish: QRectF
    bubble: QRectF
    tail: float


class CompanionZone(QWidget):
    """側邊欄底部的蝦虎與泡泡: 蝦虎水平置中、石頭底邊貼齊底線上 12px, 泡泡在牠上方置中

    換神情與換句用 200ms 交叉淡化。版面公式集中在 placement(), 繪製與測試都從這裡取值。

    點蝦虎 (使用者明確要求的例外, 其餘地方角色不因點擊而反應): 換成「張嘴回望」(cancelling 神情)
    維持 GOBY_REACT_HOLD_MS 再回到原本的神情, 同時整隻 (連石頭) 往上彈 GOBY_BOUNCE_PX 再回原位;
    泡泡不動。反應進行中再點不重複觸發 (不排隊)。換句由頁面決定, 這裡只發 clicked。
    """

    clicked = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._say: Say | None = None
        self._old: Say | None = None
        self._t = 1.0
        self._reacting = False
        self._react_t = 0.0  # 0 是原神情, 1 是張嘴回望
        self._bounce = 0.0
        self._react_hold = QTimer(self)
        self._react_hold.setSingleShot(True)
        self._react_hold.timeout.connect(self._end_react)
        self._react_anim = QVariantAnimation(self)
        self._react_anim.setStartValue(0.0)
        self._react_anim.setEndValue(1.0)
        self._react_anim.valueChanged.connect(self._on_react_step)
        self._bounce_anim = QVariantAnimation(self)
        self._bounce_anim.setEasingCurve(theme.OUT_CUBIC)
        self._bounce_anim.setStartValue(0.0)
        self._bounce_anim.setKeyValueAt(0.5, 1.0)
        self._bounce_anim.setEndValue(0.0)
        self._bounce_anim.valueChanged.connect(self._on_bounce_step)
        self.setMouseTracking(True)
        self._fish_w = SIZE["goby_w"]
        self._anim = QVariantAnimation(self)
        self._anim.setEasingCurve(theme.OUT_CUBIC)
        self._anim.setStartValue(0.0)
        self._anim.setEndValue(1.0)
        self._anim.valueChanged.connect(self._on_step)
        self._anim.finished.connect(self._on_done)
        self.setSizePolicy(self.sizePolicy().horizontalPolicy(), self.sizePolicy().Policy.Expanding)
        self.setMinimumHeight(0)

    @property
    def say(self) -> Say | None:
        return self._say

    @property
    def fading(self) -> bool:
        return self._old is not None

    @property
    def fish_width(self) -> int:
        return self._fish_w

    def set_fish_width(self, width: int) -> None:
        """蝦虎顯示寬 (視窗高 < 600 用較小的); 七種神情共用同一縮放"""
        if width != self._fish_w:
            self._fish_w = width
            self.update()

    def set_say(self, say: Say, animate: bool = True) -> None:
        """換神情與句子 (相同內容不動作)"""
        if self._say is not None and (say.mood, say.text) == (self._say.mood, self._say.text):
            return
        # 淡化到一半被打斷: 舊句 (這次的 _old) 從目前看得到的不透明度接著淡出, 不跳回全不透明
        resume = (
            (1.0 - self._t)
            if self._old is not None and self._anim.state() == QVariantAnimation.State.Running
            else 0.0
        )
        self._anim.stop()
        self._old = self._say
        self._say = say
        ms = theme.motion_ms("bubble") if animate and self._old is not None else 0
        if ms == 0:
            self._on_done()
            return
        self._t = resume
        self._anim.setStartValue(resume)
        self._anim.setDuration(max(1, round(ms * (1.0 - resume))))
        self._anim.start()

    def _on_step(self, value: object) -> None:
        if isinstance(value, float):
            self._t = value
            self.update()

    def _on_done(self) -> None:
        self._old = None
        self._t = 1.0
        self.update()

    def placement(self, say: Say) -> Placement:
        """依目前寬高與蝦虎寬算出該神情的蝦虎矩形與泡泡矩形"""
        art = paint.fish_art()
        width = float(self._fish_w)
        origin_x = (self.width() - width) / 2
        origin_y = self.height() - SIZE["goby_bottom"] - width * art.aspect
        fish = art.bounds(width, say.mood).translated(origin_x, origin_y)
        head_x = origin_x + art.head_x(width, say.mood)
        max_w = float(self.width() - 2 * SIZE["sidebar_pad"])
        bw, bh = paint.bubble_size(say.text, max_w)
        bx = (self.width() - bw) / 2
        by = fish.top() - SIZE["bubble_gap"] - bh
        low, high = SIZE["bubble_tail_min_pct"] / 100, SIZE["bubble_tail_max_pct"] / 100
        tail = min(high, max(low, (head_x - bx) / bw))
        return Placement(fish, QRectF(bx, by, bw, bh), tail)

    # --- 點擊 ---

    def _fish_rect(self) -> QRectF:
        return self.placement(self._say).fish if self._say is not None else QRectF()

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        over = self._fish_rect().contains(event.position())
        self.setCursor(Qt.CursorShape.PointingHandCursor if over else Qt.CursorShape.ArrowCursor)
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.LeftButton and self._fish_rect().contains(
            event.position()
        ):
            self.click()
        super().mouseReleaseEvent(event)

    def click(self) -> None:
        """蝦虎被點 (滑鼠點到牠身上, 測試也直接呼叫): 做表情與小動作, 並通知外殼 (換句由頁面決定)"""
        self.react()
        self.clicked.emit()

    def react(self) -> None:
        """換成張嘴回望一小段時間並彈一下; 反應進行中不重複觸發"""
        if self._reacting or self._say is None:
            return
        self._reacting = True
        fade = theme.motion_ms("bubble")
        self._react_anim.stop()
        self._react_anim.setDuration(max(1, fade))
        if fade == 0:
            self._react_t = 1.0  # 系統關閉動畫: 只換表情, 不淡化、不位移
        else:
            self._react_anim.setDirection(QVariantAnimation.Direction.Forward)
            self._react_anim.start()
            self._bounce_anim.stop()
            self._bounce_anim.setDuration(theme.motion_ms("goby_bounce"))
            self._bounce_anim.start()
        self._react_hold.start(tokens.GOBY_REACT_HOLD_MS)
        self.update()

    @property
    def reacting(self) -> bool:
        return self._reacting

    def _end_react(self) -> None:
        if theme.motion_ms("bubble") == 0:
            self._finish_react()
            return
        self._react_anim.stop()
        self._react_anim.setDirection(QVariantAnimation.Direction.Backward)
        self._react_anim.setDuration(theme.motion_ms("bubble"))
        self._react_anim.finished.connect(self._finish_react_once)
        self._react_anim.start()

    def _finish_react_once(self) -> None:
        self._react_anim.finished.disconnect(self._finish_react_once)
        self._finish_react()

    def _finish_react(self) -> None:
        self._reacting = False
        self._react_t = 0.0
        self.update()

    def _on_react_step(self, value: object) -> None:
        if isinstance(value, float):
            self._react_t = value
            self.update()

    def _on_bounce_step(self, value: object) -> None:
        if isinstance(value, float):
            self._bounce = value
            self.update()

    # --- 繪製 ---

    def _fish_layers(self) -> list[tuple[Mood, float]]:
        """蝦虎各層 (神情, 不透明度): 換句的交叉淡化, 或點擊反應的神情淡入淡出; 同神情不疊兩層"""
        assert self._say is not None
        if self._reacting:
            base = self._say.mood
            if base is Mood.CANCELLING:
                return [(base, 1.0)]
            return [(base, 1 - self._react_t), (Mood.CANCELLING, self._react_t)]
        if self._old is not None and self._old.mood is not self._say.mood:
            return [(self._old.mood, 1 - self._t), (self._say.mood, self._t)]
        return [(self._say.mood, 1.0)]

    def _bubble_layers(self) -> list[tuple[Say, float]]:
        assert self._say is not None
        if self._old is not None and self._old.text != self._say.text:
            return [(self._old, 1 - self._t), (self._say, self._t)]
        return [(self._say, 1.0)]

    def paintEvent(self, event: QPaintEvent) -> None:
        if self._say is None:
            return
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        art = paint.fish_art()
        width = float(self._fish_w)
        origin_x = (self.width() - width) / 2
        origin_y = self.height() - SIZE["goby_bottom"] - width * art.aspect
        lift = tokens.GOBY_BOUNCE_PX * self._bounce
        for mood, opacity in self._fish_layers():
            painter.setOpacity(opacity)
            paint.fish(painter, origin_x, origin_y - lift, width, mood)
        max_w = float(self.width() - 2 * SIZE["sidebar_pad"])
        for say, opacity in self._bubble_layers():
            place = self.placement(say)
            painter.setOpacity(opacity)
            paint.bubble(
                painter, place.bubble.x(), place.bubble.y(), max_w, say.text, "down", place.tail
            )

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self.update()


# --- 頁尾 ---


class VersionButton(QAbstractButton):
    """頁尾左側的「v5.0.0」+ 工具狀態點; 點開是版本選單"""

    def __init__(self) -> None:
        super().__init__()
        self._dot = tokens.SUCCESS
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)

    def set_version(self, text: str, dot_color: str) -> None:
        """text 是 "v5.0.0"; dot_color 是工具狀態點 (全正常 SUCCESS, 有問題 ERROR)"""
        self.setText(text)
        self._dot = dot_color
        self.setFixedSize(self.sizeHint())
        self.update()

    def sizeHint(self) -> QSize:
        style = tokens.TYPE["nav_small"]
        pad = SIZE["nav_icon_x"] - SIZE["nav_inset"]
        width = (
            pad
            + paint.text_width(self.text(), style.px, style.weight)
            + SIZE["footer_dot_gap"]
            + SIZE["footer_dot"]
            + pad
        )
        return QSize(round(width), SIZE["nav_switch_h"])

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = QRectF(self.rect())
        if self.underMouse() or self.isDown():
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(tokens.NAV_HOVER))
            painter.drawRoundedRect(rect, RADIUS["nav"], RADIUS["nav"])
        style = tokens.TYPE["nav_small"]
        pad = SIZE["nav_icon_x"] - SIZE["nav_inset"]
        advance = paint.draw_text(
            painter, pad, 0, self.text(), style.px, tokens.TEXT_FAINT, style.weight, h=rect.height()
        )
        radius = SIZE["footer_dot"] / 2
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(self._dot))
        painter.drawEllipse(
            QPointF(pad + advance + SIZE["footer_dot_gap"] + radius, rect.height() / 2),
            radius,
            radius,
        )
        if self.hasFocus():
            half = SIZE["focus_border"] / 2
            painter.setPen(QPen(QColor(tokens.INK), SIZE["focus_border"]))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRoundedRect(
                rect.adjusted(half, half, -half, -half), RADIUS["nav"], RADIUS["nav"]
            )


class Footer(QWidget):
    """頁尾 (高 44, 上緣 1px EDGE): 左版本 + 工具狀態點, 右使用說明與語言圖示鈕"""

    def __init__(self) -> None:
        super().__init__()
        self.setFixedHeight(SIZE["footer_h"])
        row = QHBoxLayout(self)
        row.setContentsMargins(SIZE["nav_inset"], SIZE["border"], SIZE["footer_right"], 0)
        row.setSpacing(SIZE["footer_btn_gap"])
        self.version_button = VersionButton()
        self.help_button = IconButton("help", tr("使用說明"))
        self.language_button = IconButton("globe", tr("語言"))
        row.addWidget(self.version_button)
        row.addStretch(1)
        row.addWidget(self.help_button)
        row.addWidget(self.language_button)

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setPen(QPen(QColor(tokens.EDGE), SIZE["border"]))
        painter.drawLine(QPointF(0, 0.5), QPointF(self.width() - 1, 0.5))


# --- 側邊欄 ---


class Rail(QFrame):
    """側邊欄 (固定寬 200, 右緣 1px EDGE)

    訊號:
        tab_selected(key): 使用者點了導覽項目。
        switch_requested(): 使用者點了「切換到 …」。
        mode_selected(key): 使用者點了另一個主要入口 (NGS 或資料庫; 與分頁項目同樣大小, 在分頁之後)。
        version_clicked() / language_clicked() / guide_requested(): 頁尾; 選單由主視窗建立並以
            version_anchor / language_anchor 為錨點。
    """

    tab_selected = Signal(str)
    switch_requested = Signal()
    mode_selected = Signal(str)
    version_clicked = Signal()
    language_clicked = Signal()
    guide_requested = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("Rail")
        self.setFixedWidth(SIZE["sidebar_w"])
        self._items: dict[str, NavItem] = {}
        self._entries: dict[str, NavItem] = {}
        self._tabs: list[TabSpec] = []
        self._current = ""
        self._running = False

        root = QVBoxLayout(self)
        root.setContentsMargins(0, SIZE["sidebar_pad"], 0, 0)
        root.setSpacing(0)

        self.logo_label = QLabel()
        self.logo_label.setPixmap(load_logo())
        self.logo_label.setContentsMargins(SIZE["sidebar_pad"], 0, SIZE["sidebar_pad"], 0)
        self.logo_label.setFixedHeight(
            round(self.logo_label.pixmap().height() / icons.screen_scale())
        )
        root.addWidget(self.logo_label)
        root.addSpacing(SIZE["logo_title_gap"])

        self.title_label = label("", "section")
        self.title_label.setContentsMargins(SIZE["sidebar_pad"], 0, 0, 0)
        self.title_label.setFixedHeight(tokens.TYPE["section"].line)
        root.addWidget(self.title_label)
        root.addSpacing(SIZE["title_nav_gap"])

        self.nav = QVBoxLayout()
        self.nav.setContentsMargins(SIZE["nav_inset"], 0, SIZE["nav_inset"], 0)
        self.nav.setSpacing(SIZE["nav_gap"])
        root.addLayout(self.nav)
        root.addSpacing(SIZE["nav_switch_gap"] + SIZE["nav_gap"])

        self.entries = QVBoxLayout()
        self.entries.setContentsMargins(SIZE["nav_inset"], 0, SIZE["nav_inset"], 0)
        self.entries.setSpacing(SIZE["nav_gap"])
        root.addLayout(self.entries)
        root.addSpacing(SIZE["nav_switch_gap"] + SIZE["nav_gap"])

        switch_row = QVBoxLayout()
        switch_row.setContentsMargins(SIZE["nav_inset"], 0, SIZE["nav_inset"], 0)
        self.switch_item = NavItem("switch", "", "wave", small=True)
        self.switch_item.clicked.connect(self.switch_requested)
        switch_row.addWidget(self.switch_item)
        root.addLayout(switch_row)

        self.companion = CompanionZone()
        root.addWidget(self.companion, 1)

        self.footer = Footer()
        root.addWidget(self.footer)
        self.footer.version_button.clicked.connect(self.version_clicked)
        self.footer.language_button.clicked.connect(self.language_clicked)
        self.footer.help_button.clicked.connect(self.guide_requested)

    # --- 錨點 ---

    @property
    def version_anchor(self) -> QWidget:
        return self.footer.version_button

    @property
    def language_anchor(self) -> QWidget:
        return self.footer.language_button

    # --- 內容 (由主視窗餵入) ---

    def set_mode(self, title: str, switch_text: str, switch_icon: str) -> None:
        """模式標題與「切換到 …」入口 (已翻譯)"""
        self.title_label.setText(title)
        self.switch_item.setText(switch_text)
        self.switch_item.icon_name = switch_icon
        self.switch_item.update()

    def set_tabs(self, tabs: list[TabSpec], current: str) -> None:
        """導覽項目 (標籤、計數、停用); 項目的圖示依分頁代碼決定"""
        keys = [tab.key for tab in tabs]
        if keys != list(self._items):
            while self.nav.count():
                item = self.nav.takeAt(0)
                if item is not None and (widget := item.widget()) is not None:
                    widget.hide()  # deleteLater 要等事件迴圈; 先藏起來才不會殘留在畫面上
                    widget.deleteLater()
            self._items = {}
            for tab in tabs:
                nav = NavItem(tab.key, tab.label, TAB_ICONS.get(tab.key, "flask"))
                nav.clicked.connect(lambda _checked=False, k=tab.key: self.tab_selected.emit(k))
                self.nav.addWidget(nav)
                self._items[tab.key] = nav
        self._tabs, self._current = list(tabs), current
        self._refresh()

    def set_entries(self, entries: list[tuple[str, str, str]]) -> None:
        """其他主要入口 (類型代碼, 已翻譯名稱, 圖示); 內容沒變就不重建"""
        if [(k, i.text(), i.icon_name) for k, i in self._entries.items()] == entries:
            return
        while self.entries.count():
            item = self.entries.takeAt(0)
            if item is not None and (widget := item.widget()) is not None:
                widget.hide()
                widget.deleteLater()
        self._entries = {}
        for key, text, icon_name in entries:
            entry = NavItem(key, text, icon_name)
            entry.clicked.connect(lambda _checked=False, k=key: self.mode_selected.emit(k))
            self.entries.addWidget(entry)
            self._entries[key] = entry
        self._refresh()

    def set_running(self, running: bool) -> None:
        """目前頁面分析中: 「分析」旁黃點、「結果」與切換入口停用"""
        self._running = running
        self._refresh()

    def _refresh(self) -> None:
        for tab in self._tabs:
            item = self._items[tab.key]
            item.setText(tab.label)
            item.setEnabled(tab.enabled)
            item.set_state(
                tab.key == self._current,
                tab.count,
                self._running and tab.key == TAB_ANALYSIS,
            )
        self.switch_item.setEnabled(not self._running)
        for entry in self._entries.values():
            entry.setEnabled(not self._running)

    def set_say(self, say: Say, animate: bool = True) -> None:
        self.companion.set_say(say, animate)

    def set_small_goby(self, small: bool) -> None:
        """視窗高 < 600 時蝦虎縮小"""
        self.companion.set_fish_width(SIZE["goby_w_small" if small else "goby_w"])

    def set_version(self, text: str, dot_color: str) -> None:
        self.footer.version_button.set_version(text, dot_color)

    # --- 取得 (測試與主視窗用) ---

    def item(self, key: str) -> NavItem:
        return self._items[key]

    def entry(self, key: str) -> NavItem:
        """其他主要入口的項目 (測試與主視窗用)"""
        return self._entries[key]

    @property
    def entry_keys(self) -> list[str]:
        return list(self._entries)

    @property
    def tab_keys(self) -> list[str]:
        return list(self._items)

    @property
    def mood(self) -> Mood | None:
        say = self.companion.say
        return say.mood if say else None
