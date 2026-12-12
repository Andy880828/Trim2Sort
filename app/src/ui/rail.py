"""左欄: 標誌、類型項、中文名對照表區、連結、語言切換、版本

Left rail: logo, mode items, Chinese-name table card, links, language switch, version.
"""

from dataclasses import dataclass
from datetime import datetime
from enum import StrEnum
from pathlib import Path

from PySide6.QtCore import QEvent, QPointF, QRectF, QSize, Qt, Signal
from PySide6.QtGui import (
    QColor,
    QEnterEvent,
    QFontMetrics,
    QImage,
    QPainter,
    QPaintEvent,
    QPen,
    QPixmap,
)
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import (
    QAbstractButton,
    QFrame,
    QHBoxLayout,
    QLabel,
    QVBoxLayout,
    QWidget,
)

from src.ui import icons, theme, tokens
from src.ui.tokens import RADIUS, RAIL_CARD_PAD_X, RAIL_PAD_TOP, RAIL_PAD_X, SIZE, SPACE
from src.ui.widgets import Segmented, StatusDot, divider, label, make_button
from src.utils.excel_utils import REF_STALE_AFTER_DAYS
from src.utils.i18n import LANGUAGES, N_, get_language, tr
from src.utils.path_utils import get_logo_path

# 類型項內部距離
_ITEM_PAD_X = 12  # 項目左右內距
_ITEM_ICON_GAP = 8  # 圖示與文字間距
_ITEM_SUB_ALPHA = 0.7  # 目前項的副標: INK 70%

MODE_SUBTITLES = {
    "ngs": N_("eDNA · 配對端 FASTQ"),
    "sanger": N_("ab1 定序檔"),
}
MODE_TITLES = {"ngs": "NGS", "sanger": "Sanger"}  # 專有名詞, 兩種語言相同


def _blend(fg: str, bg: str, alpha: float) -> QColor:
    a, b = QColor(fg), QColor(bg)
    return QColor(
        round(a.red() * alpha + b.red() * (1 - alpha)),
        round(a.green() * alpha + b.green() * (1 - alpha)),
        round(a.blue() * alpha + b.blue() * (1 - alpha)),
    )


class ModeItem(QAbstractButton):
    """左欄類型項: 圖示 + 標題 + 副標, 自繪; 目前項黃底黑字, 其餘深底淺字"""

    def __init__(
        self, mode: str, title: str, subtitle: str, icon_name: str, parent: QWidget | None = None
    ) -> None:
        super().__init__(parent)
        self.mode = mode
        self._title = title
        self._subtitle = subtitle
        self._icon_name = icon_name
        self._running = False
        self.setCheckable(True)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setFixedHeight(SIZE["rail_item_h"])

    def set_running(self, running: bool) -> None:
        """另一頁在分析時顯示右側小圓點 (同時也是 tooltip 的由來)"""
        self._running = running
        self.update()

    @property
    def running(self) -> bool:
        return self._running

    def sizeHint(self) -> QSize:
        return QSize(SIZE["rail_w"] - 2 * SPACE["sm"], SIZE["rail_item_h"])

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = QRectF(self.rect())
        checked = self.isChecked()
        if checked:
            background = QColor(tokens.BRAND_YELLOW)
            title_color = QColor(tokens.INK)
            sub_color = _blend(tokens.INK, tokens.BRAND_YELLOW, _ITEM_SUB_ALPHA)
            icon_color = tokens.INK
        else:
            background = QColor(tokens.RAIL_BG)
            if self.isDown():
                background = QColor(tokens.RAIL_PRESS)
            elif self.underMouse():
                background = QColor(tokens.RAIL_HOVER)
            title_color = QColor(tokens.RAIL_TEXT)
            sub_color = QColor(tokens.RAIL_MUTED)
            icon_color = tokens.RAIL_TEXT
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(background)
        radius = RADIUS["panel"]
        painter.drawRoundedRect(rect, radius, radius)
        if self.hasFocus():
            half = SIZE["focus_border"] / 2
            ring = tokens.RAIL_TEXT if checked else tokens.BRAND_YELLOW
            painter.setPen(QPen(QColor(ring), SIZE["focus_border"]))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRoundedRect(rect.adjusted(half, half, -half, -half), radius, radius)

        icon_size = SIZE["icon"]
        icon_x = _ITEM_PAD_X
        painter.drawPixmap(
            QPointF(icon_x, (self.height() - icon_size) / 2),
            icons.pixmap(self._icon_name, icon_color, icon_size),
        )
        text_x = icon_x + icon_size + _ITEM_ICON_GAP
        text_w = self.width() - text_x - _ITEM_PAD_X
        title_font, sub_font = theme.font("rail_item"), theme.font("rail_sub")
        title_h, sub_h = tokens.TYPE["rail_item"].line, tokens.TYPE["rail_sub"].line
        top = (self.height() - title_h - sub_h) / 2
        painter.setFont(title_font)
        painter.setPen(title_color)
        painter.drawText(
            QRectF(text_x, top, text_w, title_h),
            Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter,
            self._title,
        )
        painter.setFont(sub_font)
        painter.setPen(sub_color)
        painter.drawText(
            QRectF(text_x, top + title_h, text_w, sub_h),
            Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter,
            self._subtitle,
        )
        if self._running:
            dot = SIZE["running_dot"]
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(tokens.INK if checked else tokens.BRAND_YELLOW))
            painter.drawEllipse(
                QRectF(self.width() - _ITEM_PAD_X - dot, (self.height() - dot) / 2, dot, dot)
            )

    def enterEvent(self, event: QEnterEvent) -> None:
        self.update()
        super().enterEvent(event)

    def leaveEvent(self, event: QEvent) -> None:
        self.update()
        super().leaveEvent(event)


# --- 中文名對照表區 ---


class RefState(StrEnum):
    """對照表狀態 (決定圓點顏色與文字)"""

    OK = "ok"
    STALE = "stale"
    UNDATED = "undated"
    MISSING = "missing"


@dataclass(frozen=True)
class RefStatus:
    """對照表區要顯示的內容 (已翻譯): 主文字、可選的第二行 (產生日期, 或找不到時的後果說明)、tooltip"""

    state: RefState
    text: str
    second_line: str | None
    tooltip: str | None


# 狀態 → 左欄圓點顏色 (唯一決定點)
REF_DOT_COLORS: dict[RefState, str] = {
    RefState.OK: tokens.RAIL_DOT_OK,
    RefState.STALE: tokens.RAIL_DOT_WARN,
    RefState.UNDATED: tokens.RAIL_MUTED,
    RefState.MISSING: tokens.RAIL_DOT_ERROR,
}


def classify_ref(
    path: str, generated_at: datetime | None, today: datetime | None = None
) -> RefStatus:
    """判斷對照表狀態: 路徑空白或檔案不在 → 找不到; 沒有日期 → 無日期; 超過 REF_STALE_AFTER_DAYS → 過期"""
    if not path or not Path(path).is_file():
        # 拆成兩行: 窄欄裡一整句會斷在「中文名」中間
        return RefStatus(RefState.MISSING, tr("找不到對照表"), tr("結果不會有中文名"), None)
    if generated_at is None:
        return RefStatus(RefState.UNDATED, tr("沒有產生日期"), None, None)
    date_text = tr("產生於 {date}", date=generated_at.strftime("%Y-%m-%d"))
    age = ((today or datetime.now()) - generated_at).days
    if age > REF_STALE_AFTER_DAYS:
        return RefStatus(
            RefState.STALE,
            tr("已 {days} 天未更新", days=age),
            date_text,
            tr("超過一年沒有重新產生, 對不上的物種會變多。更新方式見使用說明。"),
        )
    return RefStatus(RefState.OK, date_text, None, None)


class RefTableCard(QWidget):
    """對照表區: 檔名、狀態點與日期、補充表 / 更換按鈕"""

    supplement_clicked = Signal()
    change_clicked = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.status: RefStatus | None = None
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(SPACE["xs"])

        layout.addWidget(label(tr("中文名對照表"), "section"))
        self.name_label = label("", wrap=False)
        self.name_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        layout.addWidget(self.name_label)
        self.manual_label = label(tr("(手動選擇)"), "muted")
        layout.addWidget(self.manual_label)

        row = QHBoxLayout()
        row.setSpacing(SPACE["sm"])
        self.dot = StatusDot()
        self.status_label = label("", wrap=True)
        dot_column = QVBoxLayout()
        dot_column.setContentsMargins(0, (tokens.TYPE["small"].line - SIZE["dot"]) // 2, 0, 0)
        dot_column.addWidget(self.dot)
        dot_column.addStretch(1)
        row.addLayout(dot_column)
        row.addWidget(self.status_label, 1)
        layout.addLayout(row)
        self.date_label = label("", "muted")
        layout.addWidget(self.date_label)

        buttons = QHBoxLayout()
        buttons.setSpacing(SPACE["sm"])
        self.supplement_button = make_button(
            tr("補充表"),
            "rail",
            tooltip=tr("開啟補充表 (ref/custom_ref.xlsx); 已填的欄位優先於對照表"),
        )
        self.change_button = make_button(
            tr("更換"),
            "rail",
            tooltip=tr("本次改用其他對照表 (NGS 與 Sanger 共用, 重開程式後恢復自動選擇)"),
        )
        buttons.addWidget(self.supplement_button, 1)
        buttons.addWidget(self.change_button, 1)
        layout.addSpacing(SPACE["xs"])
        layout.addLayout(buttons)
        self.supplement_button.clicked.connect(self.supplement_clicked)
        self.change_button.clicked.connect(self.change_clicked)
        self.set_ref("", None, False)

    def set_ref(
        self,
        path: str,
        generated_at: datetime | None,
        manual: bool,
        today: datetime | None = None,
    ) -> RefStatus:
        """更新顯示; 回傳判斷結果 (狀態、文字)"""
        status = classify_ref(path, generated_at, today)
        self.status = status
        filename = Path(path).name if path else ""
        width = SIZE["rail_w"] - 2 * RAIL_CARD_PAD_X
        metrics = QFontMetrics(self.name_label.font())
        self.name_label.setText(metrics.elidedText(filename, Qt.TextElideMode.ElideMiddle, width))
        self.name_label.setVisible(bool(filename))
        self.name_label.setToolTip(path)
        self.manual_label.setVisible(bool(filename) and manual)
        self.dot.set_color(REF_DOT_COLORS[status.state])
        self.status_label.setText(status.text)
        self.status_label.setToolTip(status.tooltip or "")
        self.dot.setToolTip(status.tooltip or "")
        self.date_label.setText(status.second_line or "")
        self.date_label.setVisible(bool(status.second_line))
        return status


# --- 左欄 ---


def load_logo() -> QPixmap:
    """標誌: SVG 依實際像素繪製成高 SIZE["logo_h"] (高 DPI 下保持清晰), 寬依 SVG 長寬比"""
    renderer = QSvgRenderer(str(get_logo_path()))
    scale = icons.screen_scale()
    size = renderer.defaultSize()
    height = round(SIZE["logo_h"] * scale)
    width = round(height * size.width() / size.height())
    image = QImage(width, height, QImage.Format.Format_ARGB32_Premultiplied)
    image.fill(Qt.GlobalColor.transparent)
    painter = QPainter(image)
    renderer.render(painter, QRectF(0, 0, width, height))
    painter.end()
    result = QPixmap.fromImage(image)
    result.setDevicePixelRatio(scale)
    return result


class Rail(QFrame):
    """左欄 (固定寬 208)"""

    mode_selected = Signal(str)
    guide_requested = Signal()
    changelog_requested = Signal()
    report_requested = Signal()
    supplement_requested = Signal()
    change_ref_requested = Signal()
    language_selected = Signal(str)

    def __init__(self, version_label: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("Rail")
        self.setFixedWidth(SIZE["rail_w"])
        self.current_mode = ""
        self.running_mode: str | None = None

        root = QVBoxLayout(self)
        root.setContentsMargins(0, RAIL_PAD_TOP, 0, SPACE["md"])
        root.setSpacing(0)

        logo = QLabel()
        logo.setPixmap(load_logo())
        logo.setFixedHeight(SIZE["logo_h"])
        logo.setContentsMargins(RAIL_PAD_X, 0, 0, 0)
        root.addWidget(logo)
        root.addSpacing(SPACE["lg"])

        items = QVBoxLayout()
        items.setContentsMargins(SPACE["sm"], 0, SPACE["sm"], 0)
        items.setSpacing(SPACE["xs"])
        self.items: dict[str, ModeItem] = {}
        for mode, icon_name in (("ngs", "ngs"), ("sanger", "sanger")):
            item = ModeItem(mode, MODE_TITLES[mode], tr(MODE_SUBTITLES[mode]), icon_name)
            item.clicked.connect(lambda _checked=False, m=mode: self.mode_selected.emit(m))
            items.addWidget(item)
            self.items[mode] = item
        root.addLayout(items)
        root.addStretch(1)

        lower = QVBoxLayout()
        lower.setContentsMargins(RAIL_CARD_PAD_X, 0, RAIL_CARD_PAD_X, 0)
        lower.setSpacing(SPACE["lg"])
        self.ref_card = RefTableCard()
        self.ref_card.supplement_clicked.connect(self.supplement_requested)
        self.ref_card.change_clicked.connect(self.change_ref_requested)
        lower.addWidget(self.ref_card)
        lower.addWidget(divider())
        root.addLayout(lower)
        root.addSpacing(SPACE["sm"])

        links = QVBoxLayout()
        links.setContentsMargins(RAIL_CARD_PAD_X, 0, RAIL_CARD_PAD_X, 0)
        links.setSpacing(0)
        self.guide_button = make_button(tr("使用說明"), "rail_link", "file", tokens.RAIL_MUTED)
        self.changelog_button = make_button(tr("更新日誌"), "rail_link", "log", tokens.RAIL_MUTED)
        self.report_button = make_button(
            tr("回報問題"),
            "rail_link",
            "copy",
            tokens.RAIL_MUTED,
            tooltip=tr("複製版本與工具狀態, 貼給維護者"),
        )
        self.guide_button.clicked.connect(self.guide_requested)
        self.changelog_button.clicked.connect(self.changelog_requested)
        self.report_button.clicked.connect(self.report_requested)
        for button in (self.guide_button, self.changelog_button, self.report_button):
            links.addWidget(button)
        root.addLayout(links)
        root.addSpacing(SPACE["sm"])

        footer = QVBoxLayout()
        footer.setContentsMargins(RAIL_PAD_X, 0, RAIL_PAD_X, 0)
        footer.setSpacing(SPACE["sm"])
        self.language_switch = Segmented(list(LANGUAGES.items()), get_language())
        self.language_switch.selected.connect(self.language_selected)
        footer.addWidget(self.language_switch, 0, Qt.AlignmentFlag.AlignLeft)
        self.version_label = label(version_label, "muted", wrap=True)
        self.version_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        footer.addWidget(self.version_label)
        root.addLayout(footer)

    def set_current_mode(self, mode: str) -> None:
        """標示目前的類型 (黃底)"""
        self.current_mode = mode
        for key, item in self.items.items():
            item.setChecked(key == mode)

    def set_running_mode(self, mode: str | None, running_title: str | None = None) -> None:
        """標示正在分析的類型; 另一項的 tooltip 寫明「{mode} 分析進行中」"""
        self.running_mode = mode
        for key, item in self.items.items():
            item.set_running(key == mode)
            item.setToolTip(
                tr("{mode} 分析進行中", mode=running_title or "") if mode and key == mode else ""
            )

    def set_language_enabled(self, enabled: bool) -> None:
        """分析中停用語言切換並附原因"""
        self.language_switch.setEnabled(enabled)
        self.language_switch.setToolTip("" if enabled else tr("分析進行中不能切換語言"))
