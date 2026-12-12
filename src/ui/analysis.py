"""分析頁共用元件與頁面骨架 (NGS 與 Sanger 共用)

Shared pieces of the analysis pages: step rows, pipeline strip, action bar and the page skeleton.

NGS 與 Sanger 的差異 (資料庫列、樣本掃描、輸出提示、開始前檢查、結果呈現) 由子類別實作
AnalysisPage 的 hook; 欄位驗證、動作列狀態、開始 / 取消 / 結束的流程只有這一份。
"""

from collections.abc import Callable, Sequence
from dataclasses import dataclass
from enum import StrEnum
from itertools import pairwise
from pathlib import Path
import time
from typing import ClassVar

from PySide6.QtCore import (
    QEvent,
    QObject,
    QRectF,
    QSize,
    Qt,
    QTimer,
    QVariantAnimation,
    Signal,
)
from PySide6.QtGui import (
    QColor,
    QHelpEvent,
    QHideEvent,
    QKeySequence,
    QPainter,
    QPaintEvent,
    QPen,
    QShortcut,
    QShowEvent,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QStackedWidget,
    QTabBar,
    QTableWidget,
    QTableWidgetItem,
    QToolTip,
    QVBoxLayout,
    QWidget,
)

from src.ui import icons, theme, tokens
from src.ui.page_base import AnalysisPageBase, Shell
from src.ui.results_view import ResultsView
from src.ui.tokens import (
    ANALYSIS_MOTION_MS,
    ANALYSIS_SIZE,
    BREATHE_MIN_OPACITY,
    PROGRESS_STEPS,
    RADIUS,
    SIZE,
    SPACE,
    WORK_PAD_TOP,
    WORK_PAD_X,
)
from src.ui.widgets import (
    PathField,
    divider,
    label,
    primary_button,
    secondary_button,
    set_prop,
    set_role,
    text_button,
)
from src.ui.worker import TaskRunner
from src.utils import ui_state
from src.utils.background import PreflightError
from src.utils.i18n import tr
from src.utils.logger_utils import get_logger
from src.utils.subprocess_utils import describe_error

logger = get_logger(__name__)

SECONDS_PER_HOUR = 3600
SECONDS_PER_MINUTE = 60
# 一般分隔 (還缺清單用)
ITEM_SEPARATOR = ", "
# 開始前檢查訊息第一行結尾的冒號 (半形與全形), 顯示時去掉
TRAILING_COLONS = ":" + chr(0xFF1A)


# --- 回饋 ---


class FeedbackKind(StrEnum):
    """回饋行的種類"""

    NONE = "none"
    MUTED = "muted"
    OK = "ok"
    WARNING = "warning"
    ERROR = "error"


# 種類 → (圖示, 圖示顏色, 標籤角色) (唯一決定點)
FEEDBACK_STYLE: dict[FeedbackKind, tuple[str | None, str, str]] = {
    FeedbackKind.NONE: (None, tokens.TEXT_MUTED, "small"),
    FeedbackKind.MUTED: (None, tokens.TEXT_MUTED, "small"),
    FeedbackKind.OK: ("check", tokens.SUCCESS, "ok"),
    FeedbackKind.WARNING: ("alert", tokens.WARNING, "warning"),
    FeedbackKind.ERROR: ("cross", tokens.ERROR, "error"),
}


@dataclass(frozen=True)
class Feedback:
    """步驟下方的回饋行

    detail_rows 有內容時, 回饋行右側出現展開鈕 (toggle_text), 展開後以表格列出;
    detail_headers 為空時不顯示表頭。
    """

    kind: FeedbackKind = FeedbackKind.NONE
    text: str = ""
    detail_rows: tuple[tuple[str, ...], ...] = ()
    detail_headers: tuple[str, ...] = ()
    toggle_text: str = ""


NO_FEEDBACK = Feedback()


class _NumberBadge(QWidget):
    """步驟編號圓 (直徑 22): 自繪, 不算圖示"""

    def __init__(self, number: int, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._number = number
        self.setFixedSize(SIZE["step_badge"], SIZE["step_badge"])

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(tokens.STEP_DONE_BG))
        painter.drawEllipse(self.rect())
        painter.setFont(theme.font("section"))
        painter.setPen(QColor(tokens.STEP_DONE_TEXT))
        painter.drawText(self.rect(), Qt.AlignmentFlag.AlignCenter, str(self._number))


class StepRow(QWidget):
    """一個步驟: 編號圓、標籤、路徑欄 + 選擇、額外控制項 (下拉)、回饋行、可展開的清單"""

    committed = Signal(str)  # 路徑欄 Enter 或離開欄位 (內容改過)
    browse_clicked = Signal()

    def __init__(
        self,
        number: int,
        title: str,
        tooltip: str = "",
        with_path: bool = True,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.number = number
        self.path_field: PathField | None = None
        self.browse_button: QPushButton | None = None
        self._marked: list[QWidget] = []
        self._extras: list[QWidget] = []
        self._feedback = NO_FEEDBACK
        self.setMaximumWidth(ANALYSIS_SIZE["step_gutter"] + SIZE["field_max_w"])

        grid = QGridLayout(self)
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setHorizontalSpacing(0)
        grid.setVerticalSpacing(0)
        grid.setColumnMinimumWidth(0, ANALYSIS_SIZE["step_gutter"])
        grid.setColumnStretch(1, 1)
        grid.addWidget(
            _NumberBadge(number), 0, 0, Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft
        )
        content = QVBoxLayout()
        content.setContentsMargins(0, 0, 0, 0)
        content.setSpacing(0)
        grid.addLayout(content, 0, 1)

        self.title_label = label(title, "section")
        self.title_label.setMinimumHeight(SIZE["step_badge"])
        if tooltip:
            self.title_label.setToolTip(tooltip)
        content.addWidget(self.title_label)
        content.addSpacing(ANALYSIS_SIZE["label_gap"])

        if with_path:
            path_row = QHBoxLayout()
            path_row.setContentsMargins(0, 0, 0, 0)
            path_row.setSpacing(SPACE["sm"])
            self.path_field = PathField()
            if tooltip:
                self.path_field.setToolTip(tooltip)
            self.path_field.committed.connect(self.committed)
            self.browse_button = secondary_button(tr("選擇"))
            self.browse_button.setFixedWidth(SIZE["browse_w"])
            self.browse_button.clicked.connect(self.browse_clicked)
            path_row.addWidget(self.path_field, 1)
            path_row.addWidget(self.browse_button)
            content.addLayout(path_row)

        self._extras_layout = QVBoxLayout()
        self._extras_layout.setContentsMargins(0, SPACE["sm"], 0, 0)
        self._extras_layout.setSpacing(SPACE["sm"])
        content.addLayout(self._extras_layout)

        # 回饋列沒有文字時整列隱藏: 步驟之間的間距才固定 (組內緊、組間鬆)
        self._feedback_box = QWidget()
        feedback_row = QHBoxLayout(self._feedback_box)
        feedback_row.setContentsMargins(0, SPACE["xs"], 0, 0)
        feedback_row.setSpacing(SPACE["sm"])
        self._icon = QLabel()
        # 高度與一行文字的最小高相同, 圖示在第一行的視覺中線上 (文字折成兩行時也不會跑到兩行中間)
        self._icon.setFixedSize(SIZE["icon"], ANALYSIS_SIZE["feedback_h"])
        self._text = label("", "small", wrap=True)
        self._text.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self._text.setMinimumHeight(ANALYSIS_SIZE["feedback_h"])
        self._text.setMaximumWidth(ANALYSIS_SIZE["feedback_text_max_w"])
        self._text.setMinimumWidth(0)
        self.toggle_button = text_button(tr("查看清單"))
        self.toggle_button.clicked.connect(self.toggle_list)
        self.toggle_button.hide()
        feedback_row.addWidget(self._icon, 0, Qt.AlignmentFlag.AlignTop)
        feedback_row.addWidget(self._text, 0, Qt.AlignmentFlag.AlignTop)
        feedback_row.addWidget(self.toggle_button, 0, Qt.AlignmentFlag.AlignTop)
        feedback_row.addStretch(1)  # 「查看清單」緊接在說明文字後面
        content.addWidget(self._feedback_box)
        self._icon.hide()
        self._feedback_box.hide()

        self._table = QTableWidget()
        self._table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self._table.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self._table.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self._table.verticalHeader().hide()
        self._table.verticalHeader().setDefaultSectionSize(SIZE["table_row_h"])
        self._table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self._table.horizontalHeader().setFixedHeight(SIZE["table_row_h"])
        self._table.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self._table.hide()
        content.addWidget(self._table)

    # --- 內容 ---

    def add_extra(self, widget: QWidget, mark_error: bool = False) -> None:
        """在路徑欄下方加一個控制項 (例如資料庫下拉); mark_error 為真時回饋錯誤會一起標紅框"""
        # 放進靠左的列: 固定寬度的控制項會把整個欄位的最大寬度鎖在它的寬度, 步驟編號與內容之間會被撐開
        holder = QWidget()
        layout = QHBoxLayout(holder)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.addWidget(widget)
        layout.addStretch(1)
        self._extras_layout.addWidget(holder)
        self._extras.append(widget)
        if mark_error:
            self._marked.append(widget)

    def add_extra_row(self, *widgets: QWidget) -> None:
        """在路徑欄下方加一列 (多個控制項並排, 最後一個靠左留白)"""
        row = QWidget()
        layout = QHBoxLayout(row)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(SPACE["sm"])
        for widget in widgets:
            layout.addWidget(widget)
        layout.addStretch(1)
        self._extras_layout.addWidget(row)
        self._extras.extend(widgets)

    def set_locked(self, locked: bool) -> None:
        """分析中鎖住輸入 (路徑欄、選擇鈕、下拉); 回饋行與「查看清單」是唯讀資訊, 維持可用"""
        for widget in (self.path_field, self.browse_button, *self._extras):
            if widget is not None:
                widget.setEnabled(not locked)

    def focus_chain(self) -> list[QWidget]:
        """這個步驟內可 Tab 到的元件 (依順序)"""
        chain: list[QWidget] = []
        if self.path_field is not None and self.browse_button is not None:
            chain += [self.path_field, self.browse_button]
        chain += [w for w in self._extras if w.focusPolicy() != Qt.FocusPolicy.NoFocus]
        chain.append(self.toggle_button)
        return chain

    def focus_target(self) -> QWidget:
        """開始前檢查失敗時, 焦點要去的元件 (選擇鈕; 沒有路徑欄時是第一個控制項)"""
        if self.browse_button is not None:
            return self.browse_button
        return self._extras[0] if self._extras else self

    @property
    def feedback(self) -> Feedback:
        return self._feedback

    @property
    def feedback_text(self) -> str:
        return self._text.text()

    def set_feedback(self, feedback: Feedback, mark_field: bool = True) -> None:
        """顯示回饋行; mark_field 為真且為錯誤時, 路徑欄 (與登記過的控制項) 標紅框"""
        self._feedback = feedback
        icon_name, color, role = FEEDBACK_STYLE[feedback.kind]
        self._text.setText(feedback.text)
        set_role(self._text, role)
        # 帶換行的標籤預設只給很窄的寬度 (會斷在詞中間): 明確要求放得下整句, 超過上限才折行
        natural = self._text.fontMetrics().horizontalAdvance(feedback.text) + SIZE["border"]
        self._text.setMinimumWidth(min(natural, ANALYSIS_SIZE["feedback_text_max_w"]))
        if icon_name:
            self._icon.setPixmap(icons.pixmap(icon_name, color))
        self._icon.setVisible(icon_name is not None and bool(feedback.text))
        self._feedback_box.setVisible(bool(feedback.text))
        is_error = mark_field and feedback.kind is FeedbackKind.ERROR
        if self.path_field is not None:
            self.path_field.set_error(is_error)
        for widget in self._marked:
            set_prop(widget, "error", is_error)
        # 清單: 預設收合
        has_detail = bool(feedback.detail_rows)
        self.toggle_button.setVisible(has_detail)
        self.toggle_button.setText(feedback.toggle_text or tr("查看清單"))
        self._table.hide()
        if has_detail:
            self._fill_table(feedback)

    def _fill_table(self, feedback: Feedback) -> None:
        rows = feedback.detail_rows
        columns = max(len(row) for row in rows)
        self._table.clear()
        self._table.setColumnCount(columns)
        self._table.setRowCount(len(rows))
        headers = feedback.detail_headers
        self._table.horizontalHeader().setVisible(bool(headers))
        if headers:
            self._table.setHorizontalHeaderLabels(list(headers))
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                item = QTableWidgetItem(value)
                item.setToolTip(value)
                self._table.setItem(r, c, item)
        shown = min(len(rows), ANALYSIS_SIZE["list_max_rows"])
        header_h = SIZE["table_row_h"] if headers else 0
        self._table.setFixedHeight(header_h + shown * SIZE["table_row_h"] + 2 * SIZE["border"])

    @property
    def expanded(self) -> bool:
        return not self._table.isHidden()

    @property
    def list_row_count(self) -> int:
        return self._table.rowCount() if self.expanded else 0

    def toggle_list(self) -> None:
        """展開或收合清單 (不做動畫)"""
        show = self._table.isHidden() and bool(self._feedback.detail_rows)
        self._table.setVisible(show)
        self.toggle_button.setText(
            tr("收合") if show else (self._feedback.toggle_text or tr("查看清單"))
        )

    def browse_folder(self, title: str) -> str | None:
        """開資料夾選擇對話框 (起點為目前路徑); 取消回傳 None"""
        start = ""
        if self.path_field is not None:
            current = self.path_field.path()
            start = current if current and Path(current).is_dir() else ""
        chosen = QFileDialog.getExistingDirectory(self, title, start)
        return chosen or None


# --- 步驟色塊 ---


class StepState(StrEnum):
    TODO = "todo"
    NOW = "now"
    DONE = "done"


class StripMode(StrEnum):
    IDLE = "idle"
    RUNNING = "running"
    CANCELLING = "cancelling"
    CANCELLED = "cancelled"  # 已取消: 保留已完成的格子, 停止的那一格標警告框
    DONE = "done"


# 色塊狀態 → (底色, 字色, 框色) (唯一決定點)
STEP_COLORS: dict[StepState, tuple[str, str, str]] = {
    StepState.TODO: (tokens.STEP_TODO_BG, tokens.STEP_TODO_TEXT, tokens.STEP_TODO_EDGE),
    StepState.NOW: (tokens.STEP_NOW_BG, tokens.STEP_NOW_TEXT, tokens.STEP_NOW_BG),
    StepState.DONE: (tokens.STEP_DONE_BG, tokens.STEP_DONE_TEXT, tokens.STEP_DONE_BG),
}


# 還沒開始分析時的色塊 (底色同 TODO, 框與字更淡)
STEP_IDLE_COLORS = (tokens.STEP_TODO_BG, tokens.STEP_IDLE_TEXT, tokens.STEP_IDLE_EDGE)


def step_index_for(fraction: float | None, total: int) -> int:
    """完成比例對應的目前步驟 (從 0 起算); 規格: min(int(比例 x 總步數) + 1, 總步數) 的 0 起算版"""
    if total <= 0:
        return 0
    if fraction is None or fraction < 0:
        return 0
    return min(int(fraction * total), total - 1)


def format_elapsed(seconds: float) -> str:
    """經過時間: mm:ss, 超過 1 小時 h:mm:ss"""
    whole = max(0, int(seconds))
    hours, rest = divmod(whole, SECONDS_PER_HOUR)
    minutes, secs = divmod(rest, SECONDS_PER_MINUTE)
    if hours:
        return f"{hours}:{minutes:02d}:{secs:02d}"
    return f"{minutes:02d}:{secs:02d}"


def _motion_ms(key: str) -> int:
    """分析頁動效時間 (毫秒); 系統關閉動畫時為 0"""
    return ANALYSIS_MOTION_MS[key] if theme.animations_enabled() else 0


def _mix(a: QColor, b: QColor, t: float) -> QColor:
    return QColor(
        round(a.red() + (b.red() - a.red()) * t),
        round(a.green() + (b.green() - a.green()) * t),
        round(a.blue() + (b.blue() - a.blue()) * t),
    )


class PipelineStrip(QWidget):
    """自繪的步驟色塊 (A-I 或 1-4): 未到 / 目前 / 完成; 目前步驟呼吸; 每格有 tooltip

    steps 是 (色塊上的字, tooltip) 的清單。顏色換格以 160ms 插值, 呼吸 1600ms 一個來回;
    系統關閉動畫時直接換色、不呼吸 (目前步驟維持黃底)。
    """

    def __init__(self, steps: Sequence[tuple[str, str]], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._steps = list(steps)
        self._mode = StripMode.IDLE
        self._current = -1
        self._opacity = 1.0
        self._shown = [self._target(i) for i in range(len(self._steps))]
        self._from = list(self._shown)
        self._to = list(self._shown)
        n = len(self._steps)
        self.setFixedSize(n * SIZE["step_cell_w"] + (n - 1) * SIZE["step_gap"], SIZE["step_cell_h"])
        self._color_anim = QVariantAnimation(self)
        self._color_anim.setStartValue(0.0)
        self._color_anim.setEndValue(1.0)
        self._color_anim.setEasingCurve(theme.EASE)
        self._color_anim.valueChanged.connect(self._on_color_step)
        self._breathe = QVariantAnimation(self)
        self._breathe.setDuration(ANALYSIS_MOTION_MS["breathe"])
        self._breathe.setStartValue(1.0)
        self._breathe.setKeyValueAt(0.5, BREATHE_MIN_OPACITY)
        self._breathe.setEndValue(1.0)
        self._breathe.setEasingCurve(theme.EASE_IN_OUT)
        self._breathe.setLoopCount(-1)
        self._breathe.valueChanged.connect(self._on_breathe)

    # --- 狀態 ---

    @property
    def mode(self) -> StripMode:
        return self._mode

    @property
    def current(self) -> int:
        """目前步驟 (從 0 起算); 沒有目前步驟時為 -1"""
        return self._current

    @property
    def breathing(self) -> bool:
        return self._breathe.state() == QVariantAnimation.State.Running

    def tooltip_at(self, index: int) -> str:
        return self._steps[index][1]

    def cell_state(self, index: int) -> StepState:
        if self._mode is StripMode.DONE:
            return StepState.DONE
        if self._mode is StripMode.IDLE:
            return StepState.TODO
        if self._mode is StripMode.CANCELLED:
            return StepState.DONE if index < self._current else StepState.TODO
        if index < self._current:
            return StepState.DONE
        return StepState.NOW if index == self._current else StepState.TODO

    def cell_states(self) -> list[StepState]:
        return [self.cell_state(i) for i in range(len(self._steps))]

    def set_progress(self, mode: StripMode, current: int = -1) -> None:
        """設定模式與目前步驟; 顏色以 160ms 換格"""
        if mode == self._mode and current == self._current:
            return
        self._mode, self._current = mode, current
        self._from = list(self._shown)
        self._to = [self._target(i) for i in range(len(self._steps))]
        ms = _motion_ms("step_color")
        self._color_anim.stop()
        if ms == 0:
            self._shown = list(self._to)
            self.update()
        else:
            self._color_anim.setDuration(ms)
            self._color_anim.start()
        self._sync_breathe()

    def _target(self, index: int) -> tuple[QColor, QColor, QColor]:
        if self._mode is StripMode.IDLE:
            bg, text, edge = STEP_IDLE_COLORS
        else:
            bg, text, edge = STEP_COLORS[self.cell_state(index)]
        return QColor(bg), QColor(text), QColor(edge)

    def _on_color_step(self, value: object) -> None:
        if not isinstance(value, float):
            return
        self._shown = [
            (_mix(f[0], t[0], value), _mix(f[1], t[1], value), _mix(f[2], t[2], value))
            for f, t in zip(self._from, self._to, strict=True)
        ]
        self.update()

    def _sync_breathe(self) -> None:
        active = self._mode in (StripMode.RUNNING, StripMode.CANCELLING) and self._current >= 0
        # 視窗最小化或被隱藏時不呼吸 (看不到的動畫只會吃 CPU); 回來時從 1.0 重新開始
        visible = self.isVisible() and not self.window().isMinimized()
        if active and visible and theme.animations_enabled():
            if not self.breathing:
                self._breathe.start()
        else:
            self._breathe.stop()
            self._opacity = 1.0
            self.update()

    def showEvent(self, event: QShowEvent) -> None:
        super().showEvent(event)
        self.window().installEventFilter(self)  # 重複安裝同一個過濾器無害
        self._sync_breathe()

    def hideEvent(self, event: QHideEvent) -> None:
        super().hideEvent(event)
        self._sync_breathe()

    def _on_breathe(self, value: object) -> None:
        if isinstance(value, float):
            self._opacity = value
            self.update()

    # --- 繪製與 tooltip ---

    def _cell_rect(self, index: int) -> QRectF:
        x = index * (SIZE["step_cell_w"] + SIZE["step_gap"])
        return QRectF(x, 0, SIZE["step_cell_w"], SIZE["step_cell_h"])

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setFont(theme.font("step_letter"))
        radius = RADIUS["step"]
        for i, (letter, _tip) in enumerate(self._steps):
            bg, text, edge = self._shown[i]
            is_now = i == self._current and self._mode in (
                StripMode.RUNNING,
                StripMode.CANCELLING,
            )
            painter.setOpacity(self._opacity if is_now else 1.0)
            width = float(SIZE["border"])
            stopped_here = i == self._current and self._mode is StripMode.CANCELLED
            if (is_now and self._mode is StripMode.CANCELLING) or stopped_here:
                edge, width = QColor(tokens.STEP_NOW_EDGE_WARN), float(SIZE["focus_border"])
            rect = self._cell_rect(i).adjusted(width / 2, width / 2, -width / 2, -width / 2)
            painter.setPen(QPen(edge, width))
            painter.setBrush(bg)
            painter.drawRoundedRect(rect, radius, radius)
            painter.setPen(text)
            painter.drawText(self._cell_rect(i), Qt.AlignmentFlag.AlignCenter, letter)

    def eventFilter(self, watched: QObject, event: QEvent) -> bool:
        # 視窗最小化 / 還原時調整呼吸 (最小化不一定會對子元件送 hide / show)
        if event.type() == QEvent.Type.WindowStateChange:
            self._sync_breathe()
        return super().eventFilter(watched, event)

    def event(self, event: QEvent) -> bool:
        if isinstance(event, QHelpEvent):
            for i in range(len(self._steps)):
                if self._cell_rect(i).contains(event.pos().toPointF()):
                    QToolTip.showText(event.globalPos(), self._steps[i][1], self)
                    return True
            QToolTip.hideText()
            return True
        return super().event(event)

    def sizeHint(self) -> QSize:
        return self.size()


# --- 動作列 ---


class BarMode(StrEnum):
    """動作列狀態"""

    BLOCKED = "blocked"  # 還不能開始 (按鈕停用)
    READY = "ready"  # 可以開始
    RUNNING = "running"
    CANCELLING = "cancelling"
    CANCELLED = "cancelled"  # 已取消, 可再開始
    FINISHED = "finished"  # 已結束, 可再開始


_STARTABLE = (BarMode.READY, BarMode.CANCELLED, BarMode.FINISHED)


class ActionBar(QWidget):
    """貼底的動作列: 步驟色塊、狀態文字 (執行中第二行是經過時間)、開始 / 取消鈕、進度條"""

    start_clicked = Signal()
    cancel_clicked = Signal()

    def __init__(
        self,
        steps: Sequence[tuple[str, str]],
        now: Callable[[], float] = time.monotonic,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._now = now
        self._mode = BarMode.BLOCKED
        self._started_at = 0.0
        self._progress_target = 0.0
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        self.detail_edit = QPlainTextEdit()
        self.detail_edit.setReadOnly(True)
        self.detail_edit.setFixedHeight(
            ANALYSIS_SIZE["detail_lines"] * tokens.TYPE["body"].line + 2 * SPACE["sm"]
        )
        self.detail_edit.hide()
        detail_wrap = QVBoxLayout()
        detail_wrap.setContentsMargins(WORK_PAD_X, SPACE["sm"], WORK_PAD_X, 0)
        detail_wrap.addWidget(self.detail_edit)
        outer.addLayout(detail_wrap)

        row_widget = QWidget()
        row_widget.setFixedHeight(SIZE["action_bar_h"])
        row = QHBoxLayout(row_widget)
        row.setContentsMargins(WORK_PAD_X, 0, WORK_PAD_X, 0)
        row.setSpacing(SPACE["md"])
        self.strip = PipelineStrip(steps)
        self.status_label = label("", wrap=True)
        self.status_label.setMinimumWidth(ANALYSIS_SIZE["status_min_w"])
        self.status_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.detail_button = text_button(tr("詳細"))
        self.detail_button.clicked.connect(self.toggle_detail)
        self.detail_button.hide()
        # 經過時間放在狀態文字下方 (第二行), 不佔橫向空間
        self.elapsed_label = label("", "small")
        self.elapsed_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        text_column = QWidget()
        text_layout = QVBoxLayout(text_column)
        text_layout.setContentsMargins(0, 0, 0, 0)
        text_layout.setSpacing(0)
        text_layout.addStretch(1)  # 上下各一個彈性空白: 兩行文字成組並垂直置中
        text_layout.addWidget(self.status_label)
        text_layout.addWidget(self.elapsed_label)
        text_layout.addStretch(1)
        self.start_button = primary_button(tr("開始分析"))
        self.start_button.clicked.connect(self.start_clicked)
        self.cancel_button = secondary_button(tr("取消"))
        self.cancel_button.setMinimumWidth(SIZE["primary_min_w"])
        self.cancel_button.setFixedHeight(SIZE["primary_h"])
        self.cancel_button.clicked.connect(self.cancel_clicked)
        row.addWidget(self.strip)
        row.addWidget(text_column, 1)
        row.addWidget(self.detail_button)
        row.addWidget(self.start_button)
        row.addWidget(self.cancel_button)
        outer.addWidget(row_widget)

        self.progress_wrap = QWidget()
        self.progress_wrap.setFixedHeight(SIZE["action_bar_running_h"] - SIZE["action_bar_h"])
        wrap_layout = QVBoxLayout(self.progress_wrap)
        wrap_layout.setContentsMargins(
            WORK_PAD_X,
            0,
            WORK_PAD_X,
            self.progress_wrap.height() - SIZE["progress_h"],
        )
        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, PROGRESS_STEPS)
        self.progress_bar.setTextVisible(False)
        wrap_layout.addWidget(self.progress_bar)
        outer.addWidget(self.progress_wrap)
        self.progress_wrap.hide()

        self._progress_anim = QVariantAnimation(self)
        self._progress_anim.setEasingCurve(theme.EASE_OUT)
        self._progress_anim.valueChanged.connect(self._on_progress_value)
        self._clock = QTimer(self)
        self._clock.setInterval(ANALYSIS_MOTION_MS["tick"])
        self._clock.timeout.connect(self._update_elapsed)
        self.set_mode(BarMode.BLOCKED, "")

    # --- 狀態 ---

    @property
    def mode(self) -> BarMode:
        return self._mode

    @property
    def progress_target(self) -> float:
        """進度條的目標比例 (0 到 1); 顯示值會以動畫趕上"""
        return self._progress_target

    @property
    def elapsed_text(self) -> str:
        return self.elapsed_label.text()

    def set_mode(
        self,
        mode: BarMode,
        text: str,
        tone: str = "muted",
        detail: str = "",
        tooltip: str = "",
    ) -> None:
        """切換動作列狀態並設定文字 (text 呼叫端已翻譯); tone: muted / ok / warning / error"""
        self._mode = mode
        running = mode in (BarMode.RUNNING, BarMode.CANCELLING)
        self.status_label.setText(text)
        set_prop(self.status_label, "tone", tone)
        self.start_button.setVisible(not running)
        self.cancel_button.setVisible(running)
        self.start_button.setEnabled(mode in _STARTABLE)
        self.start_button.setToolTip("Ctrl+Enter" if mode in _STARTABLE else text)
        self.cancel_button.setEnabled(mode is BarMode.RUNNING)
        self.cancel_button.setText(tr("取消中…") if mode is BarMode.CANCELLING else tr("取消"))
        self.cancel_button.setToolTip(text if mode is BarMode.CANCELLING else "")
        self.progress_wrap.setVisible(running)
        self.elapsed_label.setVisible(running)
        if not running:
            self.stop_clock()
        self.set_detail(detail)

    def set_detail(self, detail: str) -> None:
        """設定「詳細」可展開的全文 (空字串代表沒有)"""
        if detail == self.detail_edit.toPlainText():
            return  # 沒變就不動, 免得收掉使用者已展開的內容
        self.detail_edit.setPlainText(detail)
        self.detail_button.setVisible(bool(detail))
        self.detail_button.setText(tr("詳細"))
        self.detail_edit.hide()

    @property
    def detail_expanded(self) -> bool:
        return not self.detail_edit.isHidden()

    def toggle_detail(self) -> None:
        show = self.detail_edit.isHidden()
        self.detail_edit.setVisible(show)
        self.detail_button.setText(tr("收合") if show else tr("詳細"))

    # --- 進度 ---

    def set_progress(self, fraction: float | None, animate: bool = True) -> None:
        """進度條 (fraction 為 None 時維持原值); 新值以 240ms 趕上, 可被新值打斷"""
        if fraction is None:
            return
        self._progress_target = min(max(fraction, 0.0), 1.0)
        target = round(self._progress_target * PROGRESS_STEPS)
        ms = _motion_ms("progress") if animate else 0
        self._progress_anim.stop()
        if ms == 0:
            self.progress_bar.setValue(target)
            return
        self._progress_anim.setDuration(ms)
        self._progress_anim.setStartValue(float(self.progress_bar.value()))
        self._progress_anim.setEndValue(float(target))
        self._progress_anim.start()

    def _on_progress_value(self, value: object) -> None:
        if isinstance(value, float):
            self.progress_bar.setValue(round(value))

    def reset_progress(self) -> None:
        self._progress_anim.stop()
        self._progress_target = 0.0
        self.progress_bar.setValue(0)

    # --- 經過時間 ---

    def start_clock(self, elapsed: float = 0.0) -> None:
        self._started_at = self._now() - elapsed
        self._update_elapsed()
        self._clock.start()

    def stop_clock(self) -> None:
        self._clock.stop()

    def _update_elapsed(self) -> None:
        self.elapsed_label.setText(
            tr("已執行 {time}", time=format_elapsed(self._now() - self._started_at))
        )

    def focus_chain(self) -> list[QWidget]:
        return [self.start_button, self.cancel_button, self.detail_button]


# --- 頁面骨架 ---


@dataclass(frozen=True)
class SampleScan:
    """掃描樣本資料夾的結果: count 為 None 代表不能開始 (原因在 reason)"""

    count: int | None
    feedback: Feedback
    reason: str = ""


@dataclass
class _Sticky:
    """動作列上保留到下一次操作的訊息 (取消說明、無法開始、結束)"""

    mode: BarMode
    text: str
    tone: str
    detail: str = ""


@dataclass
class _RunInfo:
    count: int
    steps_total: int
    fraction: float | None = None
    text: str = ""
    cancel_requested: bool = False


class AnalysisPage(AnalysisPageBase):
    """NGS / Sanger 共用的分析頁骨架 (標題列、分析|結果 分頁、表單、動作列、開始與結束流程)"""

    results_kind: ClassVar[str] = ""

    def __init__(self, shell: Shell, parent: QWidget | None = None) -> None:
        super().__init__(shell, parent)
        self._running = False
        self._runner: TaskRunner | None = None
        self._run: object | None = None
        self._info: _RunInfo | None = None
        self._other_title: str | None = None
        self._sticky: _Sticky | None = None
        self._preflight_fields: set[str] = set()
        self._samples_count: int | None = None
        self._samples_reason = ""
        self._outputs_reason = ""
        self._database_reason = ""
        self._database_ready = False
        self._steps = self.step_definitions()

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        # 標題列
        header = QWidget()
        header.setFixedHeight(SIZE["header_h"])
        self.header_layout = QHBoxLayout(header)
        self.header_layout.setContentsMargins(WORK_PAD_X, 0, WORK_PAD_X, 0)
        self.header_layout.setSpacing(SPACE["md"])
        self.title_label = label(self.page_title(), "page_title")
        self.summary_label = label("", "muted")
        self.header_layout.addWidget(self.title_label)
        self.header_layout.addStretch(1)
        self.header_layout.addWidget(self.summary_label)
        outer.addWidget(header)
        outer.addWidget(divider())

        # 分頁列
        self.tabs = QTabBar()
        self.tabs.setDrawBase(False)
        self.tabs.setExpanding(False)
        self.tabs.addTab(tr("分析"))
        self.tabs.addTab(tr("結果"))
        self.tabs.setTabEnabled(1, False)
        self.tabs.setTabToolTip(1, tr("分析結束後顯示各樣本的結果"))
        tab_row = QFrame()
        tab_row.setObjectName("TabRow")  # 1px 下緣線在 QSS; 目前分頁的 2px 底線緊貼在這條線上
        tab_row.setFixedHeight(SIZE["tab_h"])
        tab_layout = QHBoxLayout(tab_row)
        tab_layout.setContentsMargins(WORK_PAD_X, 0, WORK_PAD_X, 0)
        tab_layout.addWidget(self.tabs)
        tab_layout.addStretch(1)
        outer.addWidget(tab_row)

        self.stack = QStackedWidget()
        outer.addWidget(self.stack, 1)

        # 分析分頁: 可捲動的表單 + 貼底的動作列
        analysis = QWidget()
        analysis_layout = QVBoxLayout(analysis)
        analysis_layout.setContentsMargins(0, 0, 0, 0)
        analysis_layout.setSpacing(0)
        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.form = QWidget()
        self.form.setObjectName("WorkArea")  # 底色與工作區相同
        self.form_layout = QVBoxLayout(self.form)
        self.form_layout.setContentsMargins(WORK_PAD_X, WORK_PAD_TOP, WORK_PAD_X, WORK_PAD_TOP)
        self.form_layout.setSpacing(SPACE["xxl"])
        self.scroll_area.setWidget(self.form)
        analysis_layout.addWidget(self.scroll_area, 1)
        analysis_layout.addWidget(divider())
        self.action = ActionBar(self._steps)
        analysis_layout.addWidget(self.action)
        self.stack.addWidget(analysis)

        # 結果分頁
        self.results = ResultsView(self.results_kind)
        results_wrap = QWidget()
        results_layout = QVBoxLayout(results_wrap)
        results_layout.setContentsMargins(WORK_PAD_X, WORK_PAD_TOP, WORK_PAD_X, WORK_PAD_TOP)
        results_layout.addWidget(self.results)
        self.stack.addWidget(results_wrap)
        self.results.open_log_requested.connect(self.shell.show_log)
        self.results.report_problem_requested.connect(self.shell.copy_diagnostics)
        self.tabs.currentChanged.connect(self.stack.setCurrentIndex)

        # 表單
        self.database_row = self.build_database_row()
        self.samples_row = StepRow(2, tr("樣本資料夾"), tr("存放樣本檔案的資料夾"))
        self.outputs_row = StepRow(3, tr("輸出資料夾"), tr("分析結果寫入的資料夾"))
        for row in (self.database_row, self.samples_row, self.outputs_row):
            self.form_layout.addWidget(row)
        self.form_layout.addStretch(1)
        self.samples_row.committed.connect(lambda _text: self._on_samples_changed())
        self.samples_row.browse_clicked.connect(self._browse_samples)
        self.outputs_row.committed.connect(lambda _text: self._on_outputs_changed())
        self.outputs_row.browse_clicked.connect(self._browse_outputs)

        self.action.start_clicked.connect(self.start_analysis)
        self.action.cancel_clicked.connect(self.cancel_analysis)

        self._poll = QTimer(self)
        self._poll.setInterval(ANALYSIS_MOTION_MS["poll"])
        self._poll.timeout.connect(self._refresh_action)

        self._shortcuts: list[QShortcut] = []
        for keys in ("Ctrl+Return", "Ctrl+Enter"):
            shortcut = QShortcut(QKeySequence(keys), self)
            shortcut.activated.connect(self._start_if_ready)
            self._shortcuts.append(shortcut)
        open_results = QShortcut(QKeySequence("Ctrl+O"), self)
        open_results.activated.connect(self._open_results_if_shown)
        self._shortcuts.append(open_results)

    # --- 子類別 hook ---

    def page_title(self) -> str:
        raise NotImplementedError

    def step_definitions(self) -> list[tuple[str, str]]:
        """色塊 (字, tooltip) 清單"""
        raise NotImplementedError

    def build_database_row(self) -> StepRow:
        raise NotImplementedError

    def eval_database(self) -> None:
        """依目前的資料庫欄位更新 self._database_ready / _database_reason 與回饋"""
        raise NotImplementedError

    def scan_samples(self, folder: Path) -> SampleScan:
        raise NotImplementedError

    def outputs_note(self, folder: Path, sample_count: int | None) -> Feedback:
        raise NotImplementedError

    def save_values(self) -> dict[str, str]:
        """要記住的欄位 (只含有值的)"""
        raise NotImplementedError

    def prepare_run(self) -> object:
        """呼叫 prepare_*_run; 檢查沒過丟 PreflightError"""
        raise NotImplementedError

    def run_sample_count(self, run: object) -> int:
        raise NotImplementedError

    def run_work(self, run: object) -> Callable[..., object]:
        """交給 TaskRunner.start 的函式 (work(report, cancel))"""
        raise NotImplementedError

    def deliver_report(self, report: object) -> None:
        raise NotImplementedError

    def refresh_summary(self) -> None:
        raise NotImplementedError

    def missing_database(self) -> bool:
        """資料庫還沒選好 (用來列在「還缺」)"""
        return not self._database_ready and not self._database_reason

    @property
    def state_section(self) -> str:
        return self.mode_key

    # --- 欄位 ---

    def _folder_error_text(self) -> str:
        return tr("資料夾不存在, 請重新選擇")

    def rows(self) -> dict[str, StepRow]:
        return {
            "database": self.database_row,
            "samples": self.samples_row,
            "outputs": self.outputs_row,
        }

    def fill(
        self,
        samples: str | None = None,
        outputs: str | None = None,
        database_dir: str = "",
        database: str = "",
    ) -> None:
        """程式填值 (還原記錄、預覽、端到端驗證用): 設定欄位並立即驗證; 子類別處理 database 參數"""
        self._clear_notices()
        self.fill_database(database_dir, database)
        if samples is not None and self.samples_row.path_field is not None:
            self.samples_row.path_field.set_path(samples)
        if outputs is not None and self.outputs_row.path_field is not None:
            self.outputs_row.path_field.set_path(outputs)
        self.eval_database()
        self._eval_samples()
        self._eval_outputs()
        self._refresh_action()
        self.refresh_summary()

    def fill_database(self, database_dir: str, database: str) -> None:
        raise NotImplementedError

    def _eval_samples(self) -> None:
        field_ = self.samples_row.path_field
        assert field_ is not None
        text = field_.path()
        if not text:
            self._samples_count, self._samples_reason = None, ""
            self.samples_row.set_feedback(NO_FEEDBACK)
        elif not Path(text).is_dir():
            reason = self._folder_error_text()
            self._samples_count, self._samples_reason = None, reason
            self.samples_row.set_feedback(Feedback(FeedbackKind.ERROR, reason))
        else:
            scan = self.scan_samples(Path(text))
            self._samples_count, self._samples_reason = scan.count, scan.reason
            self.samples_row.set_feedback(scan.feedback)

    def _eval_outputs(self) -> None:
        field_ = self.outputs_row.path_field
        assert field_ is not None
        text = field_.path()
        self._outputs_reason = ""
        if not text:
            feedback = NO_FEEDBACK
        elif not Path(text).is_dir():
            self._outputs_reason = self._folder_error_text()
            feedback = Feedback(FeedbackKind.ERROR, self._outputs_reason)
        elif self._same_folder(text):
            self._outputs_reason = tr("輸出資料夾不能是樣本資料夾")
            feedback = Feedback(FeedbackKind.ERROR, self._outputs_reason)
        else:
            feedback = self.outputs_note(Path(text), self._samples_count)
        self.outputs_row.set_feedback(feedback)

    def _same_folder(self, outputs: str) -> bool:
        samples = self.samples_row.path_field.path() if self.samples_row.path_field else ""
        if not samples or not Path(samples).is_dir():
            return False
        try:
            return Path(samples).resolve() == Path(outputs).resolve()
        except OSError:
            return False

    def _browse_samples(self) -> None:
        chosen = self.samples_row.browse_folder(tr("選擇樣本資料夾"))
        if chosen and self.samples_row.path_field:
            self.samples_row.path_field.set_path(chosen)
            self._on_samples_changed()

    def _browse_outputs(self) -> None:
        chosen = self.outputs_row.browse_folder(tr("選擇輸出資料夾"))
        if chosen and self.outputs_row.path_field:
            self.outputs_row.path_field.set_path(chosen)
            self._on_outputs_changed()

    def _on_samples_changed(self) -> None:
        self._clear_notices()
        self._eval_samples()
        self._eval_outputs()  # 輸出的提示 (Sanger 的結果檔名、與樣本相同) 依賴樣本
        self._after_edit()

    def _on_outputs_changed(self) -> None:
        self._clear_notices()
        self._eval_outputs()
        self._after_edit()

    def on_database_changed(self) -> None:
        """子類別的資料庫欄位有變動時呼叫"""
        self._clear_notices()
        self.eval_database()
        self._after_edit()

    def _after_edit(self) -> None:
        self._save_state()
        self._refresh_action()
        self.refresh_summary()

    def _save_state(self) -> None:
        values = {k: v for k, v in self.save_values().items() if v}
        ui_state.save_state(self.state_section, values)

    def restore_state(self, folder_keys: Sequence[str], text_keys: Sequence[str]) -> dict[str, str]:
        return ui_state.load_state(self.state_section, folder_keys, text_keys)

    # --- 動作列狀態 ---

    def missing_items(self) -> list[str]:
        items: list[str] = []
        if self.missing_database():
            items.append(tr("資料庫"))
        if self.samples_row.path_field and not self.samples_row.path_field.path():
            items.append(tr("樣本資料夾"))
        if self.outputs_row.path_field and not self.outputs_row.path_field.path():
            items.append(tr("輸出資料夾"))
        return items

    def block_reasons(self) -> list[str]:
        return [r for r in (self._samples_reason, self._outputs_reason, self._database_reason) if r]

    def is_ready(self) -> bool:
        return (
            not self._running
            and self._other_title is None
            and not TaskRunner.any_running()
            and not self.missing_items()
            and not self.block_reasons()
            and self._samples_count is not None
        )

    def _refresh_action(self) -> None:
        """依目前狀態決定動作列 (執行中時由 _begin 與進度訊息管理, 這裡不碰)"""
        if self._running:
            return
        finalizing = TaskRunner.any_running()
        if finalizing:
            self._poll.start()
        else:
            self._poll.stop()
        bar = self.action
        if self._other_title is not None:
            text = tr("{mode} 分析進行中", mode=self._other_title)
            bar.set_mode(BarMode.BLOCKED, text)
        elif finalizing:
            bar.set_mode(BarMode.BLOCKED, tr("上一個分析停止中"))
        elif missing := self.missing_items():
            bar.set_mode(BarMode.BLOCKED, tr("還缺: {items}", items=ITEM_SEPARATOR.join(missing)))
        elif reasons := self.block_reasons():
            bar.set_mode(BarMode.BLOCKED, reasons[0], "error")
        elif self._samples_count is None:
            bar.set_mode(BarMode.BLOCKED, tr("還缺: {items}", items=tr("樣本資料夾")))
        elif self._sticky is not None:
            s = self._sticky
            bar.set_mode(s.mode, s.text, s.tone, s.detail)
        else:
            bar.set_mode(
                BarMode.READY,
                tr("可以開始: {count} 個樣本", count=self._samples_count),
                "default",
            )

    def _clear_notices(self) -> None:
        """使用者動了任何欄位: 清掉保留的訊息與開始前檢查留下的欄位錯誤"""
        self._sticky = None
        if not self._running and self.action.strip.mode in (StripMode.DONE, StripMode.CANCELLED):
            self.action.strip.set_progress(StripMode.IDLE)
        fields, self._preflight_fields = self._preflight_fields, set()
        for name in fields:
            if name == "database":
                self.eval_database()
            elif name == "samples":
                self._eval_samples()
            elif name == "outputs":
                self._eval_outputs()

    # --- 外殼介面 ---

    def is_running(self) -> bool:
        return self._running

    def request_stop(self) -> None:
        if self._running:
            self.cancel_analysis()

    def on_other_mode_running(self, mode_title: str | None) -> None:
        self._other_title = mode_title
        self._refresh_action()

    def on_ref_changed(self) -> None:
        # 對照表路徑在開始分析時才讀 (shell.current_ref_path()), 這裡沒有需要更新的畫面
        return None

    # --- 開始 / 取消 / 結束 ---

    def _start_if_ready(self) -> None:
        if self.is_ready() and self.isVisible():
            self.start_analysis()

    def _open_results_if_shown(self) -> None:
        """Ctrl+O: 在「結果」分頁開啟結果資料夾 (其他分頁不作用)"""
        if self.isVisible() and self.tabs.currentIndex() == 1 and self.results.can_open_folder():
            self.results.open_result_folder()

    def start_analysis(self) -> None:
        """按下開始: 在主執行緒做開始前檢查, 通過才進背景執行"""
        if self._running or not self.is_ready():
            return
        self._clear_notices()
        # prepare_run 會清掉輸出資料夾裡上一輪的檔案: 先清空並停用結果分頁, 不留過期的結果
        self.results.clear()
        self.tabs.setTabEnabled(1, False)
        self.tabs.setCurrentIndex(0)
        try:
            run = self.prepare_run()
        except PreflightError as error:
            self._show_preflight(error)
            return
        except Exception as error:
            logger.exception(tr("開始分析前的檢查發生未預期的錯誤"))
            self._show_preflight(
                PreflightError("general", tr("無法開始分析"), describe_error(error))
            )
            return
        self._save_state()
        self._begin(run)

    def _show_preflight(self, error: PreflightError) -> None:
        """開始前檢查沒過: 錯誤顯示在對應欄位下方 (tools / general 在動作列), 不跳對話框"""
        row = self.rows().get(error.field)
        detail = ""
        if row is not None:
            lines = [line.strip() for line in error.message.splitlines() if line.strip()]
            first = (lines[0] if lines else error.title).rstrip(TRAILING_COLONS)
            rest = tuple((line,) for line in lines[1:])
            row.set_feedback(
                Feedback(FeedbackKind.ERROR, first, rest, toggle_text=tr("詳細")),
            )
            self._preflight_fields.add(error.field)
            row.focus_target().setFocus()
        else:
            detail = error.message
        reason = tr("無法開始: {reason}", reason=error.title)
        self._sticky = _Sticky(BarMode.READY, reason, "error", detail)
        self._refresh_action()

    def _begin(self, run: object) -> None:
        count = self.run_sample_count(run)
        self._run = run
        self._info = _RunInfo(count=count, steps_total=len(self._steps))
        self._running = True
        self._poll.stop()
        self._set_form_locked(True)
        self.form.setToolTip(tr("分析進行中"))
        self.on_running_ui(True)
        self.action.reset_progress()
        self.action.strip.set_progress(StripMode.RUNNING, 0)
        self.action.set_mode(BarMode.RUNNING, tr("開始分析 {count} 個樣本", count=count), "muted")
        self.action.start_clock()
        runner = TaskRunner()  # 不給 parent: 視窗關閉後背景執行緒仍可能送訊號
        self._runner = runner
        runner.progress.connect(self._on_progress)
        runner.done.connect(self._on_done)
        runner.failed.connect(self._on_failed)
        runner.cancelled.connect(self._on_cancelled)
        self.running_changed.emit(True)
        self.progress_changed.emit(None)
        runner.start(self.run_work(run))  # type: ignore[arg-type]

    def cancel_analysis(self) -> None:
        """按下取消: 步驟之間生效; 按鈕變「取消中…」"""
        if not self._running or self._runner is None or self._info is None:
            return
        if self._info.cancel_requested:
            return
        self._info.cancel_requested = True
        self._runner.cancel()
        self.action.strip.set_progress(StripMode.CANCELLING, self.action.strip.current)
        self.action.set_mode(BarMode.CANCELLING, tr("取消中: 本步驟結束後停止"), "warning")

    def _on_progress(self, text: str, fraction: object) -> None:
        info = self._info
        if not self._running or info is None:
            return
        value = float(fraction) if isinstance(fraction, int | float) else None
        if value is not None:
            info.fraction = value
            self.action.set_progress(value)
            mode = StripMode.CANCELLING if info.cancel_requested else StripMode.RUNNING
            self.action.strip.set_progress(mode, step_index_for(value, info.steps_total))
        info.text = text
        if not info.cancel_requested:
            self.action.set_mode(BarMode.RUNNING, text, "muted")
        self.progress_changed.emit(info.fraction)

    def _set_form_locked(self, locked: bool) -> None:
        for row in (self.database_row, self.samples_row, self.outputs_row):
            row.set_locked(locked)

    def _end_run(self) -> None:
        self._running = False
        self._runner = None
        self._run = None
        self._info = None
        self._set_form_locked(False)
        self.form.setToolTip("")
        self.on_running_ui(False)
        self.action.stop_clock()
        self.action.reset_progress()

    def _on_done(self, report: object) -> None:
        self._end_run()
        self.action.strip.set_progress(StripMode.DONE)
        try:
            self.deliver_report(report)
        except Exception as error:
            # 結果頁出錯不能讓動作列卡在執行中
            logger.exception(tr("顯示分析結果時發生錯誤"))
            self.results.show_error(describe_error(error))
        self._show_results_tab()
        self._sticky = _Sticky(BarMode.FINISHED, tr("分析結束, 看「結果」分頁"), "ok")
        self.running_changed.emit(False)
        self.finished.emit(True)
        self._refresh_action()

    def _on_failed(self, error: object) -> None:
        self._end_run()
        self.action.strip.set_progress(StripMode.IDLE)
        message = describe_error(error) if isinstance(error, BaseException) else str(error)
        self.results.show_error(message)
        self._show_results_tab()
        self._sticky = _Sticky(BarMode.FINISHED, tr("分析失敗, 看「結果」分頁"), "error")
        self.running_changed.emit(False)
        self.finished.emit(True)
        self._refresh_action()

    def _on_cancelled(self) -> None:
        stopped_at = self.action.strip.current
        self._end_run()
        self.action.strip.set_progress(StripMode.CANCELLED, stopped_at)
        self._sticky = _Sticky(
            BarMode.CANCELLED,
            tr("已取消。輸出資料夾內是未完成的中間檔, 請勿使用。"),
            "warning",
        )
        self.running_changed.emit(False)
        self.finished.emit(False)
        self._refresh_action()

    def _show_results_tab(self) -> None:
        self.tabs.setTabEnabled(1, True)
        self.tabs.setCurrentIndex(1)

    def on_running_ui(self, running: bool) -> None:
        """子類別在開始 / 結束時停用或恢復自己的額外元件 (例如設定鈕)"""

    # --- Tab 順序 ---

    def extra_tab_widgets(self) -> list[QWidget]:
        """動作列之後、分頁列之前的元件 (例如設定鈕)"""
        return []

    def finish_init(self) -> None:
        """子類別建構的最後一步: 設定 Tab 順序與初始畫面"""
        self.setup_tab_order()
        self.eval_database()
        self._eval_samples()
        self._eval_outputs()
        self.refresh_summary()
        self._refresh_action()

    def setup_tab_order(self) -> None:
        chain: list[QWidget] = []
        for row in (self.database_row, self.samples_row, self.outputs_row):
            chain += row.focus_chain()
        chain += self.action.focus_chain()
        chain += self.extra_tab_widgets()
        chain.append(self.tabs)
        for a, b in pairwise(chain):
            QWidget.setTabOrder(a, b)
        self.tab_chain = chain


__all__ = [
    "ActionBar",
    "AnalysisPage",
    "BarMode",
    "Feedback",
    "FeedbackKind",
    "PipelineStrip",
    "SampleScan",
    "StepRow",
    "StripMode",
    "format_elapsed",
    "step_index_for",
]
