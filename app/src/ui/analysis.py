"""分析頁共用元件與頁面骨架 (NGS 與 Sanger 共用)

Shared pieces of the analysis pages: step rows, setting rows, progress panel, action bar and the page skeleton.

版面是一套列樣板 (Linear 式): 面板 + 1px 分隔線, 列內全部以面板外緣起算的數值定位 (tokens.SIZE["row_*"])。
NGS 與 Sanger 的差異 (樣本掃描、輸出提示、設定內容、開始前檢查、結果呈現) 由子類別實作
AnalysisPage 的 hook; 欄位驗證、BLAST 資料庫的選法 (資料夾 + 下拉)、Primer 組合的記憶與設定對話框、
動作列狀態、開始 / 取消 / 結束的流程只有這一份。
"""

from collections.abc import Callable, Sequence
from dataclasses import dataclass
from enum import StrEnum
import math
from pathlib import Path
import time
from typing import ClassVar, Protocol

from PySide6.QtCore import (
    QEvent,
    QMimeData,
    QObject,
    QPoint,
    QRect,
    QRectF,
    Qt,
    QTimer,
    QVariantAnimation,
    Signal,
)
from PySide6.QtGui import (
    QColor,
    QDragEnterEvent,
    QDropEvent,
    QFontMetricsF,
    QHideEvent,
    QKeySequence,
    QMouseEvent,
    QPainter,
    QPaintEvent,
    QPen,
    QResizeEvent,
    QShortcut,
    QShowEvent,
)
from PySide6.QtWidgets import (
    QAbstractButton,
    QAbstractItemView,
    QFileDialog,
    QHBoxLayout,
    QHeaderView,
    QSizePolicy,
    QSpacerItem,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from src.ngs import has_taxdb, scan_databases
from src.primers import (
    BUILTIN_SETS,
    DEFAULT_SET,
    PrimerSet,
    display_name,
    load_custom_primers,
    name_key,
)
from src.ui import fish_lines, icons, paint, theme, tokens
from src.ui.fish_lines import Say
from src.ui.page_base import (
    REF_DOT_COLORS,
    TAB_ANALYSIS,
    TAB_RESULTS,
    AnalysisPageBase,
    RefState,
    RefStatus,
    Shell,
    TabSpec,
)
from src.ui.paint import BadgeState, MilestoneState, text_width
from src.ui.results_view import ResultsView
from src.ui.settings_dialog import SettingsDialog, SettingsProfile, SettingsValues
from src.ui.tokens import RADIUS, SIZE, SPACE
from src.ui.widgets import (
    PART_GAP,
    Button,
    ButtonKind,
    GroupCard,
    HelpButton,
    PathField,
    PopupMenu,
    SectionHeader,
    StatusLine,
    Toast,
    chain_tab_order,
    dropped_folder,
    dropped_path,
    fit_wrapped_height,
    label,
    section_label,
)
from src.ui.worker import TaskRunner
from src.utils import ui_state
from src.utils.background import PreflightError
from src.utils.i18n import N_, join_items, tr
from src.utils.logger_utils import get_logger
from src.utils.path_utils import blast_path_problem
from src.utils.subprocess_utils import describe_error
from src.utils.tools import find_tool

logger = get_logger(__name__)

SECONDS_PER_HOUR = 3600
SECONDS_PER_MINUTE = 60
# 開始前檢查訊息第一行結尾的冒號 (半形與全形), 顯示時去掉
TRAILING_COLONS = ":" + chr(0xFF1A)
# 計時器的間隔 (毫秒): 已執行時間與蝦虎的句子每秒檢查一次
CLOCK_MS = 1000
# 前一個分析還在收尾時, 每隔這麼久重新判斷能不能開始 (毫秒)
POLL_MS = 300
ARROW = "→"
B = SIZE["border"]


def format_elapsed(seconds: float) -> str:
    """經過時間: mm:ss, 超過 1 小時 h:mm:ss"""
    whole = max(0, int(seconds))
    hours, rest = divmod(whole, SECONDS_PER_HOUR)
    minutes, secs = divmod(rest, SECONDS_PER_MINUTE)
    if hours:
        return f"{hours}:{minutes:02d}:{secs:02d}"
    return f"{minutes:02d}:{secs:02d}"


def step_index_for(fraction: float | None, total: int) -> int:
    """完成比例對應的目前步驟 (從 0 起算); 比例是 (步驟編號 - 1) / 總步數, 加小量避免浮點誤差少算一步"""
    if total <= 0 or fraction is None or fraction < 0:
        return 0
    return min(int(fraction * total + 1e-6), total - 1)


# --- 回饋 ---


class FeedbackKind(StrEnum):
    """回饋行的種類"""

    NONE = "none"
    MUTED = "muted"
    OK = "ok"
    WARNING = "warning"
    ERROR = "error"


# 種類 → (圖示, 顏色) (唯一決定點; 圖示與文字同色)
FEEDBACK_STYLE: dict[FeedbackKind, tuple[str | None, str]] = {
    FeedbackKind.NONE: (None, tokens.TEXT_FAINT),
    FeedbackKind.MUTED: ("info", tokens.TEXT_FAINT),
    FeedbackKind.OK: ("check", tokens.SUCCESS),
    FeedbackKind.WARNING: ("warn", tokens.WARNING),
    FeedbackKind.ERROR: ("xcircle", tokens.ERROR),
}


@dataclass(frozen=True)
class Feedback:
    """步驟下方的回饋行

    detail_rows 有內容時, 回饋行右側出現連結 (toggle_text), 展開後以表格列出;
    detail_headers 為空時不顯示表頭。
    """

    kind: FeedbackKind = FeedbackKind.NONE
    text: str = ""
    detail_rows: tuple[tuple[str, ...], ...] = ()
    detail_headers: tuple[str, ...] = ()
    toggle_text: str = ""
    detail_note: str = ""  # 展開後清單上方的一行說明 (例如樣本名稱的共同後綴)
    # 回饋行上的動作連結 (例如輸出資料夾裡有 run.json 時的「載入這次的設定」); 與 toggle 連結並排
    action_text: str = ""
    # 回饋行文字不可被省略 (一般最多佔 row_fb_share_pct, 其餘給路徑欄): 警告與連結並排時用
    keep_text: bool = False
    action_tip: str = ""  # 動作連結的完整說明 (連結文字短, 說明放 tooltip)


NO_FEEDBACK = Feedback()


def path_problem_feedback(found: tuple[str, str]) -> Feedback:
    """blast_path_problem 的 (標題, 說明) → 錯誤回饋: 第一行放在欄位下方, 其餘 (含路徑) 用「詳細」展開"""
    _title, message = found
    lines = [line.strip() for line in message.splitlines() if line.strip()]
    return Feedback(
        FeedbackKind.ERROR,
        lines[0].rstrip(chr(0x3002) + "."),
        tuple((line,) for line in lines[1:]),
        toggle_text=tr("詳細"),
    )


def _font_metrics(px: int, weight: int = 400) -> QFontMetricsF:
    return QFontMetricsF(theme.font_px(px, weight))


# --- 下拉 ---


class Dropdown(QAbstractButton):
    """下拉值 (取代 QComboBox): 右對齊的目前值加上下箭頭, 點下去彈出選單

    介面比照 QComboBox (currentText / currentIndex / setCurrentIndex / itemText / count /
    currentIndexChanged), 沒有項目時停用並顯示 placeholder。set_items 與程式設定值不發訊號。
    """

    currentIndexChanged = Signal(int)

    def __init__(self, placeholder: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._items: list[str] = []
        self._index = -1
        self._placeholder = placeholder
        self._error = False
        self.menu: PopupMenu | None = None
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)
        self.setEnabled(False)
        self.clicked.connect(self._open_menu)

    # --- 項目 ---

    def set_items(self, items: Sequence[str], current: int = -1) -> None:
        """換整份清單 (不發訊號); 有項目才可用"""
        self._items = list(items)
        self._index = current if 0 <= current < len(self._items) else -1
        self.setEnabled(bool(self._items))
        self.update()

    def count(self) -> int:
        return len(self._items)

    def itemText(self, index: int) -> str:
        return self._items[index]

    def currentIndex(self) -> int:
        return self._index

    def currentText(self) -> str:
        return self._items[self._index] if 0 <= self._index < len(self._items) else ""

    def setCurrentIndex(self, index: int) -> None:
        index = index if 0 <= index < len(self._items) else -1
        if index == self._index:
            return
        self._index = index
        self.update()
        if not self.signalsBlocked():
            self.currentIndexChanged.emit(index)

    def set_error(self, error: bool) -> None:
        self._error = error
        self.update()

    def set_placeholder(self, text: str) -> None:
        """沒有選定值時顯示的文字 (有項目但沒選時與「沒有項目」不同)"""
        self._placeholder = text
        self.update()

    # --- 選單 ---

    def _open_menu(self) -> None:
        if not self._items:
            return
        menu = PopupMenu(self)
        menu.min_width = SIZE["menu_version_w"] - SIZE["menu_pad"] * 2
        for i, name in enumerate(self._items):
            menu.add_item(str(i), name, checked=i == self._index)
        menu.triggered.connect(lambda key: self.setCurrentIndex(int(key)))
        self.menu = menu
        menu.popup(self, align="right")

    # --- 繪製 ---

    def _value_text(self) -> str:
        return self.currentText() or self._placeholder

    def value_left(self) -> float:
        """值的左緣 (本元件座標); 回饋行要避開這裡"""
        right = self.width() + self._origin_x() - SIZE["row_drop_right"]
        return right - text_width(self._value_text(), 13)

    def _origin_x(self) -> int:
        """本元件右緣到面板右緣的差 (下拉蓋住列的右半, 右緣與列的右緣重合; 面板外框 1px)"""
        return B

    def paintEvent(self, event: QPaintEvent) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        height = self.height()
        enabled = self.isEnabled()
        has_value = bool(self.currentText())
        fg = tokens.INK if (enabled and has_value) else tokens.TEXT_FAINT
        if self._error and has_value:
            fg = tokens.ERROR  # 錯誤不加外框 (與路徑欄一致)
        right = self.width() + self._origin_x() - SIZE["row_drop_right"]
        value = self._value_text()
        advance = paint.draw_text(p, right, 0, value, 13, fg, 400, h=height, align="r")
        arrow_x = self.width() + self._origin_x() - SIZE["row_drop_arrow"]
        icons.paint(
            p, "updown", arrow_x, (height - SIZE["icon"]) / 2, SIZE["icon"],
            tokens.TEXT_FAINT if enabled else tokens.TEXT_DISABLED,
        )  # fmt: skip
        box = QRectF(
            right - advance - SPACE["sm"],
            (height - SIZE["path_h"]) / 2,
            advance + SIZE["row_drop_right"] - SIZE["row_drop_arrow"] + SIZE["icon"] + SPACE["lg"],
            SIZE["path_h"],
        )
        if self.hasFocus():
            half = SIZE["focus_border"] / 2
            p.setPen(QPen(QColor(tokens.INK), SIZE["focus_border"]))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawRoundedRect(
                box.adjusted(half, half, -half, -half), RADIUS["path"], RADIUS["path"]
            )
        elif enabled and self.underMouse():
            p.setPen(QPen(QColor(tokens.INPUT_EDGE), B))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawRoundedRect(box.adjusted(0.5, 0.5, -0.5, -0.5), RADIUS["path"], RADIUS["path"])


# --- 步驟列 ---


class _DetailTable(QTableWidget):
    """「查看清單」展開的清單 (唯讀、不選取、不放 tooltip); 超過 list_max_rows 列時在框內捲動"""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.setShowGrid(False)
        self.verticalHeader().hide()
        self.verticalHeader().setDefaultSectionSize(SIZE["list_row_h"])
        self.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.setTextElideMode(Qt.TextElideMode.ElideMiddle)  # 長檔名保留頭尾, 中間最不具區分力
        self.horizontalHeader().setFixedHeight(SIZE["list_row_h"])
        self.horizontalHeader().setDefaultAlignment(
            Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter
        )
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)

    def fill(self, rows: Sequence[Sequence[str]], headers: Sequence[str]) -> None:
        columns = max(len(row) for row in rows)
        self.clear()
        self.setColumnCount(columns)
        self.setRowCount(len(rows))
        self.horizontalHeader().setVisible(bool(headers))
        if headers:
            self.setHorizontalHeaderLabels(list(headers))
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                self.setItem(r, c, QTableWidgetItem(value))
        shown = min(len(rows), SIZE["list_max_rows"])
        header_h = SIZE["list_row_h"] if headers else 0
        self.setFixedHeight(header_h + shown * SIZE["list_row_h"] + 2 * B)


class _StepFace(QWidget):
    """步驟列的上半 (固定列高): 編號圓、標題、回饋行畫在這裡; 路徑欄、按鈕、連結是子元件, 依幾何公式擺放"""

    def __init__(self, row: "StepRow") -> None:
        super().__init__(row)
        self.row = row
        self.setFixedHeight(SIZE["row_h"])
        self._fb_rect = QRectF()
        self._fb_shown = ""

    def _fb_widths(self) -> float:
        fb = self.row.feedback
        if not fb.text:
            return 0.0
        width = SIZE["row_fb_icon"] + SIZE["row_fb_icon_gap"] + text_width(fb.text, 13)
        if self.row.toggle_button.isVisibleTo(self):
            width += SIZE["row_link_gap"] + self.row.toggle_button.sizeHint().width()
        if fb.action_text:
            width += SIZE["row_link_gap"] + self.row.action_button.sizeHint().width()
        if self.row.help_button is not None:
            width += SIZE["row_link_gap"] + SIZE["help_btn"]
        return width

    def place(self) -> None:
        """擺放子元件並算出回饋行的實際文字 (放不下時尾端省略, 連結一定保留)"""
        row = self.row
        w, h = self.width(), self.height()
        if w <= 0:
            return
        tx = SIZE["row_title_x"] - B
        right = w - (SIZE["row_pad"] - B)
        limit = float(right)
        if row.path_field is not None:
            path_right = right
            if row.browse_button is not None:  # 文字列 (kind="text") 沒有「選擇」鈕
                button_w = row.browse_button.sizeHint().width()
                button_h = SIZE["btn_small_h"]
                row.browse_button.setGeometry(
                    right - button_w, (h - button_h) // 2, button_w, button_h
                )
                path_right = right - button_w - SIZE["row_path_gap"]
            title_w = text_width(row.title, 14)
            share = (w - tx) * SIZE["row_fb_share_pct"] / 100
            path_min = SIZE["path_min_w"]
            if row.feedback.keep_text:  # 文字與連結都要完整: 不受份額限制, 路徑欄讓出空間
                share, path_min = float("inf"), SIZE["path_min_w_tight"]
            row.path_field.setMinimumWidth(path_min)
            start = tx + max(title_w, min(self._fb_widths(), share)) + SIZE["row_val_gap"]
            room = max(float(path_min), path_right - start)
            shown = row.path_field.text() or row.path_field.placeholderText()
            natural = math.ceil(text_width(shown, 12)) + 2 * (B + SPACE["xs"] + 1)
            if row.path_field.hasFocus():
                width = min(max(room, 260.0), path_right - tx)
            else:
                width = min(max(natural, path_min), room)
            width = int(width)
            row.path_field.setGeometry(
                path_right - width, (h - SIZE["path_h"]) // 2, width, SIZE["path_h"]
            )
            limit = path_right - width - SPACE["lg"]
        if row.dropdown is not None:
            half = w // 2
            row.dropdown.setGeometry(half, 0, w - half, h)
            limit = min(limit, row.dropdown.value_left() - SPACE["lg"] + half)
        fb = row.feedback
        self._fb_shown = ""
        self._fb_rect = QRectF()
        self.setToolTip("")
        if not fb.detail_rows:
            row.toggle_button.hide()
        # 連結依序接在文字之後: 展開清單的連結、動作連結 (放不下時只省略文字, 連結一定保留)
        links = [
            b
            for b, shown in (
                (row.toggle_button, fb.detail_rows),
                (row.action_button, fb.action_text),
            )
            if shown
        ]
        row.action_button.setVisible(bool(fb.action_text and fb.text))
        if fb.text:
            text_x = tx + SIZE["row_fb_icon"] + SIZE["row_fb_icon_gap"]
            link_room = sum(b.sizeHint().width() + SIZE["row_link_gap"] for b in links)
            help_room = SIZE["help_btn"] + SIZE["row_link_gap"] if row.help_button else 0
            room = max(80.0, limit - text_x - link_room - help_room)
            self._fb_shown = _font_metrics(13).elidedText(
                fb.text, Qt.TextElideMode.ElideRight, math.floor(room)
            )
            self.setToolTip(fb.text if self._fb_shown != fb.text else "")  # 被省略的文字: 完整內容
            top = (h - self._block_h()) / 2 + SIZE["row_title_lh"] + SIZE["row_fb_gap"]
            self._fb_rect = QRectF(tx, top, 0, SIZE["row_fb_lh"])
            link_x = text_x + text_width(self._fb_shown, 13)
            for button in links:
                link_x += SIZE["row_link_gap"]
                button.setGeometry(
                    round(link_x),
                    round(top) - 1,
                    button.sizeHint().width(),
                    button.sizeHint().height(),
                )
                link_x += button.sizeHint().width()
            if row.help_button is not None:  # 緊接在文字 (與「詳細」連結) 之後, 與回饋行垂直置中
                after = text_x + text_width(self._fb_shown, 13) + link_room
                row.help_button.move(
                    round(after + SIZE["row_link_gap"]),
                    round(top + (SIZE["row_fb_lh"] - SIZE["help_btn"]) / 2),
                )
                row.help_button.show()
        elif row.help_button is not None:
            row.help_button.hide()
        self.update()

    def _block_h(self) -> int:
        return SIZE["row_title_lh"] + SIZE["row_fb_gap"] + SIZE["row_fb_lh"]

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self.place()

    def paintEvent(self, event: QPaintEvent) -> None:
        row = self.row
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        h = self.height()
        tx = SIZE["row_title_x"] - B
        if row.number is not None:
            paint.number_badge(
                p, SIZE["row_badge_cx"] - B, h / 2, str(row.number), row.state, SIZE["badge_d"]
            )
        dim = row.state == BadgeState.TODO
        color = tokens.TEXT_MUTED if dim else tokens.INK
        fb = row.feedback
        if self._fb_shown:
            top = (h - self._block_h()) / 2
            paint.draw_text(p, tx, top, row.title, 14, color, 400, h=SIZE["row_title_lh"])
            icon_name, fb_color = FEEDBACK_STYLE[fb.kind]
            y = self._fb_rect.top()
            if icon_name:
                icons.paint(p, icon_name, tx, y + 3, SIZE["row_fb_icon"], fb_color)
            paint.draw_text(
                p, tx + SIZE["row_fb_icon"] + SIZE["row_fb_icon_gap"], y, self._fb_shown, 13,
                fb_color, 400, h=SIZE["row_fb_lh"],
            )  # fmt: skip
        else:
            paint.draw_text(p, tx, 0, row.title, 14, color, 400, h=h)


class StepRow(QWidget):
    """一個步驟: 編號圓 (或無編號)、標題、右側路徑欄 + 「選擇」或下拉值、回饋行、可展開的清單

    kind="path" 是資料夾列 (路徑欄 + 選擇); kind="file" 是檔案列 (選擇開檔案對話框, 也接受拖入資料夾);
    kind="text" 是文字列 (只有輸入欄, 例如資料庫名稱); kind="drop" 是下拉列 (dropdown)。
    編號圓的狀態 (done / now / todo / error) 由頁面依欄位是否完成設定 (set_state)。
    """

    committed = Signal(str)  # 路徑欄 Enter 或離開欄位 (內容改過)
    browse_clicked = Signal()
    action_clicked = Signal()  # 回饋行的動作連結 (Feedback.action_text)

    def __init__(
        self,
        number: int | None,
        title: str,
        kind: str = "path",
        placeholder: str | None = None,
        parent: QWidget | None = None,
        help_id: str | None = None,
    ) -> None:
        super().__init__(parent)
        self.number = number
        self.title = title
        self.help_id = help_id
        self.state = BadgeState.TODO
        self._feedback = NO_FEEDBACK
        self.path_field: PathField | None = None
        self.browse_button: Button | None = None
        self.dropdown: Dropdown | None = None
        self.kind = kind
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)
        self.face = _StepFace(self)
        outer.addWidget(self.face)
        # 列上的「?」: 緊接在回饋行文字之後 (位置由 _StepFace.place 算), 不佔版面; 卡片說明這一列
        self.help_button: HelpButton | None = None
        if help_id is not None:
            self.help_button = HelpButton(help_id, self.face)
            self.help_button.region = lambda: QRect(self.mapToGlobal(QPoint(0, 0)), self.size())

        if kind in ("path", "file", "text"):
            self.path_field = PathField(placeholder, parent=self.face)
            self.path_field.committed.connect(self.committed)
            self.path_field.textChanged.connect(lambda _t: self.face.place())
            self.path_field.installEventFilter(self)
            if kind != "text":
                self.browse_button = Button(tr("選擇"), ButtonKind.SMALL, parent=self.face)
                self.browse_button.clicked.connect(self.browse_clicked)
        else:
            self.dropdown = Dropdown(placeholder or tr("尚未選擇"), self.face)
            self.dropdown.currentIndexChanged.connect(lambda _i: self.face.place())

        self.toggle_button = Button(tr("查看清單"), ButtonKind.LINK, parent=self.face)
        self.toggle_button.clicked.connect(self.toggle_list)
        self.toggle_button.hide()
        self.action_button = Button("", ButtonKind.LINK, parent=self.face)
        self.action_button.clicked.connect(self.action_clicked)
        self.action_button.hide()

        self._list_holder = QWidget()
        holder = QVBoxLayout(self._list_holder)
        holder.setContentsMargins(SIZE["row_title_x"] - B, 0, SIZE["row_pad"] - B, SIZE["list_gap"])
        holder.setSpacing(SPACE["xs"])
        # 折行: 長說明 (資料庫頁「怎麼處理」那句) 不可被省略號吃掉; 短說明 (NGS 的共同後綴) 外觀不變
        self._detail_note = label("", "meta", wrap=True)
        self._detail_note.hide()
        holder.addWidget(self._detail_note)
        self._table = _DetailTable()
        holder.addWidget(self._table)
        self._list_holder.hide()
        outer.addWidget(self._list_holder)

    def eventFilter(self, watched: QObject, event: QEvent) -> bool:
        if watched is self.path_field and event.type() in (
            QEvent.Type.FocusIn,
            QEvent.Type.FocusOut,
        ):
            QTimer.singleShot(0, self.face.place)
        return super().eventFilter(watched, event)

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self._fit_note()

    def _fit_note(self) -> None:
        """折行的說明固定成寬度算出的高度: 頁面的外層版面不做 height-for-width, 不固定的話第二行起會被下方元件蓋住"""
        width = self.width() - (SIZE["row_title_x"] - B) - (SIZE["row_pad"] - B)
        fit_wrapped_height(self._detail_note, width)

    # --- 狀態 ---

    def set_state(self, state: BadgeState) -> None:
        self.state = state
        self.face.update()

    def set_compact(self, compact: bool) -> None:
        self.face.setFixedHeight(SIZE["row_h_compact" if compact else "row_h"])
        self.face.place()

    @property
    def feedback(self) -> Feedback:
        return self._feedback

    @property
    def feedback_text(self) -> str:
        return self._feedback.text

    def set_feedback(self, feedback: Feedback, mark_field: bool = True) -> None:
        """顯示回饋行; mark_field 為真且為錯誤時, 路徑欄 (與下拉) 標紅框"""
        self._feedback = feedback
        is_error = mark_field and feedback.kind is FeedbackKind.ERROR
        if self.path_field is not None:
            self.path_field.set_error(is_error)
        if self.dropdown is not None:
            self.dropdown.set_error(is_error)
        has_detail = bool(feedback.detail_rows)
        self.toggle_button.setVisible(has_detail)
        self.toggle_button.setText(feedback.toggle_text or tr("查看清單"))
        self.action_button.setText(feedback.action_text)
        self.action_button.setToolTip(feedback.action_tip)
        self._list_holder.hide()
        self._detail_note.setText(feedback.detail_note)
        self._detail_note.setVisible(bool(feedback.detail_note))
        self._fit_note()
        if has_detail:
            self._table.fill(feedback.detail_rows, feedback.detail_headers)
        self.face.place()

    # --- 清單 ---

    @property
    def expanded(self) -> bool:
        return not self._list_holder.isHidden()

    @property
    def list_row_count(self) -> int:
        return self._table.rowCount() if self.expanded else 0

    def toggle_list(self) -> None:
        """展開或收合清單 (不做動畫)"""
        show = self._list_holder.isHidden() and bool(self._feedback.detail_rows)
        self._list_holder.setVisible(show)
        self.toggle_button.setText(
            tr("收合") if show else (self._feedback.toggle_text or tr("查看清單"))
        )
        self.face.place()

    # --- 焦點與對話框 ---

    def focus_chain(self) -> list[QWidget]:
        """這個步驟內可 Tab 到的元件 (依順序)"""
        chain: list[QWidget] = []
        if self.path_field is not None and self.browse_button is not None:
            chain += [self.path_field, self.browse_button]
        if self.dropdown is not None:
            chain.append(self.dropdown)
        chain += [self.toggle_button, self.action_button]
        if self.help_button is not None:
            chain.append(self.help_button)
        return chain

    def browse_folder(self, title: str) -> str | None:
        """開資料夾選擇對話框 (起點為目前路徑); 取消回傳 None"""
        start = ""
        if self.path_field is not None:
            current = self.path_field.path()
            start = current if current and Path(current).is_dir() else ""
        chosen = QFileDialog.getExistingDirectory(self, title, start)
        return chosen or None

    def browse_file(self, title: str, name_filter: str = "") -> str | None:
        """開檔案選擇對話框 (起點為目前路徑所在的資料夾); 取消回傳 None"""
        start = ""
        if self.path_field is not None and self.path_field.path():
            current = Path(self.path_field.path())
            folder = current if current.is_dir() else current.parent
            start = str(folder) if folder.is_dir() else ""
        chosen, _selected = QFileDialog.getOpenFileName(self, title, start, name_filter)
        return chosen or None

    # --- 拖放: 整列接受資料夾 (檔案列也接受檔案); 拖到任何地方都等同拖到路徑欄 ---

    def _dropped(self, mime: QMimeData) -> str:
        if self.kind == "file":
            return dropped_path(mime)
        return dropped_folder(mime) if self.kind == "path" else ""

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if self.path_field is not None and self._dropped(event.mimeData()):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event: QDropEvent) -> None:
        folder = self._dropped(event.mimeData())
        if self.path_field is None or not folder:
            event.ignore()
            return
        event.acceptProposedAction()
        self.path_field.setText(folder)
        self.path_field.committed.emit(folder)

    def showEvent(self, event: QShowEvent) -> None:
        super().showEvent(event)
        self.face.place()


# --- 設定列 ---


class ParamRow(QAbstractButton):
    """「參數」列: 圖示、標題、右側值與右箭頭; 整列可點 (clickable 為 False 時只是一行資訊, 沒有箭頭)"""

    def __init__(
        self, title: str, icon_name: str, clickable: bool, parent: QWidget | None = None
    ) -> None:
        super().__init__(parent)
        self.title = title
        self.icon_name = icon_name
        self.value = ""
        self.warning = False
        self.clickable = clickable
        self.round_top = False
        self.setFixedHeight(SIZE["set_row_h"])
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)
        if clickable:
            self.setCursor(Qt.CursorShape.PointingHandCursor)
            self.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        else:
            self.setFocusPolicy(Qt.FocusPolicy.NoFocus)

    def set_value(self, text: str, warning: bool = False) -> None:
        self.value = text
        self.warning = warning
        self.update()

    def set_compact(self, compact: bool) -> None:
        self.setFixedHeight(SIZE["set_row_h_compact" if compact else "set_row_h"])

    def paintEvent(self, event: QPaintEvent) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        w, h = self.width(), self.height()
        enabled = self.isEnabled()
        if self.clickable and enabled and (self.underMouse() or self.isDown()):
            radius = RADIUS["panel"] - B
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor(tokens.CONTROL_HOVER if self.isDown() else tokens.ROW_HOVER))
            if self.round_top:
                p.setClipRect(QRect(0, 0, w, h))
                p.drawRoundedRect(QRectF(0, 0, w, h + radius), radius, radius)
                p.setClipping(False)
            else:
                p.drawRect(0, 0, w, h)
        icons.paint(
            p, self.icon_name, SIZE["row_badge_cx"] - B - SIZE["icon"] / 2,
            (h - SIZE["icon"]) / 2, SIZE["icon"], tokens.TEXT_FAINT,
        )  # fmt: skip
        paint.draw_text(
            p, SIZE["row_title_x"] - B, 0, self.title, 14,
            tokens.INK if enabled else tokens.TEXT_DISABLED, 400, h=h,
        )  # fmt: skip
        right = w - (SIZE["row_pad"] - B)
        if self.clickable:
            icons.paint(
                p, "chev_r", w + B - SIZE["row_chev_right"], (h - SIZE["icon"]) / 2,
                SIZE["icon"], tokens.TEXT_FAINT,
            )  # fmt: skip
            right = w + B - SIZE["row_chev_right"] - SPACE["xs"] - 2
        paint.draw_text(
            p, right, 0, self.value, 12,
            (tokens.WARNING if self.warning else tokens.TEXT_MUTED) if enabled else tokens.TEXT_DISABLED,
            400, h=h, align="r", elide=max(0.0, right - SIZE["row_title_x"] - SPACE["xxl"] * 3),
        )  # fmt: skip
        if self.hasFocus():
            half = SIZE["focus_border"] / 2
            p.setPen(QPen(QColor(tokens.INK), SIZE["focus_border"]))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawRect(QRectF(0, 0, w, h).adjusted(half, half, -half, -half))


class StatusRow(QWidget):
    """設定卡片裡「圖示、標題、狀態點與狀態文字、右側按鈕」的一列 (中文名對照表與樣本資訊表共用)

    按鈕由左到右放進 _buttons, 全部靠右排; 狀態文字在按鈕左邊, 放不下時中段省略 (省略時才有 tooltip)。
    """

    def __init__(self, title: str, icon_name: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.title = title
        self.icon_name = icon_name
        self._status_text = ""
        self._shown_text = ""
        self._has_status = False
        self._dot_color = tokens.TEXT_FAINT
        self._text_color = tokens.TEXT_FAINT
        self._dot_x = 0.0
        self._text_x = 0.0
        self._buttons: list[Button] = []
        self.setFixedHeight(SIZE["set_row_h"])

    def set_compact(self, compact: bool) -> None:
        self.setFixedHeight(SIZE["set_row_h_compact" if compact else "set_row_h"])
        self._place()

    @property
    def status_text(self) -> str:
        return self._status_text

    def _set_status(self, text: str, dot_color: str, text_color: str) -> None:
        self._has_status = True
        self._status_text = text
        self._dot_color = dot_color
        self._text_color = text_color
        self._place()

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self._place()

    def _place(self) -> None:
        w, h = self.width(), self.height()
        if w <= 0:
            return
        right = w - (SIZE["row_pad"] - B)
        for button in reversed(self._buttons):
            if button.isHidden():
                continue
            hint = button.sizeHint()
            height = SIZE["btn_small_h"] if button.kind is ButtonKind.SMALL else hint.height()
            button.setGeometry(right - hint.width(), (h - height) // 2, hint.width(), height)
            right -= hint.width() + SIZE["set_btn_gap"]
        text_left = SIZE["row_title_x"] - B + text_width(self.title, 14) + SPACE["lg"]
        # 狀態文字與最左邊的按鈕相隔 set_status_gap (right 已含一個 set_btn_gap)
        status_right = right + SIZE["set_btn_gap"] - SIZE["set_status_gap"]
        dot = SIZE["set_status_dot"] + SIZE["set_status_dot_gap"]
        room = max(0.0, status_right - text_left - dot)
        metrics = _font_metrics(12)
        self._shown_text = metrics.elidedText(
            self._status_text, Qt.TextElideMode.ElideMiddle, math.floor(room)
        )
        advance = metrics.horizontalAdvance(self._shown_text)
        self._text_x = status_right - advance
        self._dot_x = self._text_x - SIZE["set_status_dot_gap"] - SIZE["set_status_dot"]
        # tooltip 只在文字被省略時才有
        self.setToolTip(self._status_text if self._shown_text != self._status_text else "")
        self.update()

    def paintEvent(self, event: QPaintEvent) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        h = self.height()
        icons.paint(
            p, self.icon_name, SIZE["row_badge_cx"] - B - SIZE["icon"] / 2, (h - SIZE["icon"]) / 2,
            SIZE["icon"], tokens.TEXT_FAINT,
        )  # fmt: skip
        paint.draw_text(p, SIZE["row_title_x"] - B, 0, self.title, 14, tokens.INK, 400, h=h)
        if not self._has_status:
            return
        radius = SIZE["set_status_dot"] / 2
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor(self._dot_color))
        p.drawEllipse(QRectF(self._dot_x, h / 2 - radius, 2 * radius, 2 * radius))
        paint.draw_text(p, self._text_x, 0, self._shown_text, 12, self._text_color, 400, h=h)


class RefRow(StatusRow):
    """「中文名對照表」列: 圖示、標題、狀態點與狀態文字、「補充表 n」「更換」"""

    supplement_clicked = Signal()
    replace_clicked = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(tr("中文名對照表"), "table", parent)
        self.supplement_button = Button(tr("補充表"), ButtonKind.SMALL, parent=self)
        self.supplement_button.clicked.connect(self.supplement_clicked)
        self.replace_button = Button(tr("更換"), ButtonKind.SMALL, parent=self)
        self.replace_button.clicked.connect(self.replace_clicked)
        self._buttons = [self.supplement_button, self.replace_button]

    def set_status(self, status: RefStatus, supplement_count: int | None) -> None:
        if status.state is RefState.MISSING:
            text = tr("{status} · {extra}", status=status.text, extra=status.second_line or "")
            text = status.text if not status.second_line else text
        else:
            text = tr("{file} · {status}", file=status.filename, status=status.text)
        self.supplement_button.setText(
            tr("補充表") if supplement_count is None else tr("補充表 {n}", n=supplement_count)
        )
        text_color = {
            RefState.STALE: tokens.WARNING,
            RefState.MISSING: tokens.ERROR,
        }.get(status.state, tokens.TEXT_FAINT)
        self._set_status(text, REF_DOT_COLORS[status.state], text_color)


class SampleInfoRow(QWidget):
    """「樣本資訊表」列 (只有 NGS): 圖示、標題、狀態、「詳細」連結與按鈕; 詳細清單展開在列的下方

    沒有使用: 狀態「未使用」, 按鈕「範本」「選擇」; 使用中: 狀態是檔名與一句話, 按鈕「更換」「移除」。
    有錯誤時狀態用錯誤色, 有提醒時用警告色, 兩者都可以用「詳細」逐筆列出。
    """

    template_clicked = Signal()
    choose_clicked = Signal()
    remove_clicked = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._detail_rows: tuple[tuple[str, ...], ...] = ()
        self._shown_kind = FeedbackKind.NONE
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)
        self.face = StatusRow(tr("樣本資訊表"), "table", self)
        outer.addWidget(self.face)
        self.template_button = Button(tr("範本"), ButtonKind.SMALL, parent=self.face)
        self.template_button.clicked.connect(self.template_clicked)
        self.choose_button = Button(tr("選擇"), ButtonKind.SMALL, parent=self.face)
        self.choose_button.clicked.connect(self.choose_clicked)
        self.change_button = Button(tr("更換"), ButtonKind.SMALL, parent=self.face)
        self.change_button.clicked.connect(self.choose_clicked)
        self.remove_button = Button(tr("移除"), ButtonKind.SMALL, parent=self.face)
        self.remove_button.clicked.connect(self.remove_clicked)
        self.toggle_button = Button(tr("詳細"), ButtonKind.LINK, parent=self.face)
        self.toggle_button.clicked.connect(self.toggle_list)
        self.face._buttons = [
            self.toggle_button,
            self.template_button,
            self.choose_button,
            self.change_button,
            self.remove_button,
        ]
        self._list_holder = QWidget()
        holder = QVBoxLayout(self._list_holder)
        holder.setContentsMargins(SIZE["row_title_x"] - B, 0, SIZE["row_pad"] - B, SIZE["list_gap"])
        self._table = _DetailTable()
        holder.addWidget(self._table)
        self._list_holder.hide()
        outer.addWidget(self._list_holder)
        self.show_unused(False, "")

    # --- 狀態 ---

    def set_compact(self, compact: bool) -> None:
        self.face.set_compact(compact)

    @property
    def status_text(self) -> str:
        return self.face.status_text

    @property
    def expanded(self) -> bool:
        return not self._list_holder.isHidden()

    @property
    def list_row_count(self) -> int:
        return self._table.rowCount() if self.expanded else 0

    def _show(
        self,
        text: str,
        kind: FeedbackKind,
        rows: tuple[tuple[str, ...], ...],
        in_use: bool,
        can_template: bool,
        template_tip: str,
        expand: bool,
    ) -> None:
        dot, color = {
            FeedbackKind.NONE: (tokens.TEXT_FAINT, tokens.TEXT_FAINT),
            FeedbackKind.MUTED: (tokens.TEXT_FAINT, tokens.TEXT_FAINT),
            FeedbackKind.OK: (tokens.SUCCESS, tokens.TEXT_FAINT),
            FeedbackKind.WARNING: (tokens.WARNING, tokens.WARNING),
            FeedbackKind.ERROR: (tokens.ERROR, tokens.ERROR),
        }[kind]
        self._shown_kind = kind
        for button in (self.template_button, self.choose_button):
            button.setVisible(not in_use)
        for button in (self.change_button, self.remove_button):
            button.setVisible(in_use)
        self.template_button.setEnabled(can_template)
        self.template_button.setToolTip("" if can_template else template_tip)
        changed = rows != self._detail_rows
        self._detail_rows = rows
        self.toggle_button.setVisible(bool(rows))
        was_open = self.expanded
        self._list_holder.hide()
        if rows:
            self._table.fill(rows, ())
        # 清單內容沒變時維持使用者展開或收合的樣子; 新出現的錯誤自動展開
        if rows and (expand if changed else was_open):
            self._list_holder.show()
        self.toggle_button.setText(tr("收合") if self.expanded else tr("詳細"))
        self.face._set_status(text, dot, color)

    def show_unused(self, can_template: bool, note: str) -> None:
        """沒有使用; note 是要多說的一句 (例如上次的檔案找不到), 空字串就只寫「未使用」"""
        text = tr("未使用") if not note else tr("未使用 · {note}", note=note)
        kind = FeedbackKind.WARNING if note else FeedbackKind.NONE
        tip = tr("要先選好樣本資料夾，範本才能列出裡面的樣本")
        self._show(text, kind, (), False, can_template, tip, False)

    def show_info(self, filename: str, text: str, kind: FeedbackKind, rows: Sequence[str]) -> None:
        """使用中: filename 與一句話的狀態、種類 (OK / WARNING / ERROR / MUTED) 與詳細清單的每一筆"""
        self._show(
            tr("{file} · {status}", file=filename, status=text),
            kind,
            tuple((row,) for row in rows),
            True,
            False,
            "",
            kind is FeedbackKind.ERROR,
        )

    # --- 清單 ---

    def toggle_list(self) -> None:
        show = self._list_holder.isHidden() and bool(self._detail_rows)
        self._list_holder.setVisible(show)
        self.toggle_button.setText(tr("收合") if show else tr("詳細"))
        self.face._place()

    def focus_chain(self) -> list[QWidget]:
        return [
            self.template_button,
            self.choose_button,
            self.change_button,
            self.remove_button,
            self.toggle_button,
        ]


# --- 進度面板 ---


class ProgressPanel(GroupCard):
    """執行中的進度面板: 步驟名稱與「第 k/n 步」、里程碑、每樣本進度

    目前里程碑的光暈呼吸 (1600ms 一個來回, 只在顯示且分析中時), 系統關閉動畫時不呼吸。
    """

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.milestone_labels: list[tuple[str, str]] = []
        self.title = ""
        self.meta = ""
        self.current = 0
        self.mode = MilestoneState.IDLE
        self.sample: tuple[int, int] | None = None
        self.per_sample = True
        self._halo_alpha = 255
        self._breath = QVariantAnimation(self)
        self._breath.setDuration(tokens.MOTION_MS["halo"])
        self._breath.setStartValue(1.0)
        self._breath.setKeyValueAt(0.5, tokens.HALO_MIN_OPACITY)
        self._breath.setEndValue(1.0)
        self._breath.setEasingCurve(theme.IN_OUT_SINE)
        self._breath.setLoopCount(-1)
        self._breath.valueChanged.connect(self._on_breath)
        self.help_button: HelpButton | None = None
        self.set_per_sample(True)

    def set_help(self, card_id: str | None) -> None:
        """標題列右端的說明「?」(流程說明); None 是不放。位置在面板自己的空白處, 不影響其他內容"""
        if self.help_button is not None:
            self.help_button.deleteLater()
            self.help_button = None
        if card_id is not None:
            self.help_button = HelpButton(card_id, self)
            # 流程說明的區塊是整個進度面板
            self.help_button.region = lambda: QRect(self.mapToGlobal(QPoint(0, 0)), self.size())
            self._place_help()
            self.help_button.show()

    def _place_help(self) -> None:
        if self.help_button is None:
            return
        size = SIZE["help_btn"]
        x = self.width() - SIZE["progress_pad"] - size
        y = SIZE["progress_title_y"] + (SIZE["row_title_lh"] - size) // 2
        self.help_button.move(x, y)

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self._place_help()

    def set_per_sample(self, per_sample: bool) -> None:
        self.per_sample = per_sample
        self.setFixedHeight(SIZE["progress_h" if per_sample else "progress_h_steps_only"])

    def set_steps(self, labels: list[tuple[str, str]]) -> None:
        self.milestone_labels = labels
        self.update()

    def set_state(
        self,
        title: str,
        meta: str,
        current: int,
        mode: MilestoneState,
        sample: tuple[int, int] | None,
    ) -> None:
        self.title, self.meta, self.current, self.mode, self.sample = (
            title,
            meta,
            current,
            mode,
            sample,
        )
        self._sync_breath()
        self.update()

    @property
    def breathing(self) -> bool:
        return self._breath.state() == QVariantAnimation.State.Running

    def _sync_breath(self) -> None:
        want = self.mode is MilestoneState.RUN and self.isVisible() and theme.animations_enabled()
        if want and not self.breathing:
            self._breath.start()
        elif not want and self.breathing:
            self._breath.stop()
            self._halo_alpha = 255
        elif not want:
            self._halo_alpha = 255

    def _on_breath(self, value: object) -> None:
        if isinstance(value, float):
            self._halo_alpha = round(255 * value)
            self.update()

    def showEvent(self, event: QShowEvent) -> None:
        super().showEvent(event)
        self._sync_breath()

    def hideEvent(self, event: QHideEvent) -> None:
        super().hideEvent(event)
        self._sync_breath()

    def paintEvent(self, event: QPaintEvent) -> None:
        super().paintEvent(event)
        if len(self.milestone_labels) < 2:
            return
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        pad = SIZE["progress_pad"]
        width = self.width()
        advance = paint.draw_text(
            p, pad, SIZE["progress_title_y"], self.title, 14, tokens.INK, 700,
            h=SIZE["row_title_lh"],
        )  # fmt: skip
        cancelling = self.mode is MilestoneState.CANCEL
        paint.draw_text(
            p, pad + advance + SIZE["progress_meta_gap"], SIZE["progress_title_y"], self.meta, 12,
            tokens.WARNING if cancelling else tokens.TEXT_FAINT, 400, h=SIZE["row_title_lh"],
        )  # fmt: skip
        paint.milestones(
            p, pad, SIZE["progress_ms_y"], width - 2 * pad, self.milestone_labels, self.current,
            self.mode, self._halo_alpha,
        )  # fmt: skip
        if self.per_sample and self.sample is not None:
            k, n = self.sample
            widest = tr("樣本 {k}/{n}", k=n, n=n)
            label_w = max(SIZE["progress_label_min_w"], math.ceil(text_width(widest, 12)) + pad)
            paint.draw_text(
                p, pad, SIZE["progress_samples_y"], tr("樣本 {k}/{n}", k=k, n=n), 12,
                tokens.TEXT_MUTED, 400, h=SIZE["section_h"],
            )  # fmt: skip
            paint.sample_cells(
                p, pad + label_w, SIZE["progress_samples_y"] + SIZE["progress_cells_dy"],
                width - 2 * pad - label_w, k - 1, n, not cancelling,
            )  # fmt: skip


class RunSummary(GroupCard):
    """「這次的設定」唯讀列: 標籤在左 (muted)、值在右 (ink); 緊湊模式收成一列, 點一下展開"""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.items: list[tuple[str, str]] = []
        self.short = ""
        self.compact = False
        self.expanded = False
        self.setCursor(Qt.CursorShape.ArrowCursor)
        self._apply_height()

    def set_items(self, items: list[tuple[str, str]], short: str) -> None:
        """items 是 (標籤, 值); short 是收成一列時顯示的一行文字"""
        self.items, self.short = items, short
        self._apply_height()
        self.update()

    def set_compact(self, compact: bool) -> None:
        self.compact = compact
        if not compact:
            self.expanded = False
        self._apply_height()
        self.update()

    @property
    def collapsed(self) -> bool:
        return self.compact and not self.expanded

    def row_count(self) -> int:
        return 1 if self.collapsed else len(self.items)

    def _apply_height(self) -> None:
        row = SIZE["ro_row_h_compact" if self.compact else "ro_row_h"]
        self.setFixedHeight(row * max(1, self.row_count()) + 2 * B)

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        if self.compact:
            self.expanded = not self.expanded
            self._apply_height()
            self.update()
        super().mouseReleaseEvent(event)

    def separator_ys(self) -> list[int]:
        row = SIZE["ro_row_h_compact" if self.compact else "ro_row_h"]
        return [B + i * row for i in range(1, self.row_count())]

    def paintEvent(self, event: QPaintEvent) -> None:
        super().paintEvent(event)
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        pad = SIZE["row_pad"]
        row = SIZE["ro_row_h_compact" if self.compact else "ro_row_h"]
        width = self.width()
        if self.collapsed:
            chevron = "chev_d"
            icons.paint(
                p, chevron, width - pad - SIZE["icon"], B + (row - SIZE["icon"]) / 2,
                SIZE["icon"], tokens.TEXT_FAINT,
            )  # fmt: skip
            paint.draw_text(
                p, pad, B, self.short, 12, tokens.TEXT_MUTED, 400, h=row,
                elide=width - 2 * pad - SIZE["icon"] - SPACE["md"],
            )  # fmt: skip
            return
        for i, (name, value) in enumerate(self.items):
            y = B + i * row
            label_w = paint.draw_text(p, pad, y, name, 13, tokens.TEXT_MUTED, 400, h=row)
            paint.draw_text(
                p, width - pad, y, value, 13, tokens.INK, 400, h=row, align="r",
                elide=width - 2 * pad - label_w - SPACE["xxl"],
            )  # fmt: skip
        if self.compact:
            icons.paint(
                p, "chev_u", width - pad - SIZE["icon"], B + (row - SIZE["icon"]) / 2,
                SIZE["icon"], tokens.TEXT_FAINT,
            )  # fmt: skip


# --- 動作列 ---


class BarMode(StrEnum):
    """動作列狀態"""

    BLOCKED = "blocked"  # 還不能開始 (按鈕停用)
    READY = "ready"  # 可以開始
    RUNNING = "running"
    CANCELLING = "cancelling"
    CANCELLED = "cancelled"  # 已取消, 可再開始


_STARTABLE = (BarMode.READY, BarMode.CANCELLED)


class ActionBar(QWidget):
    """底部列 (分析分頁): 狀態文字在左, 「Log」與主要按鈕在右

    高度與左右邊距由外殼決定 (內容欄寬、52 - 1); 執行中上緣的總進度線由外殼畫。
    提示 (toast) 顯示時暫時蓋住狀態文字。
    """

    start_clicked = Signal()
    cancel_clicked = Signal()
    log_clicked = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._mode = BarMode.BLOCKED
        layout = QHBoxLayout(self)
        # 下緣多留 1px: 外殼給的高度含上緣線, 這樣 30 高的按鈕上下各 10 / 11 的差距落在奇數高度的兩側
        layout.setContentsMargins(0, 0, 0, B)
        layout.setSpacing(PART_GAP)
        self.status = StatusLine()
        self.log_button = Button("Log", ButtonKind.GHOST, "log")
        self.log_button.clicked.connect(self.log_clicked)
        self.start_button = Button(tr("開始分析"), ButtonKind.PRIMARY)
        self.start_button.clicked.connect(self.start_clicked)
        self.cancel_button = Button(tr("取消"), ButtonKind.SECONDARY)
        self.cancel_button.clicked.connect(self.cancel_clicked)
        layout.addWidget(self.status, 1)
        layout.addWidget(self.log_button)
        layout.addWidget(self.start_button)
        layout.addWidget(self.cancel_button)
        self.toast = Toast(self)
        self.toast.hide()
        self._toast_timer = QTimer(self)
        self._toast_timer.setSingleShot(True)
        self._toast_timer.timeout.connect(self._end_toast)
        self.set_state(BarMode.BLOCKED, [])

    @property
    def mode(self) -> BarMode:
        return self._mode

    @property
    def status_text(self) -> str:
        return self.status.text

    def set_state(
        self,
        mode: BarMode,
        parts: list[tuple[str, str]],
        icon_name: str | None = None,
        icon_color: str = "",
    ) -> None:
        """切換動作列狀態; parts 是 (樣式, 已翻譯文字) 的片段 (樣式見 PART_STYLES)"""
        self._mode = mode
        running = mode in (BarMode.RUNNING, BarMode.CANCELLING)
        self.status.set_content(parts, icon_name, icon_color)
        self.start_button.setVisible(not running)
        self.cancel_button.setVisible(running)
        self.start_button.setEnabled(mode in _STARTABLE)
        self.cancel_button.setEnabled(mode is BarMode.RUNNING)
        self.cancel_button.setText(tr("取消中…") if mode is BarMode.CANCELLING else tr("取消"))

    def show_toast(self, text: str) -> None:
        self.status.hide()
        self.toast.setGeometry(0, 0, SIZE["toast_max_w"], self.height())
        self.toast.show()
        self.toast.show_text(text)
        total = tokens.MOTION_MS["toast_in"] + tokens.MOTION_MS["toast_hold"]
        self._toast_timer.start(total + tokens.MOTION_MS["toast_out"])

    def _end_toast(self) -> None:
        self.toast.hide()
        self.status.show()

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self.toast.setGeometry(0, 0, min(SIZE["toast_max_w"], self.width() // 2), self.height())

    def focus_chain(self) -> list[QWidget]:
        return [self.start_button, self.cancel_button, self.log_button]


class PageBar(QWidget):
    """頁面交給外殼的底部列: 分析分頁用動作列, 結果分頁用結果元件的底部列"""

    def __init__(self, action: ActionBar, results_bar: QWidget) -> None:
        super().__init__()
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        self.stack = QStackedWidget()
        self.stack.addWidget(action)
        self.stack.addWidget(results_bar)
        layout.addWidget(self.stack)
        self._action = action
        self._results = results_bar

    def show_results(self, results: bool) -> None:
        self.stack.setCurrentWidget(self._results if results else self._action)


# --- 頁面骨架 ---


@dataclass(frozen=True)
class SampleScan:
    """掃描樣本資料夾的結果: count 為 None 代表不能開始 (原因在 reason)"""

    count: int | None
    feedback: Feedback
    reason: str = ""


@dataclass
class _Sticky:
    """動作列上保留到下一次操作的訊息 (取消說明、無法開始)"""

    mode: BarMode
    parts: list[tuple[str, str]]
    icon_name: str | None = None
    icon_color: str = ""
    cancelled_at: str | None = None  # 已取消時停在哪一步 (蝦虎的句子用)


@dataclass
class _RunInfo:
    """一次分析的進行狀況 (時間用單調時鐘的秒數)"""

    count: int
    steps_total: int
    started: float
    step: int = 0
    step_started: float = 0.0
    last_progress: float = 0.0
    fraction: float | None = None
    sample: tuple[int, int] | None = None  # (第 k 個, 共 n 個): 目前這一步的樣本進度
    cancel_requested_at: float | None = None
    text: str = ""


@dataclass(frozen=True)
class StepInfo:
    """一個流程步驟: letter 是里程碑上的字母 / 數字, short 是里程碑標籤, title 是面板標題用的完整名稱 (已翻譯)"""

    letter: str
    short: str
    title: str


class _PrimerConfig(Protocol):
    """兩種分析設定 (NGSConfig、SangerConfig) 共有的部分: 目前的 Primer 組合"""

    primer_set: PrimerSet


class AnalysisPage(AnalysisPageBase):
    """NGS / Sanger 共用的分析頁骨架 (分析分頁的表單與進度、結果分頁、底部列、開始與結束流程)"""

    results_kind: ClassVar[str] = ""
    per_sample: ClassVar[bool] = False  # 進度回報是否含每樣本進度 (NGS 才有)
    settings_profile: ClassVar[SettingsProfile]  # 設定對話框的內容 (工具清單也取自這裡)
    # BLAST 資料庫列的文字 (N_ 原文, 顯示時 tr)
    database_dir_label: ClassVar[str] = N_("BLAST 資料庫資料夾")
    database_choice_label: ClassVar[str] = N_("使用的 BLAST 資料庫")
    database_choice_placeholder: ClassVar[str] = N_("先選 BLAST 資料庫資料夾")
    database_browse_title: ClassVar[str] = N_("選擇 BLAST 資料庫資料夾")
    # 說明卡片的編號 (help_cards.CARDS): 「樣本與 BLAST 資料庫」「分析設定」標題旁與進度面板的「?」
    help_samples: ClassVar[str] = ""
    help_settings: ClassVar[str] = ""
    help_flow: ClassVar[str] = ""

    def __init__(self, shell: Shell, parent: QWidget | None = None) -> None:
        super().__init__(shell, parent)
        self.tool_overrides: dict[str, str] = {}
        # 記住的 Primer 組合名稱 (ui_state); 找不到時改用預設, 但名稱照樣保留, 直到使用者在設定按「確定」
        self._remembered_primer = ""
        self._missing_primer = ""
        self._auto_tools: dict[str, str] | None = None
        self._preferred_selector = ""
        self._now: Callable[[], float] = time.monotonic
        self._tab = TAB_ANALYSIS
        self._running = False
        self._runner: TaskRunner | None = None
        self._run: object | None = None
        self._info: _RunInfo | None = None
        self._other_title: str | None = None
        self._sticky: _Sticky | None = None
        self._flow_failed = False
        self._preflight_fields: set[str] = set()
        self._samples_count: int | None = None
        self._samples_reason = ""
        self._outputs_reason = ""
        self._database_reason = ""
        self._database_ready = False
        self._compact = False
        self._last_say: Say | None = None  # 最後一次通知外殼的句子
        self._held_say: Say | None = None  # 最近一次算出的句子: 選句時沿用它, 同一時刻不重抽
        self._last_fact = ""
        self._steps = self.step_definitions()
        self._gaps: list[QSpacerItem] = []

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        # 表單 (沒有在分析時)
        self.form_view = QWidget()
        form = QVBoxLayout(self.form_view)
        form.setContentsMargins(0, SIZE["block_gap"], 0, SIZE["block_gap"])
        form.setSpacing(0)
        form.addWidget(SectionHeader(tr("樣本與 BLAST 資料庫"), self.help_samples or None))
        form.addSpacing(SIZE["section_gap"])
        self.database_row = self.build_database_row()
        self.samples_row = StepRow(2, tr("樣本資料夾"))
        self.outputs_row = StepRow(3, tr("輸出資料夾"))
        self.inputs_card = GroupCard()
        for row in self.input_rows():
            self.inputs_card.add_row(row)
        form.addWidget(self.inputs_card)
        self._add_gap(form)
        form.addWidget(SectionHeader(tr("分析設定"), self.help_settings or None))
        form.addSpacing(SIZE["section_gap"])
        self.settings_card = GroupCard()
        self.params_row = ParamRow(tr("參數"), "sliders", True)
        self.params_row.round_top = True
        self.ref_row = RefRow()
        self.settings_card.add_row(self.params_row)
        self.settings_card.add_row(self.ref_row)
        self.extra_rows = self.extra_settings_rows()
        for extra in self.extra_rows:
            self.settings_card.add_row(extra)
        form.addWidget(self.settings_card)
        form.addStretch(1)
        outer.addWidget(self.form_view)

        # 執行中: 進度面板與「這次的設定」
        self.run_view = QWidget()
        run = QVBoxLayout(self.run_view)
        run.setContentsMargins(0, SIZE["block_gap"], 0, SIZE["block_gap"])
        run.setSpacing(0)
        self.progress = ProgressPanel()
        self.progress.set_per_sample(self.per_sample)
        self.progress.set_help(self.help_flow or None)
        self.progress.set_steps([(step.letter, step.short) for step in self._steps])
        run.addWidget(self.progress)
        self._add_gap(run)
        run.addWidget(section_label(tr("這次的設定")))
        run.addSpacing(SIZE["section_gap"])
        self.run_summary = RunSummary()
        run.addWidget(self.run_summary)
        run.addStretch(1)
        self.run_view.hide()
        outer.addWidget(self.run_view)

        # 結果分頁
        self.results = ResultsView(self.results_kind)
        self.results.hide()
        outer.addWidget(self.results)
        self.results.open_log_requested.connect(self.shell.show_log)
        self.results.report_problem_requested.connect(self.shell.copy_diagnostics)
        self.results.back_requested.connect(lambda: self.set_current_tab(TAB_ANALYSIS))
        self.results.say_changed.connect(self._publish)

        # 底部列
        self.action = ActionBar()
        self.action.start_clicked.connect(self.start_analysis)
        self.action.cancel_clicked.connect(self.cancel_analysis)
        self.action.log_clicked.connect(self.shell.show_log)
        self._bar = PageBar(self.action, self.results.bottom_bar())

        self.samples_row.committed.connect(lambda _text: self._on_samples_changed())
        self.samples_row.browse_clicked.connect(self._browse_samples)
        self.outputs_row.committed.connect(lambda _text: self._on_outputs_changed())
        self.outputs_row.browse_clicked.connect(self._browse_outputs)
        self.outputs_row.action_clicked.connect(self.on_outputs_action)
        self.ref_row.supplement_clicked.connect(self.shell.open_supplement)
        self.ref_row.replace_clicked.connect(self.shell.change_ref)
        self.params_row.clicked.connect(self._on_params_clicked)
        for row in (self.database_row, self.samples_row, self.outputs_row):
            row.setAcceptDrops(True)

        # 每秒一次: 已執行時間與蝦虎的句子 (只在分析中跑)
        self._clock = QTimer(self)
        self._clock.setInterval(CLOCK_MS)
        self._clock.timeout.connect(self._tick)
        # 前一個分析還在收尾時, 等它結束再放行
        self._poll = QTimer(self)
        self._poll.setInterval(POLL_MS)
        self._poll.timeout.connect(self._refresh_action)

        self._shortcuts: list[QShortcut] = []
        for keys in ("Ctrl+Return", "Ctrl+Enter"):
            shortcut = QShortcut(QKeySequence(keys), self)
            shortcut.activated.connect(self._start_if_ready)
            self._shortcuts.append(shortcut)
        open_results = QShortcut(QKeySequence("Ctrl+O"), self)
        open_results.activated.connect(self._open_results_if_shown)
        self._shortcuts.append(open_results)
        settings = QShortcut(QKeySequence("Ctrl+,"), self)
        settings.activated.connect(self._settings_shortcut)
        self._settings_shortcut_obj = settings

    def _add_gap(self, layout: QVBoxLayout) -> None:
        item = QSpacerItem(
            0, SIZE["block_gap"], QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Fixed
        )
        layout.addSpacerItem(item)
        self._gaps.append(item)

    # --- 子類別 hook ---

    def step_definitions(self) -> list[StepInfo]:
        raise NotImplementedError

    def scan_samples(self, folder: Path) -> SampleScan:
        raise NotImplementedError

    def outputs_note(self, folder: Path, sample_count: int | None) -> Feedback:
        raise NotImplementedError

    def extra_settings_rows(self) -> list[SampleInfoRow]:
        """「分析設定」卡片在「中文名對照表」之後多出的列 (NGS 的樣本資訊表); 沒有就回傳空清單"""
        return []

    def settings_problem(self) -> tuple[str, str] | None:
        """分析設定裡有錯誤而不能開始時回傳 (列名稱, 原因); 沒有就是 None (不是欄位驗證, 不進蝦虎的選句)"""
        return None

    def on_outputs_action(self) -> None:
        """輸出資料夾列的動作連結 (outputs_note 回傳的 Feedback.action_text) 被按下"""

    def save_values(self) -> dict[str, str]:
        """要記住的欄位 (鍵見 ui_state 的 *_FOLDER_KEYS / *_TEXT_KEYS; 只含有值的)"""
        values: dict[str, str] = {}
        for key, row in (
            ("database_path", self.database_row),
            ("samples_path", self.samples_row),
            ("outputs_path", self.outputs_row),
        ):
            path = row.path_field.path() if row.path_field else ""
            if path and Path(path).is_dir():
                values[key] = path
        if self._database_ready:
            values["database_selector"] = self.db_combo.currentText()
        if self._remembered_primer:
            values["primer_set"] = self._remembered_primer
        return values

    def prepare_run(self) -> object:
        """呼叫 prepare_*_run; 檢查沒過丟 PreflightError"""
        raise NotImplementedError

    def run_sample_count(self, run: object) -> int:
        raise NotImplementedError

    def run_work(self, run: object) -> Callable[..., object]:
        """交給 TaskRunner.start 的函式 (work(report, cancel))"""
        raise NotImplementedError

    def deliver_report(self, report: object, elapsed: float) -> None:
        raise NotImplementedError

    def summary_text(self) -> str:
        """「參數」列的值與標頭右側的事實 (已翻譯); 共用的部分見 primer_summary / mark_modified"""
        raise NotImplementedError

    def primer_config(self) -> _PrimerConfig:
        """子類別的設定物件 (NGSConfig、SangerConfig); 共用的 Primer 組合處理改它的 primer_set"""
        raise NotImplementedError

    def settings_values(self) -> SettingsValues:
        """目前的設定 (給設定對話框與「已修改」的判斷)"""
        raise NotImplementedError

    def apply_config(self, values: SettingsValues) -> None:
        """設定對話框按「確定」後: 把門檻等值寫進子類別的設定 (Primer 組合由 apply_settings 處理)"""
        raise NotImplementedError

    def on_database_evaluated(self) -> None:
        """資料庫欄位重新判斷或改選資料庫之後 (NGS 用來預讀)"""

    def run_summary_items(self) -> tuple[list[tuple[str, str]], str]:
        """「這次的設定」的 (標籤, 值) 清單與緊湊模式的一行文字 (開始分析時取用)"""
        raise NotImplementedError

    def say_context(self) -> Say | None:
        """子類別對蝦虎句子的覆寫 (例如預讀尚未完成時的 H-2); 沒有就回傳 None"""
        return None

    def on_running_ui(self, running: bool) -> None:
        """子類別在開始 / 結束時停用或恢復自己的元件"""

    def missing_database(self) -> bool:
        """資料庫還沒選好 (用來列在「還缺」); 已經有錯的 (例如路徑含中文) 不算缺, 動作列直接寫原因"""
        return not self._database_ready and not self._database_reason

    @property
    def state_section(self) -> str:
        return self.mode_key

    # --- BLAST 資料庫列: 資料夾 + 「使用的 BLAST 資料庫」下拉 (NGS 與 Sanger 同一套) ---

    def build_database_row(self) -> StepRow:
        row = StepRow(1, tr(self.database_dir_label))
        assert row.path_field is not None
        row.path_field.setPlaceholderText(tr("尚未選擇"))
        self.choice_row = StepRow(
            None,
            tr(self.database_choice_label),
            kind="drop",
            placeholder=tr(self.database_choice_placeholder),
        )
        assert self.choice_row.dropdown is not None
        self.db_combo = self.choice_row.dropdown
        self.db_combo.currentIndexChanged.connect(self._on_database_selected)
        row.committed.connect(lambda _text: self.on_database_changed())
        row.browse_clicked.connect(self._browse_database)
        return row

    def input_rows(self) -> list[StepRow]:
        """輸入面板的列 (依顯示順序)"""
        return [self.database_row, self.choice_row, self.samples_row, self.outputs_row]

    def _browse_database(self) -> None:
        chosen = self.database_row.browse_folder(tr(self.database_browse_title))
        if chosen and self.database_row.path_field:
            self.database_row.path_field.set_path(chosen)
            self.on_database_changed()

    def _on_database_selected(self) -> None:
        self._clear_notices()
        self._database_ready = self.db_combo.isEnabled() and self.db_combo.currentIndex() >= 0
        self.on_database_evaluated()
        self._after_edit()

    def fill_database(self, database_dir: str, database: str) -> None:
        if self.database_row.path_field is not None and database_dir:
            self.database_row.path_field.set_path(database_dir)
        self._preferred_selector = database

    def eval_database(self) -> None:
        """依資料庫資料夾更新下拉、self._database_ready / _database_reason 與回饋"""
        field_ = self.database_row.path_field
        assert field_ is not None
        text = field_.path()
        combo = self.db_combo
        wanted = self._preferred_selector or (combo.currentText() if combo.isEnabled() else "")
        self._preferred_selector = ""
        self._database_ready, self._database_reason = False, ""
        feedback = (
            Feedback(FeedbackKind.MUTED, tr("含 BLAST 資料庫（.nal 或 .ndb）"))
            if not text
            else NO_FEEDBACK
        )
        mark_field = True
        names: list[str] = []
        if text and not Path(text).is_dir():
            self._database_reason = tr("資料夾不存在，請重新選擇")
            feedback = Feedback(FeedbackKind.ERROR, self._database_reason)
        elif found := blast_path_problem(Path(text), tr(self.database_dir_label)) if text else None:
            # 與開始前檢查 (ngs.blast_database_problem) 同一個函式; 在欄位上先擋, 不必等按下開始
            feedback = path_problem_feedback(found)
            self._database_reason = feedback.text
        elif text:
            try:
                names = sorted(scan_databases(Path(text)))
            except OSError as error:
                self._database_reason = tr("無法讀取資料夾：{error}", error=error)
                feedback = Feedback(FeedbackKind.ERROR, self._database_reason)
            else:
                if not names:
                    feedback = Feedback(FeedbackKind.ERROR, tr("這個資料夾裡沒有 .nal / .ndb"))
                    mark_field = False
                elif not has_taxdb(Path(text)):
                    feedback = Feedback(
                        FeedbackKind.WARNING,
                        tr("找不到 taxdb.btd / taxdb.bti，結果的學名會是 N/A"),
                    )
                else:
                    feedback = Feedback(
                        FeedbackKind.OK, tr("找到 {count} 個 BLAST 資料庫", count=len(names))
                    )
        combo.set_placeholder(tr(self.database_choice_placeholder))
        combo.blockSignals(True)
        combo.set_items(names, names.index(wanted) if wanted in names else (0 if names else -1))
        combo.blockSignals(False)
        combo.set_error(bool(text) and not names and not self._database_reason)
        self._database_ready = bool(names)
        self.database_row.set_feedback(feedback, mark_field=mark_field)
        self.on_database_evaluated()

    # --- 設定: Primer 組合 (記住名稱)、門檻與工具 (只在這次執行有效) ---

    def _restore_primer(self, name: str) -> None:
        """套用上次選的 Primer 組合; 名稱已不存在 (檔案被改或刪) 時用預設並明講, 不無聲換掉"""
        self._remembered_primer = name
        if not name:
            return
        key = name_key(name)
        found = next(
            (s for s in (*BUILTIN_SETS, *load_custom_primers().sets) if name_key(s.name) == key),
            None,
        )
        if found is None:
            logger.warning(
                tr(
                    "上次用的「{name}」找不到，已改用 {fallback}",
                    name=name,
                    fallback=DEFAULT_SET.name,
                )
            )
            self._missing_primer = name
            self.primer_config().primer_set = DEFAULT_SET
        else:
            self.primer_config().primer_set = found
        self._after_eval()  # 參數列與標頭的摘要跟著換

    def primer_notice(self) -> str:
        """上次的組合找不到時的完整說明 (設定對話框顯示); 沒有則空字串"""
        if not self._missing_primer:
            return ""
        return tr(
            "上次用的「{name}」找不到，已改用 {fallback}",
            name=self._missing_primer,
            fallback=DEFAULT_SET.name,
        )

    def primer_summary(self) -> str:
        """參數摘要裡的 Primer 組合名稱 (上次的組合找不到時寫明改用哪一個)"""
        primer = display_name(self.primer_config().primer_set)
        if self._missing_primer:
            primer = tr("找不到上次的組合，改用 {name}", name=primer)
        return primer

    def mark_modified(self, summary: str) -> str:
        """設定與預設不同時, 摘要後面加「已修改」"""
        return tr("{summary} · 已修改", summary=summary) if self.settings_modified() else summary

    def settings_modified(self) -> bool:
        """設定是否和預設不同 (Primer、門檻或手動指定的工具)"""
        return self.settings_values() != self.settings_profile.defaults() or bool(
            self.tool_overrides
        )

    def summary_warning(self) -> bool:
        """「參數」列的值是否要用警告色 (上次的 Primer 組合找不到, 已改用預設)"""
        return bool(self._missing_primer)

    def auto_tools(self) -> dict[str, str]:
        """自動偵測的工具路徑 (第一次開設定時才偵測); 找不到的為空字串"""
        if self._auto_tools is None:
            self._auto_tools = {
                name: str(path) if (path := find_tool(name)) else ""
                for name in self.settings_profile.tools
            }
        return self._auto_tools

    def _settings_shortcut(self) -> None:
        if self.isVisible() and not self._running:
            self.open_settings()

    def _on_params_clicked(self) -> None:
        self.open_settings()

    def make_settings_dialog(self) -> SettingsDialog:
        return SettingsDialog(
            self.settings_values(),
            self.auto_tools(),
            self,
            notice=self.primer_notice(),
            profile=self.settings_profile,
        )

    def open_settings(self) -> None:
        """開設定對話框; 確定後套用到這次執行 (只記住 Primer 組合的名稱, 門檻與工具不記)"""
        if self._running:
            return
        dialog = self.make_settings_dialog()
        if dialog.exec() != SettingsDialog.DialogCode.Accepted:
            return
        self.apply_settings(dialog.values())

    def apply_settings(self, values: SettingsValues) -> None:
        self.primer_config().primer_set = values.primer_set
        # 未儲存的自訂組合沒有名稱可記: 下次啟動回到預設 (摘要寫著「自訂（未儲存）」)
        self._remembered_primer = values.primer_set.name
        self._missing_primer = ""
        self.apply_config(values)
        self.tool_overrides = dict(values.tool_overrides)
        self._clear_notices()
        self._save_state()
        self._after_eval()

    # --- 欄位 ---

    def _folder_error_text(self) -> str:
        return tr("資料夾不存在，請重新選擇")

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
        self._after_eval()

    def samples_hint(self) -> str:
        """樣本資料夾還沒填時, 回饋行提示這格要放什麼"""
        raise NotImplementedError

    def _eval_samples(self) -> None:
        field_ = self.samples_row.path_field
        assert field_ is not None
        text = field_.path()
        if not text:
            self._samples_count, self._samples_reason = None, ""
            self.samples_row.set_feedback(Feedback(FeedbackKind.MUTED, self.samples_hint()))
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
            feedback = Feedback(FeedbackKind.MUTED, tr("建議用新的空資料夾"))
        elif not Path(text).is_dir():
            self._outputs_reason = self._folder_error_text()
            feedback = Feedback(FeedbackKind.ERROR, self._outputs_reason)
        elif self._same_folder(text):
            self._outputs_reason = tr("輸出資料夾不可與樣本資料夾相同")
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
        self._after_eval()

    def _after_eval(self) -> None:
        """欄位驗證完: 更新編號圓、動作列、參數摘要與蝦虎"""
        self._refresh_badges()
        self.params_row.set_value(self.summary_text(), self.summary_warning())
        self._refresh_action()
        self._publish()

    def _save_state(self) -> None:
        values = {k: v for k, v in self.save_values().items() if v}
        ui_state.save_state(self.state_section, values)

    def restore_state(self, folder_keys: Sequence[str], text_keys: Sequence[str]) -> dict[str, str]:
        return ui_state.load_state(self.state_section, folder_keys, text_keys)

    # --- 編號圓與動作列狀態 ---

    def field_done(self) -> dict[str, bool]:
        """各欄位是否已填好且沒有錯誤"""
        outputs = self.outputs_row.path_field
        return {
            "database": self._database_ready and not self._database_reason,
            "samples": self._samples_count is not None and not self._samples_reason,
            "outputs": bool(outputs and outputs.path()) and not self._outputs_reason,
        }

    def _refresh_badges(self) -> None:
        done = self.field_done()
        now_assigned = False
        for key, row in self.rows().items():
            if row.feedback.kind is FeedbackKind.ERROR or key in self._preflight_fields:
                row.set_state(BadgeState.ERROR)
            elif done[key]:
                row.set_state(BadgeState.DONE)
            elif not now_assigned:
                row.set_state(BadgeState.NOW)
                now_assigned = True
            else:
                row.set_state(BadgeState.TODO)
        self.choice_row.set_state(BadgeState.DONE if self.db_combo.isEnabled() else BadgeState.TODO)

    def missing_items(self) -> list[str]:
        items: list[str] = []
        if self.missing_database():
            items.append(tr("BLAST 資料庫"))
        if self.samples_row.path_field and not self.samples_row.path_field.path():
            items.append(tr("樣本資料夾"))
        if self.outputs_row.path_field and not self.outputs_row.path_field.path():
            items.append(tr("輸出資料夾"))
        return items

    def missing_fields(self) -> list[str]:
        """蝦虎選句用: 還沒填好 (空白或有錯) 的欄位代號 (fish_lines.FIELD_*)"""
        done = self.field_done()
        return [key for key in fish_lines.FORM_FIELDS if not done[key]]

    def block_reasons(self) -> list[str]:
        reasons = [self._samples_reason, self._outputs_reason, self._database_reason]
        problem = self.settings_problem()
        if problem is not None:
            reasons.append(problem[1])
        return [r for r in reasons if r]

    def is_ready(self) -> bool:
        return (
            not self._running
            and self._other_title is None
            and not TaskRunner.any_running()
            and not self.missing_items()
            and not self.block_reasons()
            and not self._preflight_fields
            and self._samples_count is not None
        )

    def _output_name(self) -> str:
        field_ = self.outputs_row.path_field
        path = field_.path() if field_ else ""
        return Path(path).name or path

    def _refresh_action(self) -> None:
        """依目前狀態決定動作列 (執行中時由 _update_running 管理, 這裡不碰)"""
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
            bar.set_state(BarMode.BLOCKED, [("muted", text)])
        elif finalizing:
            bar.set_state(BarMode.BLOCKED, [("muted", tr("上一個分析停止中"))])
        elif (missing := self.missing_items()) or self.block_reasons():
            bar.set_state(BarMode.BLOCKED, self._blocked_parts(missing))
        elif self._samples_count is None:
            text = tr("還缺：{items}", items=tr("樣本資料夾"))
            bar.set_state(BarMode.BLOCKED, [("muted", text)])
        elif self._sticky is not None:
            s = self._sticky
            bar.set_state(s.mode, s.parts, s.icon_name, s.icon_color)
        else:
            parts = [
                ("strong", tr("可以開始")),
                (
                    "muted",
                    tr(
                        "{count} 個樣本 {arrow} {name}",
                        count=self._samples_count,
                        arrow=ARROW,
                        name=self._output_name(),
                    ),
                ),
            ]
            bar.set_state(BarMode.READY, parts, "check", tokens.SUCCESS)

    def field_errors(self) -> dict[str, str]:
        """有錯的欄位 → 錯誤原因 (欄位本身的檢查, 加上開始前檢查指到的欄位)"""
        reasons = {
            "database": self._database_reason,
            "samples": self._samples_reason,
            "outputs": self._outputs_reason,
        }
        found = {key: reason for key, reason in reasons.items() if reason}
        for key in self._preflight_fields:
            found.setdefault(key, self.rows()[key].feedback.text)
        return found

    def _say_errors(self) -> set[str]:
        """蝦虎選句用的有錯欄位; 分析設定的錯誤 (樣本資訊表) 不屬於三個表單欄位, 但一樣是「有欄位標紅」,
        用 FIELD_SAMPLES 代表 (fish_lines 的句子只看「有沒有錯」, 不分哪一格)"""
        errors = set(self.field_errors())
        if self.settings_problem() is not None:
            errors.add(fish_lines.FIELD_SAMPLES)
        return errors

    def _blocked_parts(self, missing: list[str]) -> list[tuple[str, str]]:
        """還不能開始時的動作列文字: 缺什麼與哪格有問題寫在同一句 (只有錯誤時直接寫原因)"""
        errors = self.field_errors()
        problem = self.settings_problem()
        if not missing and not errors and problem is not None:
            return [("error", problem[1])]
        if not missing:
            return [("error", next(iter(errors.values())))]
        names = {
            "database": tr("BLAST 資料庫"),
            "samples": tr("樣本資料夾"),
            "outputs": tr("輸出資料夾"),
        }
        text = tr("還缺：{items}", items=join_items(missing))
        shown = [names[key] for key in names if key in errors]
        if problem is not None:
            shown.append(problem[0])
        if not shown:
            return [("muted", text)]
        return [("muted", f"{text} ·"), ("error", tr("{items}有問題", items=join_items(shown)))]

    def hold_notice(self, text: str, warning: bool = False) -> None:
        """動作列保留一句說明 (可以開始時顯示), 使用者動任何欄位後清掉; 不改變是否能開始"""
        icon = ("warn", tokens.WARNING) if warning else ("check", tokens.SUCCESS)
        self._sticky = _Sticky(BarMode.READY, [("muted", text)], *icon)
        self._after_eval()

    def _clear_notices(self) -> None:
        """使用者動了任何欄位: 清掉保留的訊息與開始前檢查留下的欄位錯誤"""
        self._sticky = None
        fields, self._preflight_fields = self._preflight_fields, set()
        for name in fields:
            if name == "database":
                self.eval_database()
            elif name == "samples":
                self._eval_samples()
            elif name == "outputs":
                self._eval_outputs()

    # --- 外殼介面: 側邊欄與標頭 ---

    def mode_title(self) -> str:
        raise NotImplementedError

    def tabs(self) -> list[TabSpec]:
        count = self.results.sample_count()
        enabled = self.results.has_content() and not self._running
        return [
            TabSpec(TAB_ANALYSIS, tr("分析")),
            TabSpec(TAB_RESULTS, tr("結果"), count, enabled),
        ]

    def current_tab(self) -> str:
        return self._tab

    def set_current_tab(self, key: str) -> None:
        if key == TAB_RESULTS and not (self.results.has_content() and not self._running):
            return
        if key not in (TAB_ANALYSIS, TAB_RESULTS):
            return
        self._tab = key
        self._sync_views()
        self.tabs_changed.emit()
        self._publish()

    def header_fact(self) -> str:
        if self._tab == TAB_RESULTS:
            return self.results.header_fact()
        if self._running and self._info is not None:
            return tr("已執行 {time}", time=format_elapsed(self._now() - self._info.started))
        return self.summary_text()

    def content_width(self) -> int:
        return SIZE["col_wide" if self._tab == TAB_RESULTS else "col_form"]

    def bottom_bar(self) -> QWidget:
        return self._bar

    def set_compact(self, compact: bool) -> None:
        self._compact = compact
        gap = SIZE["block_gap_compact" if compact else "block_gap"]
        for item in self._gaps:
            item.changeSize(0, gap, QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Fixed)
        for layout_widget in (self.form_view, self.run_view):
            layout = layout_widget.layout()
            if layout is not None:
                layout.setContentsMargins(0, gap, 0, gap)
                layout.invalidate()
        for row in self.input_rows():
            row.set_compact(compact)
        self.params_row.set_compact(compact)
        self.ref_row.set_compact(compact)
        for extra in self.extra_rows:
            extra.set_compact(compact)
        self.run_summary.set_compact(compact)
        self.results.set_compact(compact)
        self.updateGeometry()

    def show_toast(self, text: str) -> None:
        if self._tab == TAB_RESULTS:
            self.results.show_toast(text)
        else:
            self.action.show_toast(text)

    def _sync_views(self) -> None:
        results = self._tab == TAB_RESULTS
        self.form_view.setVisible(not results and not self._running)
        self.run_view.setVisible(not results and self._running)
        self.results.setVisible(results)
        self._bar.show_results(results)

    # --- 蝦虎 ---

    def say(self, avoid: str | None = None) -> Say:
        said = self._pick_page_say(avoid)
        self._held_say = said
        return said

    def _pick_page_say(self, avoid: str | None) -> Say:
        if self._tab == TAB_RESULTS:
            said = self.results.say()
            if said is not None:
                return said
            if self._flow_failed:
                return fish_lines.pick_flow_error(held=self._held_say)
        return self._compute_say(avoid)

    def on_companion_clicked(self) -> None:
        """側邊欄的蝦虎被點: 沒有分析在跑時換成同一時刻的另一句 (執行中泡泡在說明目前的步驟, 不換)"""
        if self._running or self._last_say is None:
            return
        if self._tab == TAB_RESULTS and self.results.say() is not None:
            self.results.reroll_say()
            return
        said = self.say(avoid=self._last_say.line_id)
        if said != self._last_say:
            self._last_say = said
            self.say_changed.emit()

    def _compute_say(self, avoid: str | None = None) -> Say:
        info = self._info
        if self._running and info is not None:
            now = self._now()
            letter = self._steps[min(info.step, len(self._steps) - 1)].letter
            cancelling_for = (
                now - info.cancel_requested_at if info.cancel_requested_at is not None else None
            )
            if cancelling_for is None:
                override = self.say_context()
                if override is not None:
                    return override
            return fish_lines.pick_running(
                self.mode_key,
                letter,
                now - info.started,
                now - info.step_started,
                now - info.last_progress,
                cancelling_for,
                samples=info.count,
                held=self._held_say,
            )
        if self._sticky is not None and self._sticky.cancelled_at is not None:
            return fish_lines.pick_cancelled(held=self._held_say, avoid=avoid)
        return fish_lines.pick_form(
            self.mode_key,
            self.missing_fields(),
            errors=self._say_errors(),
            samples=self._samples_count,
            held=self._held_say,
            avoid=avoid,
        )

    def _publish(self) -> None:
        """蝦虎的句子或標頭的事實變了就發訊號 (每秒計時器與每次欄位變動都會呼叫)"""
        said = self.say()
        if said != self._last_say:
            self._last_say = said
            self.say_changed.emit()
        fact = self.header_fact()
        if fact != self._last_fact:
            self._last_fact = fact
            self.header_changed.emit()

    # --- 外殼介面: 執行 ---

    def is_running(self) -> bool:
        return self._running

    def request_stop(self) -> None:
        if self._running:
            self.cancel_analysis()

    def on_other_mode_running(self, mode_title: str | None) -> None:
        self._other_title = mode_title
        self._refresh_action()

    def on_ref_changed(self) -> None:
        self.ref_row.set_status(self.shell.ref_status(), self.shell.supplement_count())

    # --- 開始 / 取消 / 結束 ---

    def _start_if_ready(self) -> None:
        if self.is_ready() and self.isVisible() and self._tab == TAB_ANALYSIS:
            self.start_analysis()

    def _open_results_if_shown(self) -> None:
        """Ctrl+O: 在「結果」分頁開啟結果資料夾 (其他分頁不作用)"""
        if self.isVisible() and self._tab == TAB_RESULTS and self.results.has_content():
            self.results.open_result_folder()

    def start_analysis(self) -> None:
        """按下開始: 在主執行緒做開始前檢查, 通過才進背景執行"""
        if self._running or not self.is_ready():
            return
        self._clear_notices()
        # prepare_run 會清掉輸出資料夾裡上一輪的檔案: 先清空並停用結果分頁, 不留過期的結果
        self.results.clear()
        self._flow_failed = False
        self._tab = TAB_ANALYSIS
        self._sync_views()
        self.tabs_changed.emit()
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
        if row is not None:
            lines = [line.strip() for line in error.message.splitlines() if line.strip()]
            first = (lines[0] if lines else error.title).rstrip(TRAILING_COLONS)
            rest = tuple((line,) for line in lines[1:])
            row.set_feedback(Feedback(FeedbackKind.ERROR, first, rest, toggle_text=tr("詳細")))
            self._preflight_fields.add(error.field)
        reason = tr("無法開始：{reason}", reason=error.title)
        # 欄位錯誤要使用者改了欄位才會消失, 這時按鈕必須停用; 工具與其他錯誤可能是暫時的, 讓使用者重試
        mode = BarMode.BLOCKED if row is not None else BarMode.READY
        self._sticky = _Sticky(mode, [("error", reason)])
        self._after_eval()

    def _begin(self, run: object) -> None:
        count = self.run_sample_count(run)
        now = self._now()
        self._run = run
        self._info = _RunInfo(
            count=count,
            steps_total=len(self._steps),
            started=now,
            step_started=now,
            last_progress=now,
        )
        self._running = True
        self._poll.stop()
        items, short = self.run_summary_items()
        self.run_summary.set_items(items, short)
        self.on_running_ui(True)
        self._update_running()
        self._sync_views()
        self._clock.start()
        runner = TaskRunner()  # 不給 parent: 視窗關閉後背景執行緒仍可能送訊號
        self._runner = runner
        runner.step_position.connect(self._on_step_position)
        runner.progress.connect(self._on_progress)
        runner.done.connect(self._on_done)
        runner.failed.connect(self._on_failed)
        runner.cancelled.connect(self._on_cancelled)
        self.running_changed.emit(True)
        self.progress_changed.emit(None)
        self.tabs_changed.emit()
        self._publish()
        runner.start(self.run_work(run))  # type: ignore[arg-type]

    def cancel_analysis(self) -> None:
        """按下取消: 步驟之間生效; 按鈕變「取消中…」"""
        if not self._running or self._runner is None or self._info is None:
            return
        if self._info.cancel_requested_at is not None:
            return
        self._info.cancel_requested_at = self._now()
        self._runner.cancel()
        self._update_running()
        self._publish()

    def _step_title(self, index: int) -> str:
        step = self._steps[min(max(index, 0), len(self._steps) - 1)]
        return tr("{letter} · {name}", letter=step.letter, name=step.title)

    def _update_running(self) -> None:
        """分析中: 依 _info 更新進度面板與動作列"""
        info = self._info
        if info is None:
            return
        cancelling = info.cancel_requested_at is not None
        meta = (
            tr("取消中，等這一步跑完")
            if cancelling
            else tr("第 {step}/{total} 步", step=info.step + 1, total=info.steps_total)
        )
        self.progress.set_state(
            self._step_title(info.step),
            meta,
            info.step,
            MilestoneState.CANCEL if cancelling else MilestoneState.RUN,
            info.sample if self.per_sample else None,
        )
        if cancelling:
            parts = [("strong", tr("取消中")), ("muted", tr("這一步做完就停"))]
            self.action.set_state(BarMode.CANCELLING, parts)
        else:
            if info.sample is not None and self.per_sample:
                where = tr("樣本 {k}/{n}", k=info.sample[0], n=info.sample[1])
            else:
                where = tr("第 {step}/{total} 步", step=info.step + 1, total=info.steps_total)
            self.action.set_state(BarMode.RUNNING, [("muted", tr("分析中 · {where}", where=where))])

    def _on_step_position(self, position: object) -> None:
        info = self._info
        if not self._running or info is None or not isinstance(position, tuple):
            return
        step, done, total = position
        if step - 1 != info.step:
            info.step = step - 1
            info.step_started = self._now()
        info.sample = (done + 1, total)

    def _on_progress(self, text: str, fraction: object) -> None:
        info = self._info
        if not self._running or info is None:
            return
        now = self._now()
        info.last_progress = now
        info.text = text
        if isinstance(fraction, int | float):
            info.fraction = float(fraction)
            step = step_index_for(info.fraction, info.steps_total)
            if info.sample is None and step != info.step:
                info.step, info.step_started = step, now
            elif info.sample is not None and not self.per_sample:
                info.sample = None
        self._update_running()
        self.progress_changed.emit(info.fraction)
        self._publish()

    def _tick(self) -> None:
        if self._running:
            self._publish()

    def _end_run(self) -> float:
        """收尾: 停計時器、回到表單; 回傳經過的秒數"""
        elapsed = self._now() - self._info.started if self._info is not None else 0.0
        self._running = False
        self._runner = None
        self._run = None
        self._clock.stop()
        self.on_running_ui(False)
        self.progress.set_state("", "", 0, MilestoneState.IDLE, None)
        return elapsed

    def _finish(self, notify: bool) -> None:
        self._info = None
        self._sync_views()
        self.running_changed.emit(False)
        self.tabs_changed.emit()
        self.finished.emit(notify)
        self._refresh_action()
        self._publish()

    def _on_done(self, report: object) -> None:
        elapsed = self._end_run()
        try:
            self.deliver_report(report, elapsed)
        except Exception as error:
            # 結果頁出錯不能讓動作列卡在執行中
            logger.exception(tr("顯示分析結果時發生錯誤"))
            self._flow_failed = True
            self.results.show_error(describe_error(error), self._stopped_at(), elapsed)
        self._tab = TAB_RESULTS
        self._finish(True)

    def _stopped_at(self) -> str | None:
        return self._step_title(self._info.step) if self._info is not None else None

    def _on_failed(self, error: object) -> None:
        stopped_at = self._stopped_at()
        elapsed = self._end_run()
        message = describe_error(error) if isinstance(error, BaseException) else str(error)
        self._flow_failed = True
        self.results.show_error(message, stopped_at, elapsed)
        self._tab = TAB_RESULTS
        self._finish(True)

    def _on_cancelled(self) -> None:
        stopped_at = self._step_title(self._info.step) if self._info is not None else ""
        elapsed = self._end_run()
        where = tr(
            "停在 {step} · {elapsed}",
            step=stopped_at,
            elapsed=tr("已執行 {time}", time=format_elapsed(elapsed)),
        )
        self._sticky = _Sticky(
            BarMode.CANCELLED,
            [("strong", tr("已取消")), ("muted", where)],
            "info",
            tokens.TEXT_FAINT,
            cancelled_at=stopped_at,
        )
        self._tab = TAB_ANALYSIS
        self._finish(False)

    # --- Tab 順序 ---

    def extra_tab_widgets(self) -> list[QWidget]:
        return []

    def finish_init(self) -> None:
        """子類別建構的最後一步: 設定 Tab 順序與初始畫面"""
        self.setup_tab_order()
        self.eval_database()
        self._eval_samples()
        self._eval_outputs()
        self.on_ref_changed()
        self._sync_views()
        self._after_eval()

    def setup_tab_order(self) -> None:
        chain: list[QWidget] = []
        for row in self.input_rows():
            chain += row.focus_chain()
        chain.append(self.params_row)
        chain += [self.ref_row.supplement_button, self.ref_row.replace_button]
        for extra in self.extra_rows:
            chain += extra.focus_chain()
        chain += self.action.focus_chain()
        chain_tab_order(chain)
        self.tab_chain = chain


__all__ = [
    "ActionBar",
    "AnalysisPage",
    "BarMode",
    "Dropdown",
    "Feedback",
    "FeedbackKind",
    "ParamRow",
    "ProgressPanel",
    "RefRow",
    "RunSummary",
    "SampleInfoRow",
    "SampleScan",
    "SectionHeader",
    "StatusLine",
    "StatusRow",
    "StepInfo",
    "StepRow",
    "format_elapsed",
    "section_label",
    "step_index_for",
]
