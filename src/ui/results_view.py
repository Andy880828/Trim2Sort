"""結果分頁: 分析結束後逐樣本列出結果

Results tab: lists the per-sample outcome after an analysis (NGS and Sanger).

結構: 一列一個 SampleOutcome (Sanger 沒有結果的樣本也轉成 EMPTY 的 SampleOutcome),
ResultsModel 提供資料, ResultsSortProxy 負責排序, StatusBadgeDelegate / RowButtonDelegate 負責繪製,
ResultsView 組版並處理動作。None 代表「沒有算」, 顯示 NOT_COUNTED, 絕不顯示成 0。
開檔集中在 open_path(), 測試可替換。
"""

from dataclasses import dataclass
import logging
import os
from pathlib import Path

import natsort
from PySide6.QtCore import (
    QAbstractTableModel,
    QEvent,
    QModelIndex,
    QObject,
    QPersistentModelIndex,
    QRect,
    QSize,
    QSortFilterProxyModel,
    Qt,
    QTimer,
    Signal,
)
from PySide6.QtGui import QColor, QFontMetrics, QMouseEvent, QPainter, QResizeEvent
from PySide6.QtWidgets import (
    QAbstractItemView,
    QAbstractScrollArea,
    QApplication,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSizePolicy,
    QStackedWidget,
    QStyle,
    QStyledItemDelegate,
    QStyleOptionViewItem,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from src.ngs import AnalysisReport, SampleOutcome, SampleStatus
from src.sanger import SangerReport
from src.ui import icons, theme, tokens
from src.ui.widgets import (
    Banner,
    label,
    secondary_button,
    set_prop,
    text_button,
)
from src.utils.i18n import N_, tr
from src.utils.tools import append_version

logger = logging.getLogger(__name__)

NOT_COUNTED = "—"  # 「沒有算」的數值 (不是 0)
SEP = " · "  # 計數之間的分隔

# 狀態 → 排序順位與顏色 (唯一決定點): 失敗 → 沒有結果 → 完成
STATUS_RANK = {SampleStatus.FAILED: 0, SampleStatus.EMPTY: 1, SampleStatus.OK: 2}
STATUS_COLOR = {
    SampleStatus.OK: tokens.SUCCESS,
    SampleStatus.EMPTY: tokens.WARNING,
    SampleStatus.FAILED: tokens.ERROR,
}

# 自訂資料角色: 列尾按鈕要做的事 ("open" / "log" / None)
ACTION_ROLE = Qt.ItemDataRole.UserRole + 1
STATUS_ROLE = Qt.ItemDataRole.UserRole + 2

_natural_key = natsort.natsort_keygen()


# --- 欄位 ---


@dataclass(frozen=True)
class Column:
    """表格的一欄: key 是唯一識別, title 是尚未翻譯的欄名"""

    key: str
    title: str
    numeric: bool = False


COL_STATUS = Column("status", N_("狀態"))
COL_SAMPLE = Column("sample", N_("樣本"))
COL_OTUS = Column("otus", N_("OTU"), numeric=True)
COL_SPECIES = Column("species", N_("物種"), numeric=True)
COL_READS = Column("reads", N_("讀數"), numeric=True)
COL_REASON = Column("reason", N_("原因"))
COL_ACTION = Column("action", "")

NGS_COLUMNS = (COL_STATUS, COL_SAMPLE, COL_OTUS, COL_SPECIES, COL_READS, COL_REASON, COL_ACTION)
SANGER_COLUMNS = (COL_STATUS, COL_SAMPLE, COL_REASON)
# 這三欄在每個樣本都是 None 時整欄隱藏 (資料還沒接上時不顯示 0)
COUNT_COLUMNS = (COL_OTUS, COL_SPECIES, COL_READS)


def count_of(outcome: SampleOutcome, column: Column) -> int | None:
    """OTU / 物種 / 讀數欄的值"""
    return getattr(outcome, column.key)


def action_of(outcome: SampleOutcome) -> str | None:
    """這一列的按鈕: 失敗 → log; 有結果檔 → 開啟; 其餘沒有按鈕"""
    if outcome.status is SampleStatus.FAILED:
        return "log"
    if outcome.status is SampleStatus.OK and outcome.result_file is not None:
        return "open"
    return None


class ResultsModel(QAbstractTableModel):
    """逐樣本資料 (一列一個 SampleOutcome); 不寫平行陣列"""

    def __init__(
        self,
        outcomes: tuple[SampleOutcome, ...],
        columns: tuple[Column, ...],
        parent: QObject | None = None,
    ) -> None:
        super().__init__(parent)
        self._outcomes = outcomes
        self._columns = columns

    @property
    def columns(self) -> tuple[Column, ...]:
        return self._columns

    def column_index(self, column: Column) -> int:
        return self._columns.index(column)

    def outcome(self, row: int) -> SampleOutcome:
        return self._outcomes[row]

    def rowCount(self, parent: QModelIndex | QPersistentModelIndex = QModelIndex()) -> int:
        return 0 if parent.isValid() else len(self._outcomes)

    def columnCount(self, parent: QModelIndex | QPersistentModelIndex = QModelIndex()) -> int:
        return 0 if parent.isValid() else len(self._columns)

    def headerData(
        self,
        section: int,
        orientation: Qt.Orientation,
        role: int = Qt.ItemDataRole.DisplayRole,
    ) -> object:
        if orientation != Qt.Orientation.Horizontal:
            return None
        column = self._columns[section]
        if role == Qt.ItemDataRole.DisplayRole:
            return tr(column.title) if column.title else ""
        if role == Qt.ItemDataRole.TextAlignmentRole and column.numeric:
            return int(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        return None

    def data(
        self, index: QModelIndex | QPersistentModelIndex, role: int = Qt.ItemDataRole.DisplayRole
    ) -> object:
        if not index.isValid():
            return None
        outcome = self._outcomes[index.row()]
        column = self._columns[index.column()]
        if role == STATUS_ROLE:
            return outcome.status.value  # 經 QVariant 會變成純字串, 取用時再轉回 SampleStatus
        if role == ACTION_ROLE:
            return action_of(outcome) if column is COL_ACTION else None
        if role == Qt.ItemDataRole.DisplayRole:
            return self._display(outcome, column)
        if role == Qt.ItemDataRole.TextAlignmentRole:
            horizontal = (
                Qt.AlignmentFlag.AlignRight if column.numeric else Qt.AlignmentFlag.AlignLeft
            )
            return int(horizontal | Qt.AlignmentFlag.AlignVCenter)
        if role == Qt.ItemDataRole.ToolTipRole:
            if column is COL_REASON and outcome.detail:
                return outcome.detail
            if column is COL_ACTION and action_of(outcome) == "open" and outcome.result_file:
                return tr("開啟 {file}", file=outcome.result_file.name)
        return None

    @staticmethod
    def _display(outcome: SampleOutcome, column: Column) -> str:
        if column is COL_STATUS:
            return tr(outcome.status.value)
        if column is COL_SAMPLE:
            return outcome.sample
        if column is COL_REASON:
            return outcome.detail
        if column.numeric:
            value = count_of(outcome, column)
            return NOT_COUNTED if value is None else f"{value:,}"
        return ""

    def sort_key(self, row: int, column: Column) -> tuple:
        """排序鍵: 主鍵依欄位, 相同時依 (狀態順位, 樣本自然排序)"""
        outcome = self._outcomes[row]
        tie = (STATUS_RANK[outcome.status], _natural_key(outcome.sample))
        if column is COL_STATUS:
            primary: object = STATUS_RANK[outcome.status]
        elif column is COL_SAMPLE:
            primary = _natural_key(outcome.sample)
        elif column is COL_REASON:
            primary = outcome.detail.casefold()
        elif column.numeric:
            value = count_of(outcome, column)
            primary = -1 if value is None else value  # 沒有算的排在最小端 (顯示仍是 —)
        else:
            primary = 0
        return (primary, tie)


class ResultsSortProxy(QSortFilterProxyModel):
    """依 ResultsModel.sort_key 排序 (數字欄以數值比、樣本名自然排序)"""

    def lessThan(
        self, left: QModelIndex | QPersistentModelIndex, right: QModelIndex | QPersistentModelIndex
    ) -> bool:
        model = self.sourceModel()
        if not isinstance(model, ResultsModel):
            return False
        column = model.columns[left.column()]
        return model.sort_key(left.row(), column) < model.sort_key(right.row(), column)


# --- 委派 ---


class StatusBadgeDelegate(QStyledItemDelegate):
    """狀態欄: 圓點 + 文字 (顏色之外還有文字, 不只靠顏色)"""

    def paint(
        self,
        painter: QPainter,
        option: QStyleOptionViewItem,
        index: QModelIndex | QPersistentModelIndex,
    ) -> None:
        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        text = opt.text
        opt.text = ""
        style = opt.widget.style() if opt.widget else QApplication.style()
        style.drawControl(QStyle.ControlElement.CE_ItemViewItem, opt, painter, opt.widget)

        raw = index.data(STATUS_ROLE)
        if not isinstance(raw, str):
            return
        status = SampleStatus(raw)
        color = QColor(STATUS_COLOR[status])
        pad = tokens.SPACE["sm"]
        dot = tokens.SIZE["dot"]
        rect = opt.rect.adjusted(0, 0, 0, -tokens.SIZE["border"])  # 扣掉列底框線, 與文字置中對齊
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(color)
        painter.drawEllipse(
            QRect(rect.left() + pad, rect.center().y() - dot // 2 + 1, dot, dot),
        )
        painter.setPen(color)
        painter.setFont(theme.font("body"))
        text_rect = rect.adjusted(pad + dot + tokens.SPACE["sm"], 0, -pad, 0)
        painter.drawText(
            text_rect, int(Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft), text
        )
        painter.restore()

    def sizeHint(
        self, option: QStyleOptionViewItem, index: QModelIndex | QPersistentModelIndex
    ) -> QSize:
        hint = super().sizeHint(option, index)
        hint.setWidth(hint.width() + tokens.SIZE["dot"] + tokens.SPACE["sm"])
        return hint


class RowButtonDelegate(QStyledItemDelegate):
    """列尾按鈕 (開啟 / log): 自繪成次要按鈕的樣子; 點擊時發 clicked(proxy index)"""

    clicked = Signal(QModelIndex)

    def __init__(self, parent: QObject | None = None) -> None:
        super().__init__(parent)
        self._hover: QPersistentModelIndex | None = None
        self._pressed: QPersistentModelIndex | None = None

    @staticmethod
    def button_text(action: str) -> str:
        return tr("開啟") if action == "open" else tr("log")

    def _button_rect(self, cell: QRect, text: str) -> QRect:
        width = max(
            tokens.SIZE["row_button_min_w"],
            QFontMetrics(theme.font("button")).horizontalAdvance(text) + 2 * tokens.SPACE["md"],
        )
        height = tokens.SIZE["row_button_h"]
        return QRect(
            cell.right() - tokens.SPACE["sm"] - width + 1,
            cell.top() + (cell.height() - tokens.SIZE["border"] - height) // 2,
            width,
            height,
        )

    def paint(
        self,
        painter: QPainter,
        option: QStyleOptionViewItem,
        index: QModelIndex | QPersistentModelIndex,
    ) -> None:
        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        style = opt.widget.style() if opt.widget else QApplication.style()
        style.drawControl(QStyle.ControlElement.CE_ItemViewItem, opt, painter, opt.widget)
        action = index.data(ACTION_ROLE)
        if not action:
            return
        text = self.button_text(action)
        rect = self._button_rect(opt.rect, text)
        if self._pressed is not None and self._pressed == index:
            fill = tokens.SURFACE_PRESS
        elif self._hover is not None and self._hover == index:
            fill = tokens.SURFACE_HOVER
        else:
            fill = tokens.SURFACE
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setBrush(QColor(fill))
        painter.setPen(QColor(tokens.BORDER_INPUT))
        # 框線畫在像素中央, 往內縮半格才不會被裁掉
        painter.drawRoundedRect(
            rect.adjusted(0, 0, -tokens.SIZE["border"], -tokens.SIZE["border"]),
            tokens.RADIUS["step"],
            tokens.RADIUS["step"],
        )
        painter.setPen(QColor(tokens.INK))
        painter.setFont(theme.font("button"))
        painter.drawText(rect, int(Qt.AlignmentFlag.AlignCenter), text)
        painter.restore()

    def sizeHint(
        self, option: QStyleOptionViewItem, index: QModelIndex | QPersistentModelIndex
    ) -> QSize:
        hint = super().sizeHint(option, index)
        text = max(
            (self.button_text(a) for a in ("open", "log")),
            key=lambda t: QFontMetrics(theme.font("button")).horizontalAdvance(t),
        )
        hint.setWidth(self._button_rect(QRect(0, 0, 0, 0), text).width() + 2 * tokens.SPACE["sm"])
        return hint

    def clear_hover(self) -> None:
        self._hover = None

    def editorEvent(
        self,
        event: QEvent,
        model: object,
        option: QStyleOptionViewItem,
        index: QModelIndex | QPersistentModelIndex,
    ) -> bool:
        action = index.data(ACTION_ROLE)
        if not action or not isinstance(event, QMouseEvent):
            self._set_hover(None, option)
            return False
        rect = self._button_rect(option.rect, self.button_text(action))
        inside = rect.contains(event.position().toPoint())
        kind = event.type()
        if kind == QEvent.Type.MouseMove:
            self._set_hover(QPersistentModelIndex(index) if inside else None, option)
        elif kind == QEvent.Type.MouseButtonPress and inside:
            self._pressed = QPersistentModelIndex(index)
            self._repaint(option)
            return True
        elif kind == QEvent.Type.MouseButtonRelease:
            fired = inside and self._pressed is not None and self._pressed == index
            self._pressed = None
            self._repaint(option)
            if fired:
                if isinstance(index, QModelIndex):
                    self.clicked.emit(index)
                return True
        return False

    def _set_hover(self, index: QPersistentModelIndex | None, option: QStyleOptionViewItem) -> None:
        if index != self._hover:
            self._hover = index
            self._repaint(option)
            viewport = self._viewport(option)
            if viewport is not None:
                if index is None:
                    viewport.unsetCursor()
                else:
                    viewport.setCursor(Qt.CursorShape.PointingHandCursor)

    @staticmethod
    def _viewport(option: QStyleOptionViewItem) -> QWidget | None:
        widget = option.widget
        return widget.viewport() if isinstance(widget, QAbstractScrollArea) else None

    def _repaint(self, option: QStyleOptionViewItem) -> None:
        viewport = self._viewport(option)
        if viewport is not None:
            viewport.update()


class ResultsTable(QTableView):
    """結果表: 滑鼠移出時清掉列尾按鈕的 hover"""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.row_buttons = RowButtonDelegate(self)

    def leaveEvent(self, event: QEvent) -> None:
        self.row_buttons.clear_hover()
        self.viewport().unsetCursor()
        self.viewport().update()
        super().leaveEvent(event)


class ElidedLabel(QLabel):
    """寬度不夠時中間以 … 省略的單行標籤 (完整文字放 tooltip)"""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._full = ""
        self.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)

    def set_full_text(self, text: str) -> None:
        self._full = text
        self.setToolTip(text)
        self._elide()

    def full_text(self) -> str:
        return self._full

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self._elide()

    def _elide(self) -> None:
        metrics = QFontMetrics(self.font())
        self.setText(metrics.elidedText(self._full, Qt.TextElideMode.ElideMiddle, self.width()))


# --- 開檔 (集中在這裡, 測試可替換) ---


def open_path(path: Path) -> None:
    """用系統預設程式開啟檔案或資料夾

    Raises:
        OSError: 路徑不存在或系統無法開啟 / Path missing or the OS cannot open it.
    """
    if not path.exists():
        raise FileNotFoundError(tr("檔案或資料夾不存在"))
    os.startfile(path)  # type: ignore[attr-defined]


def show_open_error(parent: QWidget, path: Path, error: BaseException) -> None:
    """開檔失敗的錯誤框 (測試可替換)"""
    QMessageBox.critical(
        parent,
        tr("無法開啟檔案"),
        append_version(tr("無法開啟:\n{path}\n\n{error}", path=path, error=error)),
    )


# --- 結果分頁 ---

PAGE_EMPTY, PAGE_REPORT, PAGE_ERROR = range(3)
COPIED_FEEDBACK_MS = 2000  # 「複製路徑」按下後顯示「已複製」的時間


class ResultsView(QWidget):
    """結果分頁: 標題計數、警告與提醒、逐樣本表格、底部路徑; 或流程錯誤狀態

    訊號:
        open_log_requested: 使用者按「開啟 log」(含失敗列的 log 按鈕與底部說明)。
        report_problem_requested: 使用者在錯誤狀態按「回報問題」。
    """

    open_log_requested = Signal()
    report_problem_requested = Signal()

    def __init__(self, kind: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        if kind not in ("ngs", "sanger"):
            raise ValueError(f"unsupported results kind: {kind!r}")
        self.kind = kind
        self._report: AnalysisReport | SangerReport | None = None
        self._error: str | None = None
        self._result_dir = Path()
        self._root = QVBoxLayout(self)
        self._root.setContentsMargins(0, 0, 0, 0)
        self._stack: QStackedWidget | None = None
        self._build()

    # --- 建立 ---

    def _build(self) -> None:
        """建立全部元件 (語言切換時整個重建, 見 retranslate)"""
        self._stack = QStackedWidget()
        self._root.addWidget(self._stack)
        self._stack.addWidget(QWidget())  # PAGE_EMPTY
        self._stack.addWidget(self._build_report_page())
        self._stack.addWidget(self._build_error_page())

    def _build_report_page(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        # 外距只在分析頁的結果分頁外框 (analysis.py), 這裡不再疊一層
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(tokens.SPACE["sm"])

        # 標題列
        header = QHBoxLayout()
        header.setSpacing(tokens.SPACE["md"])
        self.title_label = label("", "section")
        self.counts_label = label("", "muted")
        header.addWidget(self.title_label)
        header.addWidget(self.counts_label)
        header.addStretch(1)
        self.open_file_button: QPushButton | None = None
        if self.kind == "sanger":
            self.open_file_button = secondary_button(tr("開啟結果檔"), "file")
            self.open_file_button.clicked.connect(self._open_result_file)
            header.addWidget(self.open_file_button)
            self.open_folder_button = secondary_button(tr("開啟資料夾"), "folder")
        else:
            self.open_folder_button = secondary_button(tr("開啟結果資料夾"), "folder")
        self.open_folder_button.clicked.connect(self.open_result_folder)
        header.addWidget(self.open_folder_button)
        layout.addLayout(header)

        # 警告與提醒
        self.notices = QWidget()
        self.notices_layout = QVBoxLayout(self.notices)
        self.notices_layout.setContentsMargins(0, 0, 0, 0)
        self.notices_layout.setSpacing(tokens.SPACE["sm"])
        layout.addWidget(self.notices)

        # 表格或「全部有結果」
        self.body = QStackedWidget()
        self.table = self._build_table()
        self.body.addWidget(self.table)
        self.all_matched = self._build_all_matched()
        self.body.addWidget(self.all_matched)
        layout.addWidget(self.body, 1)

        # 底部
        footer = QHBoxLayout()
        footer.setSpacing(tokens.SPACE["sm"])
        self.path_label = ElidedLabel()
        set_prop(self.path_label, "role", "muted")
        self.copy_button = text_button(tr("複製路徑"), "copy")
        self.copy_button.clicked.connect(self._copy_path)
        footer.addWidget(self.path_label, 1)
        footer.addWidget(self.copy_button)
        layout.addLayout(footer)
        self.log_hint_button = text_button(tr("開啟 log 看失敗原因"), "log")
        self.log_hint_button.clicked.connect(self.open_log_requested)
        hint_row = QHBoxLayout()
        hint_row.addWidget(self.log_hint_button)
        hint_row.addStretch(1)
        layout.addLayout(hint_row)
        self._copy_timer = QTimer(self)
        self._copy_timer.setSingleShot(True)
        self._copy_timer.timeout.connect(self._reset_copy_text)
        return page

    def _build_table(self) -> ResultsTable:
        table = ResultsTable()
        table.setProperty("role", "results")
        table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        table.setShowGrid(False)
        table.setMouseTracking(True)
        table.setWordWrap(False)
        table.setTextElideMode(Qt.TextElideMode.ElideRight)
        table.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        table.verticalHeader().hide()
        table.verticalHeader().setDefaultSectionSize(tokens.SIZE["table_row_h"])
        table.horizontalHeader().setHighlightSections(False)
        table.horizontalHeader().setDefaultAlignment(
            Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter
        )
        table.horizontalHeader().setSortIndicatorShown(True)
        table.horizontalHeader().setSectionsClickable(True)
        table.activated.connect(self._activate)
        table.row_buttons.clicked.connect(self._activate)
        return table

    def _build_all_matched(self) -> QWidget:
        box = QWidget()
        column = QVBoxLayout(box)
        column.setContentsMargins(0, tokens.SPACE["lg"], 0, 0)
        row = QHBoxLayout()
        column.addLayout(row)
        column.addStretch(1)
        row.setSpacing(tokens.SPACE["sm"])
        icon_label = QLabel()
        icon_label.setPixmap(icons.pixmap("check", tokens.SUCCESS))
        icon_label.setFixedSize(tokens.SIZE["icon"], tokens.SIZE["icon"])
        row.addWidget(icon_label, 0, Qt.AlignmentFlag.AlignVCenter)
        row.addWidget(label(tr("每個樣本都有比對結果"), "ok"), 0, Qt.AlignmentFlag.AlignVCenter)
        row.addStretch(1)
        return box

    def _build_error_page(self) -> QWidget:
        page = QWidget()
        outer = QVBoxLayout(page)
        outer.setContentsMargins(0, 0, 0, 0)  # 同報表頁: 外距由外框決定
        outer.setSpacing(tokens.SPACE["md"])
        title_row = QHBoxLayout()
        title_row.setSpacing(tokens.SPACE["md"])
        icon_label = QLabel()
        icon_label.setPixmap(icons.pixmap("alert", tokens.ERROR, tokens.SIZE["error_icon"]))
        icon_label.setFixedSize(tokens.SIZE["error_icon"], tokens.SIZE["error_icon"])
        title_row.addWidget(icon_label, 0, Qt.AlignmentFlag.AlignVCenter)
        title_row.addWidget(label(tr("分析失敗"), "page_title"), 0, Qt.AlignmentFlag.AlignVCenter)
        title_row.addStretch(1)
        outer.addLayout(title_row)
        # 第一行 (通常就是原因) 用粗體放在上面, 完整原文 (含指令與堆疊) 在下方框內
        self.error_summary = label("", "section", wrap=True)
        self.error_summary.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.error_summary.setMaximumWidth(tokens.SIZE["field_max_w"])
        outer.addWidget(self.error_summary)
        self.error_text = QPlainTextEdit()
        self.error_text.setReadOnly(True)
        self.error_text.setMinimumHeight(tokens.SIZE["error_text_min_h"])
        self.error_text.setMaximumWidth(tokens.SIZE["field_max_w"])
        outer.addWidget(self.error_text, 1)
        buttons = QHBoxLayout()
        buttons.setSpacing(tokens.SPACE["sm"])
        self.error_log_button = secondary_button(tr("開啟 log"), "log")
        self.error_log_button.clicked.connect(self.open_log_requested)
        self.error_report_button = secondary_button(tr("回報問題"), "copy")
        self.error_report_button.clicked.connect(self.report_problem_requested)
        buttons.addWidget(self.error_log_button)
        buttons.addWidget(self.error_report_button)
        buttons.addStretch(1)
        outer.addLayout(buttons)
        return page

    # --- 公開介面 ---

    def show_ngs_report(self, report: AnalysisReport) -> None:
        """顯示 NGS 結果"""
        self._require_kind("ngs")
        self._report, self._error = report, None
        outcomes = report.outcomes
        counts = {s: sum(o.status is s for o in outcomes) for s in SampleStatus}
        self.title_label.setText(tr("{total} 個樣本", total=len(outcomes)))
        self.counts_label.setText(
            tr(
                "完成 {done} · 沒有結果 {empty} · 失敗 {failed}",
                done=counts[SampleStatus.OK],
                empty=counts[SampleStatus.EMPTY],
                failed=counts[SampleStatus.FAILED],
            )
        )
        has_result = counts[SampleStatus.OK] > 0
        self.open_folder_button.setEnabled(has_result)
        self.open_folder_button.setToolTip("" if has_result else tr("沒有產生任何結果"))
        self._set_notices(report.warnings, report.notes)
        self._set_table(outcomes, NGS_COLUMNS)
        self.body.setCurrentWidget(self.table)
        self._set_footer(report.result_dir, failed=counts[SampleStatus.FAILED] > 0)
        self._show_page(PAGE_REPORT)

    def show_sanger_report(self, report: SangerReport) -> None:
        """顯示 Sanger 結果"""
        self._require_kind("sanger")
        self._report, self._error = report, None
        self.title_label.setText(tr("{total} 個樣本", total=report.total))
        self.counts_label.setText(
            tr(
                "有比對結果 {matched} · 沒有結果 {unmatched}",
                matched=report.matched,
                unmatched=len(report.unmatched),
            )
        )
        self.open_folder_button.setEnabled(True)
        self.open_folder_button.setToolTip("")
        self._set_notices(report.warnings, report.notes)
        reason = tr("修剪後無序列, 或 BLAST 無比對結果")
        outcomes = tuple(
            SampleOutcome(name, SampleStatus.EMPTY, reason) for name in report.unmatched
        )
        self._set_table(outcomes, SANGER_COLUMNS)
        self.body.setCurrentWidget(self.table if outcomes else self.all_matched)
        self._set_footer(report.result_file.parent, failed=False)
        self._show_page(PAGE_REPORT)

    def show_error(self, message: str) -> None:
        """流程錯誤 (不是單一樣本失敗): 整頁換成錯誤狀態"""
        self._report, self._error = None, message
        self.error_text.setPlainText(message)
        self.error_summary.setText(
            next((ln.strip() for ln in message.splitlines() if ln.strip()), "")
        )
        self._show_page(PAGE_ERROR)

    def clear(self) -> None:
        """回到空白 (沒有任何結果)"""
        self._report, self._error = None, None
        self._set_notices((), ())
        self.table.setModel(None)
        self._show_page(PAGE_EMPTY)

    def retranslate(self) -> None:
        """語言切換後重建全部文字: 保留目前顯示的報告或錯誤"""
        report, error = self._report, self._error
        old = self._stack
        self._build()
        if old is not None:
            self._root.removeWidget(old)
            old.deleteLater()
        if isinstance(report, AnalysisReport):
            self.show_ngs_report(report)
        elif isinstance(report, SangerReport):
            self.show_sanger_report(report)
        elif error is not None:
            self.show_error(error)

    @property
    def results_model(self) -> ResultsModel:
        """目前表格的資料模型 (沒有報告時 AssertionError)"""
        proxy = self.table.model()
        assert isinstance(proxy, QSortFilterProxyModel), "no report is shown"
        model = proxy.sourceModel()
        assert isinstance(model, ResultsModel)
        return model

    # --- 內部 ---

    def _require_kind(self, expected: str) -> None:
        if self.kind != expected:
            raise ValueError(f"ResultsView({self.kind!r}) cannot show a {expected!r} report")

    def _show_page(self, page: int) -> None:
        if self._stack is not None:
            self._stack.setCurrentIndex(page)

    def _set_notices(self, warnings: tuple[str, ...], notes: tuple[str, ...]) -> None:
        """警告用橫幅 (底色與圖示), 提醒用灰字; 兩者一眼分得出來"""
        while self.notices_layout.count():
            item = self.notices_layout.takeAt(0)
            widget = item.widget() if item is not None else None
            if widget is not None:
                widget.setParent(None)
                widget.deleteLater()
        for warning in warnings:
            self.notices_layout.addWidget(Banner("warning", warning, dismissible=False))
        for note in notes:
            note_label = label(note, "small", wrap=True)
            note_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            self.notices_layout.addWidget(note_label)
        self.notices.setVisible(bool(warnings or notes))

    def _set_table(self, outcomes: tuple[SampleOutcome, ...], columns: tuple[Column, ...]) -> None:
        model = ResultsModel(outcomes, columns, self.table)
        proxy = ResultsSortProxy(self.table)
        proxy.setSourceModel(model)
        self.table.setModel(proxy)
        self.table.setItemDelegateForColumn(
            columns.index(COL_STATUS), StatusBadgeDelegate(self.table)
        )
        if COL_ACTION in columns:
            self.table.setItemDelegateForColumn(columns.index(COL_ACTION), self.table.row_buttons)
        header = self.table.horizontalHeader()
        for index, column in enumerate(columns):
            mode = (
                QHeaderView.ResizeMode.Stretch
                if column is COL_REASON
                else QHeaderView.ResizeMode.ResizeToContents
            )
            header.setSectionResizeMode(index, mode)
            hide = column in COUNT_COLUMNS and all(count_of(o, column) is None for o in outcomes)
            self.table.setColumnHidden(index, hide)
        self.table.setSortingEnabled(True)
        self.table.sortByColumn(columns.index(COL_STATUS), Qt.SortOrder.AscendingOrder)

    def _set_footer(self, folder: Path, failed: bool) -> None:
        self._result_dir = folder
        self.path_label.set_full_text(tr("結果位於: {path}", path=folder))
        self.log_hint_button.setVisible(failed)

    # --- 動作 ---

    def _activate(self, index: QModelIndex) -> None:
        """雙擊列、按 Enter 或按列尾按鈕: 失敗 → 開 log; 完成 → 開結果檔"""
        proxy = self.table.model()
        if not isinstance(proxy, QSortFilterProxyModel):
            return
        model = proxy.sourceModel()
        if not isinstance(model, ResultsModel):
            return
        outcome = model.outcome(proxy.mapToSource(index).row())
        action = action_of(outcome)
        if action == "log":
            self.open_log_requested.emit()
        elif action == "open" and outcome.result_file is not None:
            self._open(outcome.result_file)

    def can_open_folder(self) -> bool:
        """「開啟結果資料夾」現在能不能用 (沒有報告或沒有任何結果時不行)"""
        return self._report is not None and self.open_folder_button.isEnabled()

    def open_result_folder(self) -> None:
        """開啟結果資料夾 (按鈕與 Ctrl+O 共用)"""
        report = self._report
        if isinstance(report, AnalysisReport):
            self._open(report.result_dir)
        elif isinstance(report, SangerReport):
            self._open(report.result_file.parent)

    def _open_result_file(self) -> None:
        report = self._report
        if isinstance(report, SangerReport):
            self._open(report.zh_file or report.result_file)

    def _open(self, path: Path) -> None:
        try:
            open_path(path)
        except OSError as error:
            logger.error("cannot open %s: %s", path, error, exc_info=True)
            show_open_error(self, path, error)

    def _copy_path(self) -> None:
        clipboard = QApplication.clipboard()
        if clipboard is None:
            return
        clipboard.setText(str(self._result_dir))
        self.copy_button.setText(tr("已複製"))
        self._copy_timer.start(COPIED_FEEDBACK_MS)

    def _reset_copy_text(self) -> None:
        self.copy_button.setText(tr("複製路徑"))
