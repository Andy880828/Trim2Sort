"""結果分頁: 分析結束後逐樣本列出結果與每個樣本讀數最多的物種

Results tab: per-sample outcome table (NGS), the unmatched samples (Sanger), or a flow error.

結構: 純函式 (common_suffix、percent_text、layout_species) 決定「顯示什麼」, ResultsModel 提供資料與排序,
ResultsDelegate / ResultsHeader 自繪表格, ResultsView 組版並處理動作與底部列。
None 代表「沒有算」, 顯示 NOT_COUNTED, 絕不顯示成 0。開檔集中在 open_path(), 測試可替換。
結果頁只放中性事實: 沒有提醒或警示區塊, NO HIT 與物種欄不上色。
"""
# (欄名與介面句子用全形標點)

from collections.abc import Callable, Sequence
from dataclasses import dataclass
import logging
import math
from pathlib import Path
import re
from typing import NamedTuple

import natsort
from PySide6.QtCore import (
    QAbstractTableModel,
    QEvent,
    QModelIndex,
    QPersistentModelIndex,
    QPoint,
    QRect,
    QRectF,
    QSortFilterProxyModel,
    Qt,
    Signal,
)
from PySide6.QtGui import (
    QColor,
    QFontMetricsF,
    QHelpEvent,
    QKeyEvent,
    QMouseEvent,
    QPainter,
    QPainterPath,
    QPaintEvent,
    QPen,
    QResizeEvent,
    QShowEvent,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPlainTextEdit,
    QSizePolicy,
    QStackedWidget,
    QStyledItemDelegate,
    QStyleOptionViewItem,
    QTableView,
    QToolTip,
    QVBoxLayout,
    QWidget,
)

from src.ngs import AnalysisReport, SampleOutcome, SampleStatus, SpeciesShare
from src.sanger import SangerReport
from src.summary import NOT_COUNTED, percent_text  # 與彙整、報告共用同一個決定點
from src.ui import fish_lines, icons, paint, theme, tokens
from src.ui.fish_lines import Rng, Say
from src.ui.help_cards import RESULTS_FILE, RESULTS_TABLE
from src.ui.tokens import SPACE
from src.ui.widgets import (
    Button,
    ButtonKind,
    ElidedLabel,
    GroupCard,
    HelpButton,
    StatusLine,
    Toast,
    label,
    set_prop,
)
from src.utils.i18n import N_, get_language, tr
from src.utils.path_utils import open_with_default_app
from src.utils.tools import append_version

logger = logging.getLogger(__name__)

SUFFIX_SEP = "_"  # 共同後綴只在底線邊界切
SUFFIX_MIN_LEN = 6  # 共同後綴 (含底線) 至少這麼長才省略; 更短的 (例如只有 lane「_L1」) 不值得
ERROR_STOP_TITLE = N_("分析在 {step} 中斷")
# 流程錯誤的原文 → 一句白話 (只列認得的幾種; 認不得時不猜原因)
PLAIN_REASONS = (
    (
        re.compile(r"BLAST Database error|No alias or index file", re.IGNORECASE),
        N_("blastn 讀不到資料庫。"),
    ),
    (re.compile(r"WinError 2\b|FileNotFoundError"), N_("找不到要執行的工具。")),
    (re.compile(r"No space left|Errno 28|WinError 112"), N_("磁碟空間不足。")),
)
RES = tokens.RESULTS

# 狀態 → 排序順位 (唯一決定點): 失敗 → 沒有結果 → 完成
STATUS_RANK = {SampleStatus.FAILED: 0, SampleStatus.EMPTY: 1, SampleStatus.OK: 2}


class StatusStyle(NamedTuple):
    """狀態的圓點色與文字色 (圓點之外還有文字, 不只靠顏色)"""

    dot: str
    text: str


STATUS_STYLE = {
    SampleStatus.OK: StatusStyle(tokens.SUCCESS, tokens.TEXT_MUTED),
    SampleStatus.EMPTY: StatusStyle(tokens.WARNING, tokens.WARNING),
    SampleStatus.FAILED: StatusStyle(tokens.ERROR, tokens.ERROR),
}
# 原因文字色: 失敗 error, 沒有結果 muted
REASON_COLOR = {
    SampleStatus.OK: tokens.TEXT_MUTED,
    SampleStatus.EMPTY: tokens.TEXT_MUTED,
    SampleStatus.FAILED: tokens.ERROR,
}

_natural_key = natsort.natsort_keygen()


# --- 純函式: 顯示什麼 ---


def common_suffix(names: list[str] | tuple[str, ...]) -> str:
    """一批樣本名稱的共同後綴; 不省略時回傳空字串

    只在底線邊界切 (不切到測站代碼裡的「-1」), 從尾端逐段取所有名稱都相同的最長尾段。
    以下任一成立就不省略: 少於 2 個樣本、後綴 (含底線) 短於 SUFFIX_MIN_LEN、
    沒有底線、去掉後有名稱變空、去掉後會重名。
    """
    if len(names) < 2:
        return ""
    parts = [name.split(SUFFIX_SEP) for name in names]
    shared = 0
    while (
        all(len(p) > shared + 1 for p in parts)  # 至少留一段當前綴
        and len({tuple(p[-(shared + 1) :]) for p in parts}) == 1
    ):
        shared += 1
    if shared == 0:
        return ""
    suffix = SUFFIX_SEP + SUFFIX_SEP.join(parts[0][-shared:])
    heads = [name[: -len(suffix)] for name in names]
    if len(suffix) < SUFFIX_MIN_LEN or any(not h for h in heads) or len(set(heads)) != len(heads):
        return ""
    return suffix


ELLIPSIS = "\u2026"


def _shared_len(a: str, b: str) -> int:
    """兩個字串從頭算起相同的字數"""
    n = 0
    for x, y in zip(a, b, strict=False):
        if x != y:
            break
        n += 1
    return n


def name_overlaps(names: Sequence[str]) -> list[tuple[tuple[int, int], ...]]:
    """每個名稱與其他名稱的 (共同前綴長, 共同後綴長), 只留互不被涵蓋的組合 (依前綴長遞增)

    省略樣本名時, 對每一組 (p, s) 都要保住前 p+1 個字或後 s+1 個字, 才分得出那個名稱。
    """
    result: list[tuple[tuple[int, int], ...]] = []
    reversed_names = [name[::-1] for name in names]
    for i, name in enumerate(names):
        pairs = {
            (_shared_len(name, other), _shared_len(reversed_names[i], reversed_names[j]))
            for j, other in enumerate(names)
            if j != i and other != name
        }
        frontier: list[tuple[int, int]] = []
        best_suffix = -1
        for prefix, suffix in sorted(pairs, reverse=True):  # 前綴長遞減; 後綴更長的才不被涵蓋
            if suffix > best_suffix:
                frontier.append((prefix, suffix))
                best_suffix = suffix
        result.append(tuple(reversed(frontier)))
    return result


def elide_distinct(
    name: str, overlaps: tuple[tuple[int, int], ...], room: float, width: Callable[[str], float]
) -> str:
    """在 room 像素內顯示樣本名; 放不下時省略, 但保住和其他名稱不同的那一段

    overlaps 是 name_overlaps 算出的這個名稱的組合。顯示成「前段…後段」, 每一組 (p, s) 都要
    前段含第 p 個字 (第一個不同的字) 或後段長過 s。前段從頭開始放得下就從頭開始, 否則從
    第一個不同的字所在的段落 (底線之後) 開始, 前面加省略號。剩下的空間依序給後段、前段的尾端、
    前段的開頭。
    """
    if width(name) <= room:
        return name
    size = len(name)

    def shown(x: int, a: int, b: int) -> str:
        head = (ELLIPSIS if x else "") + name[x:a]
        return head + ELLIPSIS + (name[size - b :] if b else "")

    # 每個選項: (前段起點的上限, 前段終點, 後段長); 起點超過上限就會看不到第一個不同的字
    options: list[tuple[int, int, int]] = []
    for a in (0, *(p + 1 for p, _ in overlaps)):
        b = max((s + 1 for p, s in overlaps if p >= a), default=0)
        if a + b >= size:
            continue
        need_head = [p for p, s in overlaps if s >= b]  # 後段分不出來的, 靠前段
        options.append((min(need_head, default=a), a, b))
    if not options:  # 與另一個名稱只差在中間, 前後都保不住: 退回 Qt 的中段省略
        return QFontMetricsF(theme.font_px(tokens.TYPE["table_body"].px)).elidedText(
            name, Qt.TextElideMode.ElideMiddle, room
        )

    def start_of(limit: int) -> int:
        """前段起點: 第一個不同的字所在段落的開頭 (底線之後)"""
        return name.rfind(SUFFIX_SEP, 0, limit) + 1 if limit else 0

    fits = [o for o in options if width(shown(0, o[1], o[2])) <= room]
    if fits:
        _limit, a, b = min(fits, key=lambda o: (width(shown(0, o[1], o[2])), -o[1]))
        x = 0
    else:
        limit, a, b = min(options, key=lambda o: width(shown(start_of(o[0]), o[1], o[2])))
        x = start_of(limit)
        while x < limit and width(shown(x, a, b)) > room:  # 最窄: 前段只留第一個不同的字之後
            x += 1
        if width(shown(x, a, b)) > room:
            return shown(x, a, b)
    boundary = name.find(SUFFIX_SEP, a)
    if a and boundary > a and boundary + b < size and width(shown(x, boundary, b)) <= room:
        a = boundary  # 前段補到底線邊界 (完整的樣本代碼)
    while a + b + 1 < size and width(shown(x, a, b + 1)) <= room:
        b += 1
    while a + b + 1 < size and width(shown(x, a + 1, b)) <= room:
        a += 1
    while x and width(shown(x - 1, a, b)) <= room:
        x -= 1
    return shown(x, a, b)


def species_name(share: SpeciesShare, language: str | None = None) -> str:
    """物種顯示名: 中文介面有中文名用中文名, 沒有 (或英文介面) 用學名"""
    language = language or get_language()
    if language == "zh" and share.chinese_name:
        return share.chinese_name
    return share.scientific_name


def abbreviate_genus(name: str) -> str:
    """學名屬名縮成首字母 (Acrossocheilus wuyiensis → A. wuyiensis); 沒有空白的名稱原樣回傳"""
    genus, sep, rest = name.partition(" ")
    return f"{genus[0]}. {rest}" if sep and genus else name


def format_elapsed(seconds: float) -> str:
    """用時文字: 不到一小時 m:ss, 之後 h:mm:ss"""
    total = max(0, int(seconds + 0.5))
    hours, rest = divmod(total, 3600)
    minutes, secs = divmod(rest, 60)
    return f"{hours}:{minutes:02d}:{secs:02d}" if hours else f"{minutes}:{secs:02d}"


class SpeciesItem(NamedTuple):
    """物種欄的一個項目: 要畫的名稱 (可能已縮寫或省略)、百分比、相對左緣的 x"""

    name: str
    pct: str
    x: float


class SpeciesLayout(NamedTuple):
    """物種欄放得下的內容

    hidden 是被收進「+n」的物種數; plus_x 是「+n」的相對 x (hidden 為 0 時無意義);
    clipped 表示有任何東西被縮寫、省略或收進「+n」, 此時 tooltip 要列出完整前幾名。
    """

    items: tuple[SpeciesItem, ...]
    hidden: int
    plus_x: float
    clipped: bool


def layout_species(
    shares: tuple[SpeciesShare, ...], total_reads: int | None, width: float
) -> SpeciesLayout:
    """決定「讀數最多的物種」欄在 width 像素內放哪些 (第一名一定顯示)

    最多列 RES["top_shown"] 個; 第一名一定顯示: 學名放不下先把屬名縮成首字母, 還放不下才中段省略。
    其餘放不下的收進「+n」。量測與繪製共用這一個函式, 所以畫面與 tooltip 不會不一致。
    """
    shown = shares[: RES["top_shown"]]
    name_px, pct_px = tokens.TYPE["table_body"].px, tokens.TYPE["meta"].px
    name_metrics = QFontMetricsF(theme.font_px(name_px))
    items: list[SpeciesItem] = []
    x = 0.0
    clipped = False
    for index, share in enumerate(shown):
        remaining = len(shown) - index
        name = species_name(share)
        pct = percent_text(share.reads, total_reads)
        pct_w = paint.text_width(pct, pct_px)
        plus_w = (
            paint.text_width(f"+{remaining - 1}", pct_px) + RES["plus_gap"] if remaining > 1 else 0
        )
        limit = width - plus_w
        lead = RES["species_gap"] if index else 0

        def need(text: str, lead: int = lead, pct_w: float = pct_w) -> float:
            return lead + paint.text_width(text, name_px) + RES["pct_gap"] + pct_w

        if x + need(name) > limit and name == share.scientific_name:
            name = abbreviate_genus(name)
            clipped = True
        if x + need(name) > limit:
            clipped = True
            if index == 0:
                room = max(0.0, limit - x - RES["pct_gap"] - pct_w)
                name = name_metrics.elidedText(name, Qt.TextElideMode.ElideMiddle, room)
                items.append(SpeciesItem(name, pct, x))
                x += paint.text_width(name, name_px) + RES["pct_gap"] + pct_w
            break
        items.append(SpeciesItem(name, pct, x + lead))
        x += need(name)
    hidden = len(shown) - len(items)
    return SpeciesLayout(tuple(items), hidden, x + RES["plus_gap"], clipped or hidden > 0)


def species_tooltip(outcome: SampleOutcome) -> str:
    """「+n」或被縮寫的物種欄 tooltip: 完整前幾名與百分比, 一行一個"""
    lines = [
        f"{species_name(share)} {percent_text(share.reads, outcome.reads)}"
        for share in (outcome.top_species or ())[: RES["top_shown"]]
    ]
    return "\n".join(lines)


# --- 欄位與資料 ---


@dataclass(frozen=True)
class Column:
    """表格的一欄: key 是唯一識別, title 是尚未翻譯的欄名"""

    key: str
    title: str
    numeric: bool = False


COL_STATUS = Column("status", N_("狀態"))
COL_SAMPLE = Column("sample", N_("樣本"))
COL_READS = Column("reads", N_("讀數"), numeric=True)
COL_OTUS = Column("otus", N_("OTU"), numeric=True)
COL_SPECIES = Column("species", N_("物種"), numeric=True)
COL_TOP = Column("top", N_("讀數最多的物種"))
COL_NOHIT = Column("nohit", "NO HIT", numeric=True)
COL_ACTION = Column("action", "")
COL_REASON = Column("reason", N_("原因"))
OTU_SPECIES_TITLE = N_("OTU／物種")  # 窄表格 OTU 與物種合欄的欄名
TOP_SHORT_TITLE = N_("最多的物種")  # 窄表格「讀數最多的物種」的短欄名
# 數字欄的範本文字: 欄寬至少容得下它, 這樣沒有內容 (例如全部失敗) 時欄位也不會縮窄、換狀態時表頭不漂移
NUMBER_SAMPLES = {"reads": "000,000", "otus": "000", "species": "000", "nohit": "100%"}

NGS_COLUMNS = (
    COL_STATUS,
    COL_SAMPLE,
    COL_READS,
    COL_OTUS,
    COL_SPECIES,
    COL_TOP,
    COL_NOHIT,
    COL_ACTION,
)
SANGER_COLUMNS = (COL_STATUS, COL_SAMPLE, COL_REASON)
NON_SORTABLE = (COL_ACTION,)


def completed_steps(stopped_at: str | None) -> tuple[str, str] | None:
    """停在哪一步 (例如 "H · BLAST 比對" 或 "3 · BLAST 比對") → 已完成的第一步與最後一步; 第一步就停時是 None"""
    if not stopped_at:
        return None
    head = stopped_at.split(" · ")[0].strip()
    if len(head) != 1:
        return None
    if head.isdigit() and int(head) > 1:
        return "1", str(int(head) - 1)
    if head.isalpha() and head.upper() > "A":
        return "A", chr(ord(head.upper()) - 1)
    return None


def action_of(outcome: SampleOutcome) -> str | None:
    """這一列的按鈕: 失敗 → log; 有結果檔 → open; 其餘沒有按鈕"""
    if outcome.status is SampleStatus.FAILED:
        return "log"
    if outcome.status is SampleStatus.OK and outcome.result_file is not None:
        return "open"
    return None


def action_text(action: str) -> str:
    """列按鈕與窄表格圖示鈕 tooltip 的名稱"""
    return tr("開啟") if action == "open" else tr("看 Log")


class ResultsModel(QAbstractTableModel):
    """逐樣本資料 (一列一個 SampleOutcome); 樣本名的共同後綴只在這裡算一次"""

    def __init__(
        self,
        outcomes: tuple[SampleOutcome, ...],
        columns: tuple[Column, ...],
        trim_suffix: bool = False,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._outcomes = outcomes
        self._columns = columns
        self.narrow = False  # 窄表格: OTU 與物種合欄 (由表格設定)
        self.suffix = common_suffix([o.sample for o in outcomes]) if trim_suffix else ""
        self._overlaps: list[tuple[tuple[int, int], ...]] | None = None  # 省略時要保住的段落
        self._shown: dict[tuple[int, int], str] = {}  # (列, 可用寬) → 省略後的樣本名

    @property
    def columns(self) -> tuple[Column, ...]:
        return self._columns

    @property
    def outcomes(self) -> tuple[SampleOutcome, ...]:
        return self._outcomes

    def column_index(self, column: Column) -> int:
        return self._columns.index(column)

    def outcome(self, row: int) -> SampleOutcome:
        return self._outcomes[row]

    def display_name(self, row: int) -> str:
        """樣本欄顯示名 (去掉共同後綴); 開檔、複製、Log 一律用 outcome.sample"""
        name = self._outcomes[row].sample
        return name[: -len(self.suffix)] if self.suffix else name

    def shown_name(self, row: int, room: float) -> str:
        """樣本欄在 room 像素內實際畫出的文字: 放不下時省略, 但同一張表裡兩兩不同"""
        key = (row, int(room))
        if key not in self._shown:
            if self._overlaps is None:
                self._overlaps = name_overlaps(
                    [self.display_name(r) for r in range(len(self._outcomes))]
                )
            body = tokens.TYPE["table_body"]
            metrics = QFontMetricsF(theme.font_px(body.px, body.weight))
            self._shown[key] = elide_distinct(
                self.display_name(row), self._overlaps[row], int(room), metrics.horizontalAdvance
            )
        return self._shown[key]

    def set_narrow(self, narrow: bool) -> None:
        if narrow != self.narrow:
            self.narrow = narrow
            self.headerDataChanged.emit(Qt.Orientation.Horizontal, 0, len(self._columns) - 1)
            if self.rowCount():
                self.dataChanged.emit(
                    self.index(0, 0), self.index(self.rowCount() - 1, len(self._columns) - 1)
                )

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
            if column is COL_OTUS and self.narrow:
                return tr(OTU_SPECIES_TITLE)
            if column is COL_NOHIT:
                return column.title  # 專有名稱, 兩種語言相同
            if column is COL_TOP and self.narrow:
                return tr(TOP_SHORT_TITLE)
            return tr(column.title) if column.title else ""
        if role == Qt.ItemDataRole.TextAlignmentRole and column.numeric:
            return int(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        return None

    def data(
        self, index: QModelIndex | QPersistentModelIndex, role: int = Qt.ItemDataRole.DisplayRole
    ) -> object:
        if not index.isValid():
            return None
        if role == Qt.ItemDataRole.DisplayRole:
            return self.cell_text(index.row(), self._columns[index.column()])
        if role == Qt.ItemDataRole.TextAlignmentRole:
            horizontal = (
                Qt.AlignmentFlag.AlignRight
                if self._columns[index.column()].numeric
                else Qt.AlignmentFlag.AlignLeft
            )
            return int(horizontal | Qt.AlignmentFlag.AlignVCenter)
        return None

    def cell_text(self, row: int, column: Column) -> str:
        """一格的文字 (自繪之外, 也是測試與無障礙讀到的內容)"""
        outcome = self._outcomes[row]
        if column is COL_STATUS:
            return tr(outcome.status.value)
        if column is COL_SAMPLE:
            return self.display_name(row)
        if column is COL_REASON:
            return outcome.detail
        if outcome.status is not SampleStatus.OK and column in (COL_READS, COL_OTUS, COL_SPECIES):
            return outcome.detail if column is COL_READS else ""
        if column is COL_READS:
            return _count_text(outcome.reads)
        if column is COL_OTUS:
            if self.narrow:
                return f"{_count_text(outcome.otus)} / {_count_text(outcome.species)}"
            return _count_text(outcome.otus)
        if column is COL_SPECIES:
            return _count_text(outcome.species)
        if outcome.status is not SampleStatus.OK:
            return ""
        if column is COL_NOHIT:
            return percent_text(outcome.no_hit_reads, outcome.reads)
        if column is COL_TOP:
            if outcome.top_species is None:
                return NOT_COUNTED
            if not outcome.top_species:
                return tr("沒有物種")
            return " · ".join(
                f"{species_name(s)} {percent_text(s.reads, outcome.reads)}"
                for s in outcome.top_species[: RES["top_shown"]]
            )
        return ""

    def sort_key(self, row: int, column: Column) -> tuple:
        """排序鍵: 主鍵依欄位, 相同時依 (狀態順位, 樣本自然排序); 數字欄以數值比, 沒有算的排最小端"""
        outcome = self._outcomes[row]
        tie = (STATUS_RANK[outcome.status], _natural_key(outcome.sample))
        primary: object
        if column is COL_STATUS:
            primary = STATUS_RANK[outcome.status]
        elif column is COL_SAMPLE:
            primary = _natural_key(outcome.sample)
        elif column is COL_REASON:
            primary = outcome.detail.casefold()
        elif column is COL_READS:
            primary = _num_key(outcome.reads)
        elif column is COL_OTUS:
            primary = _num_key(outcome.otus)
        elif column is COL_SPECIES:
            primary = _num_key(outcome.species)
        elif column is COL_NOHIT:
            primary = (
                outcome.no_hit_reads / outcome.reads
                if outcome.no_hit_reads is not None and outcome.reads
                else -1
            )
        elif column is COL_TOP:
            primary = outcome.top_species[0].reads if outcome.top_species else -1
        else:
            primary = 0
        return (primary, tie)


def _count_text(value: int | None) -> str:
    return NOT_COUNTED if value is None else f"{value:,}"


def _num_key(value: int | None) -> int:
    return -1 if value is None else value  # 沒有算的排在最小端 (顯示仍是 —)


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


# --- 表頭 ---


class ResultsHeader(QHeaderView):
    """自繪表頭: 12/400 faint、數字欄靠右 (文字右緣與內文對齊)、排序箭頭畫在文字旁不佔位

    動作欄不可排序。表頭底線 1px EDGE。
    """

    def __init__(self, table: "ResultsTable") -> None:
        super().__init__(Qt.Orientation.Horizontal, table)
        self._table = table
        self._hover = -1
        self.user_sorted = False  # 預設排序 (失敗 → 沒有結果 → 完成) 不畫箭頭, 使用者點過表頭才畫
        self.sectionClicked.connect(self._on_clicked)
        self.setSectionsClickable(True)
        self.setSectionsMovable(False)
        self.setHighlightSections(False)
        self.setSortIndicatorShown(True)
        self.setMouseTracking(True)
        self.setSectionResizeMode(QHeaderView.ResizeMode.Fixed)

    def _on_clicked(self, _section: int) -> None:
        self.user_sorted = True

    def _sortable(self, section: int) -> bool:
        model = self.model()
        if not isinstance(model, QSortFilterProxyModel):
            return False
        source = model.sourceModel()
        return isinstance(source, ResultsModel) and source.columns[section] not in NON_SORTABLE

    def mouseMoveEvent(self, e: QMouseEvent) -> None:
        section = self.logicalIndexAt(e.position().toPoint())
        if section != self._hover:
            self._hover = section
            self.viewport().update()
        super().mouseMoveEvent(e)

    def leaveEvent(self, e: QEvent) -> None:
        self._hover = -1
        self.viewport().update()
        super().leaveEvent(e)

    def mousePressEvent(self, e: QMouseEvent) -> None:
        if not self._sortable(self.logicalIndexAt(e.position().toPoint())):
            e.accept()  # 動作欄: 不排序 (連按下去的狀態都不要進)
            return
        super().mousePressEvent(e)

    def paintSection(self, painter: QPainter, rect: QRect, logicalIndex: int) -> None:
        model = self.model()
        if not rect.isValid() or model is None:
            return
        painter.save()
        painter.fillRect(rect, QColor(tokens.PANEL))
        painter.setPen(QPen(QColor(tokens.EDGE), 1))
        painter.drawLine(rect.left(), rect.bottom(), rect.right(), rect.bottom())
        text = str(model.headerData(logicalIndex, Qt.Orientation.Horizontal) or "")
        right = bool(
            int(model.headerData(logicalIndex, Qt.Orientation.Horizontal, Qt.ItemDataRole.TextAlignmentRole) or 0)
            & int(Qt.AlignmentFlag.AlignRight)
        )  # fmt: skip
        sorted_here = (
            self.user_sorted
            and self.sortIndicatorSection() == logicalIndex
            and self._sortable(logicalIndex)
        )
        hot = logicalIndex == self._hover and self._sortable(logicalIndex)
        color = tokens.INK if hot else tokens.TEXT_MUTED if sorted_here else tokens.TEXT_FAINT
        style = tokens.TYPE["table_head"]
        text_w = paint.text_width(text, style.px, style.weight)
        icon_w = RES["sort_icon"] + RES["sort_icon_gap"] if sorted_here else 0
        y = rect.top()
        h = rect.height() - 1
        if right:
            text_right = rect.right() + 1
            paint.draw_text(
                painter, text_right, y, text, style.px, color, style.weight, h=h, align="r"
            )
            icon_x = text_right - text_w - icon_w
        else:
            left = rect.left() + self._table.text_inset(self._table.column_key(logicalIndex))
            paint.draw_text(painter, left, y, text, style.px, color, style.weight, h=h)
            icon_x = left + text_w + RES["sort_icon_gap"]
        if sorted_here:
            name = (
                "chev_u" if self.sortIndicatorOrder() == Qt.SortOrder.AscendingOrder else "chev_d"
            )
            icons.paint(
                painter, name, icon_x, y + (h - RES["sort_icon"]) / 2, RES["sort_icon"], color
            )
        painter.restore()


# --- 表格 ---


class ResultsDelegate(QStyledItemDelegate):
    """逐格自繪: 狀態點與字、樣本、數字 (靠右)、物種欄、NO HIT、列按鈕; 原因文字從讀數欄跨欄顯示"""

    def __init__(self, table: "ResultsTable") -> None:
        super().__init__(table)
        self._table = table

    def paint(
        self,
        painter: QPainter,
        option: QStyleOptionViewItem,
        index: QModelIndex | QPersistentModelIndex,
    ) -> None:
        table = self._table
        outcome = table.outcome_at(index)
        if outcome is None:
            return
        rect = option.rect
        column = table.column_at(index)
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        if table.hover_row == index.row():
            painter.fillRect(rect, QColor(tokens.ROW_HOVER))
        if index.row() > 0:
            painter.setPen(QPen(QColor(tokens.SEP), 1))
            painter.drawLine(rect.left(), rect.top(), rect.right(), rect.top())
        body = tokens.TYPE["table_body"]
        row_h = rect.height()
        left, right, top = rect.left(), rect.left() + rect.width(), rect.top()
        if column is COL_STATUS:
            style = STATUS_STYLE[outcome.status]
            dot = RES["status_dot"]
            x = left + RES["status_pad"]
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(style.dot))
            painter.drawEllipse(QRectF(x, top + (row_h - dot) / 2 + RES["dot_dy"], dot, dot))
            paint.draw_text(
                painter, x + RES["status_text_x"], top, tr(outcome.status.value), body.px,
                style.text, body.weight, h=row_h,
            )  # fmt: skip
        elif column is COL_SAMPLE:
            room = rect.width() - RES["sample_elide_gap"]
            name = table.source().shown_name(table.source_row(index), room)
            paint.draw_text(painter, left, top, name, body.px, tokens.INK, body.weight, h=row_h)
        elif column is COL_READS and outcome.status is not SampleStatus.OK:
            self._paint_reason(painter, rect, outcome)
        elif column in (COL_READS, COL_OTUS, COL_SPECIES, COL_NOHIT, COL_REASON):
            text = table.source().cell_text(table.source_row(index), column)
            if column is COL_REASON:
                self._paint_reason(painter, rect, outcome)
            else:
                fg = tokens.INK if column is COL_READS else tokens.TEXT_MUTED
                paint.draw_text(
                    painter, right, top, text, body.px, fg, body.weight, h=row_h, align="r"
                )
        elif column is COL_TOP:
            self._paint_top(painter, rect, outcome)
        elif column is COL_ACTION:
            self._paint_button(painter, index, outcome)
        painter.restore()

    def _paint_reason(self, painter: QPainter, rect: QRect, outcome: SampleOutcome) -> None:
        body = tokens.TYPE["table_body"]
        room = rect.width() - RES["sample_elide_gap"]
        text = QFontMetricsF(theme.font_px(body.px)).elidedText(
            outcome.detail, Qt.TextElideMode.ElideRight, room
        )
        paint.draw_text(
            painter, rect.left(), rect.top(), text, body.px, REASON_COLOR[outcome.status],
            body.weight, h=rect.height(),
        )  # fmt: skip

    def _paint_top(self, painter: QPainter, rect: QRect, outcome: SampleOutcome) -> None:
        body, meta = tokens.TYPE["table_body"], tokens.TYPE["meta"]
        x0 = rect.left() + self._table.text_inset(COL_TOP.key)
        if not outcome.top_species:
            text = NOT_COUNTED if outcome.top_species is None else tr("沒有物種")
            paint.draw_text(
                painter, x0, rect.top(), text, body.px, tokens.TEXT_MUTED, body.weight, h=rect.height()
            )  # fmt: skip
            return
        layout = layout_species(outcome.top_species, outcome.reads, rect.right() + 1 - x0)
        for item in layout.items:
            advance = paint.draw_text(
                painter, x0 + item.x, rect.top(), item.name, body.px, tokens.INK, body.weight,
                h=rect.height(),
            )  # fmt: skip
            paint.draw_text(
                painter, x0 + item.x + advance + RES["pct_gap"], rect.top(), item.pct, meta.px,
                tokens.TEXT_FAINT, meta.weight, h=rect.height(),
            )  # fmt: skip
        if layout.hidden:
            paint.draw_text(
                painter, x0 + layout.plus_x, rect.top(), f"+{layout.hidden}", meta.px,
                tokens.TEXT_FAINT, meta.weight, h=rect.height(),
            )  # fmt: skip

    def _paint_button(
        self,
        painter: QPainter,
        index: QModelIndex | QPersistentModelIndex,
        outcome: SampleOutcome,
    ) -> None:
        action = action_of(outcome)
        rect = self._table.button_rect(index)
        if action is None or rect is None:
            return
        table = self._table
        if table.pressed_row == index.row():
            fill = tokens.CONTROL_PRESS
        elif table.hover_button_row == index.row():
            fill = tokens.CONTROL_HOVER
        else:
            fill = tokens.RAISED
        radius = RES["btn_radius"]
        painter.setPen(QPen(QColor(tokens.CONTROL_EDGE), 1))
        painter.setBrush(QColor(fill))
        painter.drawRoundedRect(QRectF(rect).adjusted(0.5, 0.5, -0.5, -0.5), radius, radius)
        if table.narrow:
            size = RES["btn_icon"]
            icons.paint(
                painter,
                "open" if action == "open" else "log",
                rect.left() + (rect.width() - size) / 2,
                rect.top() + (rect.height() - size) / 2,
                size,
                tokens.INK,
            )
        else:
            small = tokens.TYPE["button_small"]
            paint.draw_text(
                painter, rect.left(), rect.top(), action_text(action), small.px, tokens.INK,
                small.weight, w=rect.width(), h=rect.height(), align="c",
            )  # fmt: skip


class ResultsTable(QTableView):
    """結果表: 自繪的格子、整列 hover、列按鈕、窄表格規則與 tooltip (tooltip 只放: 被省略的名稱與原因、被縮寫的物種、窄表格的圖示鈕)

    action_clicked(index) 是點列按鈕; 雙擊列或按 Enter 走 QAbstractItemView.activated。
    表格不自己捲動 (整頁捲動由外殼的內容區負責), 高度由 fit() 依列數固定。
    """

    action_clicked = Signal(QModelIndex)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setProperty("role", "results")
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.results_header = ResultsHeader(self)
        self.setHorizontalHeader(self.results_header)
        self.setItemDelegate(ResultsDelegate(self))
        self.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.setShowGrid(False)
        self.setWordWrap(False)
        self.setMouseTracking(True)
        self.viewport().setMouseTracking(True)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.verticalHeader().hide()
        self.hover_row = -1
        self.hover_button_row = -1
        self.pressed_row = -1
        self.narrow = False
        self._keyboard = False
        self._widths: dict[str, int] = {}

    # --- 資料存取 (代理列 → 來源列) ---

    def source(self) -> ResultsModel:
        proxy = self.model()
        assert isinstance(proxy, QSortFilterProxyModel), "no report is shown"
        model = proxy.sourceModel()
        assert isinstance(model, ResultsModel)
        return model

    def source_row(self, index: QModelIndex | QPersistentModelIndex) -> int:
        proxy = self.model()
        assert isinstance(proxy, QSortFilterProxyModel)
        return proxy.mapToSource(index).row()

    def outcome_at(self, index: QModelIndex | QPersistentModelIndex) -> SampleOutcome | None:
        if not index.isValid() or not isinstance(self.model(), QSortFilterProxyModel):
            return None
        return self.source().outcome(self.source_row(index))

    def column_at(self, index: QModelIndex | QPersistentModelIndex) -> Column:
        return self.source().columns[index.column()]

    def column_key(self, section: int) -> str:
        return self.source().columns[section].key

    def text_inset(self, key: str) -> int:
        """該欄文字左緣距欄左緣 (表頭與內文共用)"""
        if key == COL_STATUS.key:
            return RES["status_pad"]
        if key == COL_TOP.key:
            return RES["top_inset_narrow" if self.narrow else "top_inset"]
        return 0

    # --- 欄寬 ---

    def row_height(self, compact: bool) -> int:
        return RES["row_h_compact"] if compact else tokens.SIZE["table_row_h"]

    def fit(self, total_width: int, compact: bool) -> int:
        """依表格總寬決定窄表格與各欄寬, 回傳整張表 (含表頭) 的高度"""
        model = self.source()
        columns = model.columns
        narrow = total_width + 2 < RES["narrow_below"] and COL_TOP in columns
        self.narrow = narrow
        model.set_narrow(narrow)
        head, body = tokens.TYPE["table_head"], tokens.TYPE["table_body"]
        row_h = self.row_height(compact)
        header = self.horizontalHeader()
        header.setFixedHeight(head.line)
        self.verticalHeader().setDefaultSectionSize(row_h)
        widths: dict[str, int] = {}
        rows = range(model.rowCount())
        for column in columns:
            if column is COL_STATUS:
                names = [tr(status.value) for status in SampleStatus]
                widest = max(paint.text_width(t, body.px, body.weight) for t in names)
                widths[column.key] = math.ceil(
                    RES["status_pad"] + RES["status_text_x"] + widest + RES["status_gap"]
                )
            elif column is COL_SAMPLE:
                longest = max(
                    (paint.text_width(model.display_name(r), body.px, body.weight) for r in rows),
                    default=0,
                )
                widths[column.key] = round(
                    min(RES["sample_max"], max(RES["sample_min"], longest + RES["sample_pad"]))
                )
            elif column in (COL_READS, COL_OTUS, COL_SPECIES, COL_NOHIT):
                title = str(model.headerData(columns.index(column), Qt.Orientation.Horizontal))
                widest = max(
                    paint.text_width(title, head.px, head.weight),
                    paint.text_width(NUMBER_SAMPLES[column.key], body.px, body.weight),
                )
                for r in rows:
                    text = model.cell_text(r, column)
                    if column is COL_READS and model.outcome(r).status is not SampleStatus.OK:
                        continue  # 原因文字跨欄顯示, 不撐寬讀數欄
                    widest = max(widest, paint.text_width(text, body.px, body.weight))
                gap = {
                    COL_READS: RES["reads_gap"],
                    COL_NOHIT: RES["nohit_pad"],
                }.get(column, RES["num_gap"])
                widths[column.key] = math.ceil(widest + gap)
            elif column is COL_ACTION:
                if narrow:
                    button_w = RES["btn_icon_w"]
                else:
                    small = tokens.TYPE["button_small"]
                    button_w = math.ceil(
                        max(
                            paint.text_width(action_text(a), small.px, small.weight)
                            for a in ("open", "log")
                        )
                        + RES["btn_pad"]
                    )
                widths[column.key] = button_w + RES["action_right"] + RES["action_gap"]
        flexible = COL_TOP if COL_TOP in columns else COL_REASON
        fixed = sum(w for k, w in widths.items() if not (narrow and k == COL_SPECIES.key))
        if COL_TOP in columns and total_width - fixed < RES["top_min"] and COL_SAMPLE.key in widths:
            # 物種欄是這張表最重要的一欄: 空間不夠時先縮樣本欄 (名稱中段省略, 完整名稱在 tooltip)
            give = min(
                widths[COL_SAMPLE.key] - RES["sample_min"], RES["top_min"] - (total_width - fixed)
            )
            widths[COL_SAMPLE.key] -= max(0, give)
            fixed -= max(0, give)
        for index, column in enumerate(columns):
            if column is COL_SPECIES and narrow:
                header.setSectionHidden(index, True)
                continue
            header.setSectionHidden(index, False)
            width = max(0, total_width - fixed) if column is flexible else widths[column.key]
            header.resizeSection(index, width)
        self._widths = widths
        self._apply_spans()
        return head.line + row_h * model.rowCount()

    def _apply_spans(self) -> None:
        """失敗與沒有結果的列: 原因從讀數欄起跨到 NO HIT 欄之前 (排序後要重設)"""
        self.clearSpans()
        proxy = self.model()
        if not isinstance(proxy, QSortFilterProxyModel):
            return
        model = self.source()
        if COL_READS not in model.columns:
            return
        first = model.column_index(COL_READS)
        last = model.column_index(COL_NOHIT) - 1
        for row in range(proxy.rowCount()):
            outcome = model.outcome(proxy.mapToSource(proxy.index(row, 0)).row())
            if outcome.status is not SampleStatus.OK:
                self.setSpan(row, first, 1, last - first + 1)

    def set_proxy(self, proxy: QSortFilterProxyModel | None) -> None:
        """換上新的 (排序代理) 資料; 舊的一併釋放。傳 None 清空"""
        old = self.model()
        if isinstance(old, QSortFilterProxyModel):
            old.layoutChanged.disconnect(self._apply_spans)
        self.setModel(proxy)
        if proxy is not None:
            proxy.layoutChanged.connect(self._apply_spans)
        if old is not None:
            source = old.sourceModel() if isinstance(old, QSortFilterProxyModel) else None
            old.deleteLater()
            if source is not None:
                source.deleteLater()

    # --- 列按鈕 ---

    def button_rect(self, index: QModelIndex | QPersistentModelIndex) -> QRect | None:
        """列按鈕在 viewport 的位置; 這一列沒有按鈕時回傳 None"""
        outcome = self.outcome_at(index)
        if outcome is None or action_of(outcome) is None:
            return None
        cell = self.visualRect(index)
        width = self._widths.get(COL_ACTION.key, 0) - RES["action_right"] - RES["action_gap"]
        height = RES["btn_h"]
        return QRect(
            cell.left() + cell.width() - RES["action_right"] - width,
            cell.top() + (cell.height() - height) // 2,
            width,
            height,
        )

    def _button_at(self, pos: QPoint) -> QModelIndex:
        index = self.indexAt(pos)
        if index.isValid() and self.column_at(index) is COL_ACTION:
            rect = self.button_rect(index)
            if rect is not None and rect.contains(pos):
                return index
        return QModelIndex()

    # --- 滑鼠與鍵盤 ---

    def _set_hover(self, row: int, button_row: int) -> None:
        if (row, button_row) != (self.hover_row, self.hover_button_row):
            self.hover_row, self.hover_button_row = row, button_row
            self.viewport().update()
        if button_row >= 0:
            self.viewport().setCursor(Qt.CursorShape.PointingHandCursor)
        else:
            self.viewport().unsetCursor()

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        pos = event.position().toPoint()
        if isinstance(self.model(), QSortFilterProxyModel):
            self._set_hover(self.rowAt(pos.y()), self._button_at(pos).row())
        super().mouseMoveEvent(event)

    def leaveEvent(self, event: QEvent) -> None:
        self._set_hover(-1, -1)
        super().leaveEvent(event)

    def mousePressEvent(self, event: QMouseEvent) -> None:
        self._keyboard = False
        pos = event.position().toPoint()
        button = self._button_at(pos) if isinstance(self.model(), QSortFilterProxyModel) else None
        if button is not None and button.isValid() and event.button() == Qt.MouseButton.LeftButton:
            self.pressed_row = button.row()
            self.viewport().update()
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        if self.pressed_row >= 0:
            pressed, self.pressed_row = self.pressed_row, -1
            self.viewport().update()
            button = self._button_at(event.position().toPoint())
            if button.isValid() and button.row() == pressed:
                self.action_clicked.emit(button)
            event.accept()
            return
        super().mouseReleaseEvent(event)

    def mouseDoubleClickEvent(self, event: QMouseEvent) -> None:
        if self._button_at(event.position().toPoint()).isValid():
            event.accept()  # 按鈕上的連按算兩次點擊的第二下, 不再當成整列的雙擊
            return
        super().mouseDoubleClickEvent(event)

    def keyPressEvent(self, event: QKeyEvent) -> None:
        self._keyboard = True
        super().keyPressEvent(event)

    def paintEvent(self, event: QPaintEvent) -> None:
        super().paintEvent(event)
        current = self.currentIndex()
        if self._keyboard and self.hasFocus() and current.isValid():
            painter = QPainter(self.viewport())
            painter.setPen(QPen(QColor(tokens.INK), 1))
            top = self.rowViewportPosition(current.row())
            painter.drawRect(
                QRectF(0.5, top + 0.5, self.viewport().width() - 1, self.rowHeight(current.row()) - 1)
            )  # fmt: skip

    # --- tooltip (只放: 被省略的樣本名與原因、被縮寫或收進「+n」的物種、窄表格的圖示鈕) ---

    def tooltip_for(self, index: QModelIndex | QPersistentModelIndex) -> str:
        outcome = self.outcome_at(index)
        if outcome is None:
            return ""
        column = self.column_at(index)
        width = self.visualRect(index).width()
        body = tokens.TYPE["table_body"]
        if column is COL_SAMPLE:
            source, row = self.source(), self.source_row(index)
            if source.shown_name(row, width - RES["sample_elide_gap"]) != source.display_name(row):
                return outcome.sample  # 完整名稱 (含共同後綴)
        elif column is COL_TOP and outcome.top_species:
            layout = layout_species(
                outcome.top_species, outcome.reads, width - self.text_inset(COL_TOP.key)
            )
            if layout.clipped:
                return species_tooltip(outcome)
        elif column in (COL_READS, COL_REASON) and outcome.status is not SampleStatus.OK:
            if paint.text_width(outcome.detail, body.px) > width - RES["sample_elide_gap"]:
                return outcome.detail
        elif column is COL_ACTION and self.narrow:
            action = action_of(outcome)
            return action_text(action) if action else ""
        return ""

    def viewportEvent(self, event: QEvent) -> bool:
        if event.type() == QEvent.Type.ToolTip and isinstance(event, QHelpEvent):
            index = self.indexAt(event.pos())
            text = self.tooltip_for(index) if index.isValid() else ""
            if text:
                QToolTip.showText(event.globalPos(), text, self.viewport())
            else:
                QToolTip.hideText()
                event.ignore()
            return True
        return super().viewportEvent(event)


class PanelFrame(QWidget):
    """疊在表格上的圓角外框: 把表格四角蓋成圓角並畫 1px 外框 (不吃滑鼠)"""

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent)
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        radius = tokens.RADIUS["panel"]
        whole = QPainterPath()
        whole.addRect(QRectF(self.rect()))
        inside = QPainterPath()
        inside.addRoundedRect(QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5), radius, radius)
        painter.fillPath(whole.subtracted(inside), QColor(tokens.BG))
        painter.setPen(QPen(QColor(tokens.EDGE), 1))
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.drawPath(inside)


class ResultsPanel(GroupCard):
    """結果表的面板 (PANEL 底、1px 外框、圓角 6): 表格填滿內部"""

    def __init__(self, table: ResultsTable, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.table = table
        self.card_layout().addWidget(table)
        self._frame = PanelFrame(self)

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self._frame.setGeometry(self.rect())
        self._frame.raise_()

    def showEvent(self, event: QShowEvent) -> None:
        super().showEvent(event)
        self._frame.raise_()


# --- 摘要列 ---


class SummaryBar(QWidget):
    """「10 個樣本」(13/700) 加狀態點與計數 (13/400 muted); 一行自繪, 高 RESULTS["summary_h"]"""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.total = ""
        self.parts: tuple[tuple[str | None, str], ...] = ()  # (點的顏色或 None, 文字)
        self.setFixedHeight(RES["summary_h"])
        self.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)

    def set_content(self, total: str, parts: tuple[tuple[str | None, str], ...]) -> None:
        self.total, self.parts = total, parts
        self.setFixedWidth(self._width())
        self.update()

    def _width(self) -> int:
        body = tokens.TYPE["body"]
        strong = tokens.TYPE["status_strong"]
        width = paint.text_width(self.total, strong.px, strong.weight)
        for dot, text in self.parts:
            width += RES["summary_gap"] + paint.text_width(text, body.px, body.weight)
            if dot:
                width += RES["summary_dot"] + RES["summary_dot_gap"]
        return math.ceil(width) + 2

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        body, strong = tokens.TYPE["body"], tokens.TYPE["status_strong"]
        h = self.height()
        x = paint.draw_text(
            painter, 0, 0, self.total, strong.px, tokens.INK, strong.weight, h=h
        )  # fmt: skip
        for dot, text in self.parts:
            x += RES["summary_gap"]
            if dot:
                size = RES["summary_dot"]
                painter.setPen(Qt.PenStyle.NoPen)
                painter.setBrush(QColor(dot))
                painter.drawEllipse(QRectF(x, (h - size) / 2 + RES["dot_dy"], size, size))
                x += size + RES["summary_dot_gap"]
            x += paint.draw_text(
                painter, x, 0, text, body.px, tokens.TEXT_MUTED, body.weight, h=h
            )  # fmt: skip


# --- 開檔 (集中在這裡, 測試可替換) ---


def open_path(path: Path) -> None:
    """用系統預設程式開啟檔案或資料夾

    Raises:
        OSError: 路徑不存在或系統無法開啟 / Path missing or the OS cannot open it.
    """
    if not path.exists():
        raise FileNotFoundError(tr("檔案或資料夾不存在"))
    open_with_default_app(path)


def show_open_error(parent: QWidget, path: Path, error: BaseException) -> None:
    """開檔失敗的錯誤框 (附版本標示; 測試可替換)"""
    QMessageBox.critical(
        parent,
        tr("無法開啟檔案"),
        append_version(tr("無法開啟：\n{path}\n\n{error}", path=path, error=error)),
    )


# --- 底部列的元件 ---


class PathLabel(ElidedLabel):
    """底部列的路徑: 放不下時中段省略, 只有被省略時才有 tooltip (完整路徑)"""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__("", parent)
        set_prop(self, "role", "muted")
        self._full = ""

    def set_full_text(self, text: str) -> None:
        self._full = text
        self.setText(text)
        self._sync_tooltip()

    def full_text(self) -> str:
        return self._full

    def _sync_tooltip(self) -> None:
        self.setToolTip(self._full if self.is_elided() else "")

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self._sync_tooltip()

    def showEvent(self, event: QShowEvent) -> None:
        super().showEvent(event)
        self._sync_tooltip()

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setFont(self.font())
        painter.setPen(self.palette().windowText().color())
        text = painter.fontMetrics().elidedText(
            self.text(), Qt.TextElideMode.ElideMiddle, self.width()
        )
        painter.drawText(
            self.rect(), int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter), text
        )


class ToastHost(QWidget):
    """底部列左側: 子元件放在這裡; Toast 浮在上面蓋住它們, 淡出後原內容再露出來"""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.row = QHBoxLayout(self)
        self.row.setContentsMargins(0, 0, 0, 0)
        self.row.setSpacing(RES["bar_icon_gap"])
        self.toast = Toast(self)
        self.toast.setMaximumWidth(16777215)  # 蓋滿左側 (Toast 預設有最大寬)
        self.toast.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        self.toast.setAutoFillBackground(True)
        palette = self.toast.palette()
        palette.setColor(self.toast.backgroundRole(), QColor(tokens.BG))
        self.toast.setPalette(palette)
        self.toast.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self.toast.setGeometry(self.rect())
        self.toast.raise_()


def _icon_label(name: str, color: str = tokens.TEXT_MUTED) -> QLabel:
    widget = QLabel()
    widget.setPixmap(icons.pixmap(name, color))
    widget.setFixedSize(tokens.SIZE["icon"], tokens.SIZE["icon"])
    return widget


# --- 結果分頁 ---

PAGE_EMPTY, PAGE_REPORT, PAGE_ERROR = range(3)
BAR_EMPTY, BAR_REPORT, BAR_ERROR = range(3)


class ResultsView(QWidget):
    """結果分頁: 摘要、中性說明、結果表 (或 Sanger 沒有結果的樣本)、底部列; 或流程錯誤狀態

    訊號:
        open_log_requested: 失敗列的「看 Log」與底部列、錯誤面板的「Log」。
        report_problem_requested: 錯誤面板的「回報問題」。
        back_requested: 流程錯誤底部列的「回到分析」。
        say_changed: say() 的內容改變 (show_* / clear)。

    內容欄寬由外殼決定 (最寬 SIZE["col_wide"]); 上下留白在這裡 (24, 緊湊 16)。
    表格不自己捲動, 整頁捲動交給外殼。底部列用 bottom_bar() 取得, 放在外殼的底部容器。
    """

    open_log_requested = Signal()
    report_problem_requested = Signal()
    back_requested = Signal()
    say_changed = Signal()

    def __init__(self, kind: str, parent: QWidget | None = None, *, rng: Rng | None = None) -> None:
        super().__init__(parent)
        if kind not in ("ngs", "sanger"):
            raise ValueError(f"unsupported results kind: {kind!r}")
        self.kind = kind
        self._rng: Rng | None = rng  # None: 用 fish_lines 的共用亂數
        self._report: AnalysisReport | SangerReport | None = None
        self._error: str | None = None
        self._stopped_at: str | None = None
        self._elapsed: float | None = None
        self._say: Say | None = None
        self._say_values: dict[str, object] = {}
        self._counts: tuple[int, int, int] | None = (
            None  # (樣本數, 完成數, 失敗數): 換句時重新選句用
        )
        self._compact = False
        self._copy_text = ""
        self._root = QVBoxLayout(self)
        self._root.setContentsMargins(0, 0, 0, 0)
        self._bar = QWidget()
        self._bar_root = QVBoxLayout(self._bar)
        self._bar_root.setContentsMargins(0, 0, 0, 0)
        self._build()

    # --- 建立 ---

    def _build(self) -> None:
        """建立全部元件 (語言切換時整個重建, 見 retranslate)"""
        self._stack = QStackedWidget()
        self._root.addWidget(self._stack)
        self._stack.addWidget(QWidget())  # PAGE_EMPTY
        self._stack.addWidget(self._build_report_page())
        self._stack.addWidget(self._build_error_page())
        self._bar_stack = QStackedWidget()
        self._bar_root.addWidget(self._bar_stack)
        self._bar_stack.addWidget(QWidget())  # BAR_EMPTY
        self._bar_stack.addWidget(self._build_report_bar())
        self._bar_stack.addWidget(self._build_error_bar())
        self._apply_margins()

    def _build_report_page(self) -> QWidget:
        page = QWidget()
        self._page_layout = QVBoxLayout(page)
        self._page_layout.setSpacing(0)
        # 摘要列: 左 = 樣本數與狀態計數, 右 = 共同後綴
        row = QHBoxLayout()
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(0)
        self.summary = SummaryBar()
        row.addWidget(self.summary)
        row.addSpacing(SPACE["sm"])
        self.table_help = HelpButton(RESULTS_TABLE[self.kind])
        self.table_help.region = lambda: self._row_rect(self.summary, self.table_help)
        row.addWidget(self.table_help, 0, Qt.AlignmentFlag.AlignVCenter)
        row.addStretch(1)
        self.suffix_caption = label(tr("樣本名稱共同後綴"), "section")
        self.suffix_value = label("")
        families = ", ".join(f'"{name}"' for name in tokens.MONO_FAMILIES)
        self.suffix_value.setStyleSheet(  # 等寬、12、muted (QSS 的 role 會蓋掉字型家族, 這裡一次寫齊)
            f"QLabel {{ color: {tokens.TEXT_MUTED}; font-family: {families};"
            f" font-size: {tokens.TYPE['mono'].px}px; }}"
        )
        self.suffix_value.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.suffix_value.setContentsMargins(RES["suffix_gap"], 0, 0, 0)
        row.addWidget(self.suffix_caption)
        row.addWidget(self.suffix_value)
        self._page_layout.addLayout(row)
        # 中性說明行 (warnings 與 notes): 沒有圖示、沒有底色
        self.notes_box = QWidget()
        notes = QVBoxLayout(self.notes_box)
        notes.setContentsMargins(0, RES["note_gap"], 0, 0)
        notes.setSpacing(RES["note_gap"])
        self._notes_layout = notes
        self._page_layout.addWidget(self.notes_box)
        self._page_layout.addSpacing(RES["summary_below"])
        # 表格或「全部有結果」
        self.table = ResultsTable()
        self.table.action_clicked.connect(self._activate)
        self.table.activated.connect(self._activate)
        self.panel = ResultsPanel(self.table)
        self.body = QStackedWidget()
        self.body.addWidget(self.panel)
        self.body.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Fixed)
        self._page_layout.addWidget(self.body)
        self._page_layout.addStretch(1)
        return page

    def _build_error_page(self) -> QWidget:
        page = QWidget()
        self._error_layout = QVBoxLayout(page)
        card = GroupCard()
        inner = QWidget()
        column = QVBoxLayout(inner)
        column.setContentsMargins(
            RES["err_pad"], RES["err_pad_top"], RES["err_pad"], RES["err_pad"]
        )
        column.setSpacing(0)
        head = QHBoxLayout()
        head.setSpacing(RES["err_icon_gap"])
        head.addWidget(_icon_label("xcircle", tokens.ERROR), 0, Qt.AlignmentFlag.AlignVCenter)
        self.error_title = label("", "title")
        self.error_title.setFixedHeight(RES["err_title_h"])
        head.addWidget(self.error_title, 1, Qt.AlignmentFlag.AlignVCenter)
        column.addLayout(head)
        column.addSpacing(RES["err_gap_text"])
        self.error_sentence = label("", "muted", wrap=True)
        self.error_sentence.setContentsMargins(RES["err_icon"] + RES["err_icon_gap"], 0, 0, 0)
        self.error_sentence.setMinimumHeight(RES["err_text_h"])
        column.addWidget(self.error_sentence)
        column.addSpacing(RES["err_gap_raw"])
        self.error_text = QPlainTextEdit()
        self.error_text.setReadOnly(True)
        self.error_text.setFont(theme.mono_font())
        self.error_text.setLineWrapMode(QPlainTextEdit.LineWrapMode.NoWrap)
        self.error_text.document().setDocumentMargin(RES["err_raw_pad"])
        self.error_text.setStyleSheet(
            f"QPlainTextEdit {{ border-radius: {tokens.RADIUS['panel']}px; }}"
        )
        column.addWidget(self.error_text)
        column.addSpacing(RES["err_gap_buttons"])
        buttons = QHBoxLayout()
        buttons.setSpacing(RES["bar_gap"])
        self.error_log_button = Button(tr("開啟 Log"), ButtonKind.SECONDARY, "log")
        self.error_log_button.clicked.connect(self.open_log_requested)
        self.error_copy_button = Button(tr("複製錯誤訊息"), ButtonKind.SECONDARY, "copy")
        self.error_copy_button.clicked.connect(self._copy_error)
        self.error_report_button = Button(tr("回報問題"), ButtonKind.SECONDARY, "alert")
        self.error_report_button.clicked.connect(self.report_problem_requested)
        for button in (self.error_log_button, self.error_copy_button, self.error_report_button):
            buttons.addWidget(button)
        buttons.addStretch(1)
        column.addLayout(buttons)
        card.card_layout().addWidget(inner)
        self._error_layout.addWidget(card)
        self._error_layout.addStretch(1)
        return page

    def _build_report_bar(self) -> QWidget:
        bar = QWidget()
        row = QHBoxLayout(bar)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(RES["bar_gap"])
        self.report_host = ToastHost()
        self.bar_icon = _icon_label("folder")
        self.path_label = PathLabel()
        self.report_host.row.addWidget(self.bar_icon)
        # 路徑只佔文字寬度 (放不下才省略), 「?」緊跟在路徑後面, 剩下的空白在最右
        self.path_label.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Preferred)
        self.report_host.row.addWidget(self.path_label)
        self.file_help = HelpButton(RESULTS_FILE[self.kind])
        self.file_help.region = lambda: self._row_rect(self.report_host, self.file_help)
        self.report_host.row.addWidget(self.file_help)
        self.report_host.row.addStretch(1)
        row.addWidget(self.report_host, 1)
        self.copy_button = Button(tr("複製路徑"), ButtonKind.GHOST, "copy")
        self.copy_button.clicked.connect(self._copy_path)
        self.log_button = Button("Log", ButtonKind.GHOST, "log")
        self.log_button.clicked.connect(self.open_log_requested)
        row.addWidget(self.copy_button)
        row.addWidget(self.log_button)
        # NGS 的 report.html: 用預設瀏覽器開; 報告沒有產生時不顯示 (原因在摘要下方的注意事項)
        self.report_button: Button | None = None
        if self.kind == "ngs":
            self.report_button = Button(tr("報告"), ButtonKind.GHOST, "open")
            self.report_button.clicked.connect(self._open_report)
            row.addWidget(self.report_button)
        if self.kind == "sanger":
            self.open_folder_button = Button(tr("開啟資料夾"), ButtonKind.SECONDARY)
            self.open_file_button: Button | None = Button(tr("開啟結果檔"), ButtonKind.PRIMARY)
            self.open_file_button.clicked.connect(self._open_result_file)
            row.addWidget(self.open_folder_button)
            row.addWidget(self.open_file_button)
        else:
            self.open_folder_button = Button(tr("開啟結果資料夾"), ButtonKind.PRIMARY)
            self.open_file_button = None
            row.addWidget(self.open_folder_button)
        self.open_folder_button.clicked.connect(self.open_result_folder)
        return bar

    def _build_error_bar(self) -> QWidget:
        bar = QWidget()
        row = QHBoxLayout(bar)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(RES["bar_gap"])
        self.error_host = ToastHost()
        self.error_status = StatusLine()
        self.error_host.row.addWidget(self.error_status, 1)
        row.addWidget(self.error_host, 1)
        self.error_bar_log = Button("Log", ButtonKind.GHOST, "log")
        self.error_bar_log.clicked.connect(self.open_log_requested)
        self.back_button = Button(tr("回到分析"), ButtonKind.SECONDARY)
        self.back_button.clicked.connect(self.back_requested)
        row.addWidget(self.error_bar_log)
        row.addWidget(self.back_button)
        return bar

    # --- 公開介面 ---

    def show_ngs_report(self, report: AnalysisReport, elapsed_seconds: float | None = None) -> None:
        """顯示 NGS 結果; 蝦虎的話在這一刻選定一次"""
        self._require_kind("ngs")
        self._report, self._error, self._elapsed = report, None, elapsed_seconds
        outcomes = report.outcomes
        counts = {s: sum(o.status is s for o in outcomes) for s in SampleStatus}
        self._pick_say(len(outcomes), counts[SampleStatus.OK], counts[SampleStatus.FAILED])
        self._render_ngs(report, counts)
        self.say_changed.emit()

    def show_sanger_report(
        self, report: SangerReport, elapsed_seconds: float | None = None
    ) -> None:
        """顯示 Sanger 結果 (表格只列沒有結果的樣本)"""
        self._require_kind("sanger")
        self._report, self._error, self._elapsed = report, None, elapsed_seconds
        self._pick_say(report.total, report.matched, 0)
        self._render_sanger(report)
        self.say_changed.emit()

    def show_error(
        self, message: str, stopped_at: str | None = None, elapsed_seconds: float | None = None
    ) -> None:
        """流程錯誤 (不是單一樣本失敗): 整頁換成錯誤面板; stopped_at 例如 "H · BLAST 比對" """
        self._report, self._error, self._stopped_at = None, message, stopped_at
        self._elapsed = elapsed_seconds
        self._say = fish_lines.pick_flow_error(self._rng)
        self._say_values = {}
        self._render_error()
        self.say_changed.emit()

    def clear(self) -> None:
        """回到空白 (沒有任何結果)"""
        self._report, self._error, self._stopped_at, self._elapsed = None, None, None, None
        self._say, self._say_values = None, {}
        self._set_notes((), ())
        self.table.set_proxy(None)
        self._show_page(PAGE_EMPTY, BAR_EMPTY)
        self.say_changed.emit()

    def retranslate(self) -> None:
        """語言切換後重建全部文字: 保留目前顯示的報告或錯誤, 蝦虎的話維持同一句 (換語言重譯)"""
        report, error, stopped = self._report, self._error, self._stopped_at
        say, values, elapsed = self._say, self._say_values, self._elapsed
        old_stack, old_bar = self._stack, self._bar_stack
        self._build()
        for old in (old_stack, old_bar):
            old.setParent(None)
            old.deleteLater()
        if isinstance(report, AnalysisReport):
            self.show_ngs_report(report, elapsed)
        elif isinstance(report, SangerReport):
            self.show_sanger_report(report, elapsed)
        elif error is not None:
            self.show_error(error, stopped, elapsed)
        if say is not None and self._say is not None:
            self._say = Say(say.mood, say.line_id, fish_lines.line_text(say.line_id, **values))
            self._say_values = values

    def has_content(self) -> bool:
        """是否有東西可看 (報告或流程錯誤)"""
        return self._report is not None or self._error is not None

    def sample_count(self) -> int | None:
        """樣本數 (側邊欄「結果」旁的灰字); 沒有報告 (含流程錯誤) 時為 None, 不是 0"""
        report = self._report
        if isinstance(report, AnalysisReport):
            return len(report.outcomes)
        if isinstance(report, SangerReport):
            return report.total
        return None

    def header_fact(self) -> str:
        """標頭右側的事實 (例如「用時 18:32」); 沒有時間回傳空字串"""
        if self._elapsed is None or (self._report is None and self._error is None):
            return ""
        return tr("用時 {elapsed}", elapsed=format_elapsed(self._elapsed))

    def say(self) -> Say | None:
        """蝦虎此刻的話 (全部完成、部分完成、全部失敗、流程錯誤); 同一份報告每次回傳同一句"""
        return self._say

    def bottom_bar(self) -> QWidget:
        """結果分頁的底部列 (永遠是同一個元件)"""
        return self._bar

    def set_compact(self, compact: bool) -> None:
        """緊湊模式: 上下留白 24→16, 列高 32→30"""
        self._compact = compact
        self._apply_margins()
        self._fit()

    def show_toast(self, text: str) -> None:
        """在底部列左側顯示短暫提示"""
        host = self.error_host if self._bar_stack.currentIndex() == BAR_ERROR else self.report_host
        host.toast.show_text(text)

    def can_open_folder(self) -> bool:
        """「開啟結果資料夾」現在能不能用 (沒有報告或沒有任何完成樣本時不行)"""
        return self._report is not None and self.open_folder_button.isEnabled()

    def open_result_folder(self) -> None:
        """開啟結果資料夾 (底部列按鈕與 Ctrl+O 共用)"""
        report = self._report
        if isinstance(report, AnalysisReport):
            self._open(report.result_dir)
        elif isinstance(report, SangerReport):
            self._open(report.result_file.parent)

    @property
    def results_model(self) -> ResultsModel:
        """目前表格的資料模型 (沒有報告時 AssertionError)"""
        return self.table.source()

    # --- 內部: 顯示 ---

    def _require_kind(self, expected: str) -> None:
        if self.kind != expected:
            raise ValueError(f"ResultsView({self.kind!r}) cannot show a {expected!r} report")

    def _show_page(self, page: int, bar: int) -> None:
        self._stack.setCurrentIndex(page)
        self._bar_stack.setCurrentIndex(bar)

    def _apply_margins(self) -> None:
        gap = tokens.SIZE["block_gap_compact" if self._compact else "block_gap"]
        self._page_layout.setContentsMargins(0, gap, 0, gap)
        self._error_layout.setContentsMargins(0, gap, 0, gap)

    def _pick_say(self, total: int, ok: int, failed: int) -> None:
        self._counts = (total, ok, failed)
        self._say = fish_lines.pick_finished(total, ok, failed, self._rng)
        self._say_values = {"n": total, "ok": ok}

    def reroll_say(self) -> None:
        """點蝦虎換一句: 同一個時刻的另一句; 不會因為點擊而抽到彩蛋 (彩蛋只在分析剛完成時依機率出現)"""
        if self._say is None:
            return
        avoid = self._say.line_id
        if self._error is not None:
            self._say = fish_lines.pick_flow_error(self._rng, avoid=avoid)
        elif self._counts is not None:
            total, ok, failed = self._counts
            self._say = fish_lines.pick_finished(
                total, ok, failed, self._rng, avoid=avoid, allow_egg=False
            )
        self.say_changed.emit()

    def _render_ngs(self, report: AnalysisReport, counts: dict[SampleStatus, int]) -> None:
        outcomes = report.outcomes
        parts = tuple(
            (STATUS_STYLE[status].dot, tr("{status} {count}", status=tr(status.value), count=n))
            for status, n in counts.items()
            if n > 0
        )
        self.summary.set_content(tr("{total} 個樣本", total=len(outcomes)), parts)
        self._set_table(outcomes, NGS_COLUMNS, trim_suffix=True)
        # 舊版結果檔沒有物種摘要: 表格的相關欄是「—」(沒有算, 不是 0), 在這裡說明原因
        no_summary = any(o.status is SampleStatus.OK and o.top_species is None for o in outcomes)
        notes = (
            (*report.notes, tr("這份結果沒有物種摘要（舊版結果檔），請開啟 Excel 查看"))
            if no_summary
            else report.notes
        )
        self._set_notes(report.warnings, notes)
        has_result = counts[SampleStatus.OK] > 0
        self.open_folder_button.setEnabled(has_result)
        if self.report_button is not None:
            self.report_button.setVisible(report.report_html is not None)
        self._set_path(report.result_dir, no_result=not has_result)
        self.body.setCurrentWidget(self.panel)
        self._show_page(PAGE_REPORT, BAR_REPORT)
        self._fit()

    def _render_sanger(self, report: SangerReport) -> None:
        counts = (
            (SampleStatus.OK, tr("有比對結果 {count}", count=report.matched), report.matched),
            (
                SampleStatus.EMPTY,
                tr("沒有結果 {count}", count=len(report.unmatched)),
                len(report.unmatched),
            ),
        )
        self.summary.set_content(
            tr("{total} 個樣本", total=report.total),
            tuple((STATUS_STYLE[status].dot, text) for status, text, n in counts if n > 0),
        )
        reason = tr("修剪後沒有序列，或 BLAST 沒有比對結果")
        outcomes = tuple(
            SampleOutcome(name, SampleStatus.EMPTY, reason) for name in report.unmatched
        )
        self._set_table(outcomes, SANGER_COLUMNS, trim_suffix=False)
        self._set_notes(report.warnings, report.notes)
        self.body.setVisible(bool(outcomes))  # 全部有結果時只剩摘要列, 不另寫一句重複的說明
        result_file = report.zh_file or report.result_file
        self.open_folder_button.setEnabled(True)
        if self.open_file_button is not None:
            self.open_file_button.setEnabled(True)
        self._set_path(result_file, no_result=False)
        self._show_page(PAGE_REPORT, BAR_REPORT)
        self._fit()

    def _render_error(self) -> None:
        message = self._error or ""
        facts: list[str] = []
        if self._stopped_at:
            self.error_title.setText(tr(ERROR_STOP_TITLE, step=self._stopped_at))
            facts.append(tr("停在 {step}", step=self._stopped_at))
        else:
            self.error_title.setText(tr("分析中斷"))
        if self._elapsed is not None:
            facts.append(tr("已執行 {time}", time=format_elapsed(self._elapsed)))
        parts = [("strong", tr("已停止"))]
        if facts:
            parts.append(("muted", " · ".join(facts)))
        self.error_status.set_content(parts, "xcircle", tokens.ERROR)
        self.error_sentence.setText(self._error_sentence(message))
        self.error_text.setPlainText(message)
        self._fit_error_box()
        self._show_page(PAGE_ERROR, BAR_ERROR)

    def _error_sentence(self, message: str) -> str:
        """錯誤面板的白話: 認得的原文給一句原因; 再接一句事實 (已完成的步驟結果還在輸出資料夾)"""
        reason = next((tr(text) for pattern, text in PLAIN_REASONS if pattern.search(message)), "")
        done = completed_steps(self._stopped_at)
        if done:
            return reason + tr(
                "完成的步驟（{first}–{last}）結果還在輸出資料夾。", first=done[0], last=done[1]
            )
        return reason + tr("下方是原始錯誤訊息，完整過程在 Log。")

    def _fit_error_box(self) -> None:
        """原文框高度: 依行數 (3 到 8 行); 只有最長的一行比框寬時才多留一條橫向捲軸的高

        不先留的話, 橫向捲軸出現時直向捲軸也會被擠出來, 再把橫向的空間吃掉。
        """
        message = self.error_text.toPlainText()
        lines = min(
            max(message.count("\n") + 1, RES["err_raw_min_lines"]), RES["err_raw_max_lines"]
        )
        spacing = QFontMetricsF(self.error_text.font()).lineSpacing()  # 小數: 整數行高會累積誤差
        border = tokens.SIZE["border"]
        widest = max(
            (
                paint.text_width(ln, tokens.TYPE["mono"].px, 400, True)
                for ln in message.splitlines()
            ),
            default=0,
        )
        inner = self.width() - 2 * (border + RES["err_pad"]) - 2 * border  # 卡片內距與原文框的框線
        # 文件右側還有游標與版面的餘量 (實測約 5px): 以一條捲軸寬當安全邊界, 寧可多留也不要被擠出直向捲軸
        needs_scrollbar = widest + 2 * RES["err_raw_pad"] + tokens.SIZE["scrollbar_w"] > inner
        self.error_text.setFixedHeight(
            math.ceil(lines * spacing)
            + 2 * RES["err_raw_pad"]
            + 2 * border
            + (tokens.SIZE["scrollbar_w"] if needs_scrollbar else 0)
            + RES["err_raw_slack"]
        )

    def _set_table(
        self, outcomes: tuple[SampleOutcome, ...], columns: tuple[Column, ...], trim_suffix: bool
    ) -> None:
        model = ResultsModel(outcomes, columns, trim_suffix, self.table)
        proxy = ResultsSortProxy(self.table)
        proxy.setSourceModel(model)
        self.table.set_proxy(proxy)
        self.table.results_header.setSectionResizeMode(QHeaderView.ResizeMode.Fixed)
        self.table.results_header.user_sorted = False
        self.table.setSortingEnabled(True)
        self.table.sortByColumn(columns.index(COL_STATUS), Qt.SortOrder.AscendingOrder)
        suffix = model.suffix
        self.suffix_caption.setVisible(bool(suffix))
        self.suffix_value.setVisible(bool(suffix))
        self.suffix_value.setText(suffix)

    def _set_notes(self, warnings: tuple[str, ...], notes: tuple[str, ...]) -> None:
        """warnings 與 notes 都是摘要下方一行行的中性小字 (沒有圖示、沒有底色)"""
        while self._notes_layout.count():
            item = self._notes_layout.takeAt(0)
            widget = item.widget() if item is not None else None
            if widget is not None:
                widget.setParent(None)
                widget.deleteLater()
        for text in (*warnings, *notes):
            line = label(text, "meta", wrap=True)
            line.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            self._notes_layout.addWidget(line)
        self.notes_box.setVisible(bool(warnings or notes))

    def _set_path(self, path: Path, no_result: bool) -> None:
        self._copy_text = str(path)
        self.copy_button.setVisible(not no_result)  # 沒有路徑可複製時不放這顆鈕
        if no_result:
            self.bar_icon.setPixmap(icons.pixmap("info", tokens.TEXT_MUTED))
            self.path_label.set_full_text(tr("沒有產生任何結果"))
        else:
            self.bar_icon.setPixmap(icons.pixmap("folder", tokens.TEXT_MUTED))
            self.path_label.set_full_text(str(path))

    def _fit(self) -> None:
        """依目前寬度決定窄表格與欄寬, 並固定表格高度"""
        if not isinstance(self.table.model(), QSortFilterProxyModel):
            return
        width = self.width() - 2 * tokens.SIZE["border"]
        height = self.table.fit(width, self._compact)
        self.table.setFixedHeight(height)
        self.panel.setFixedHeight(height + 2 * tokens.SIZE["border"])

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self._fit()
        self._fit_error_box()

    def showEvent(self, event: QShowEvent) -> None:
        super().showEvent(event)
        self._fit()
        self._fit_error_box()

    # --- 動作 ---

    def _activate(self, index: QModelIndex) -> None:
        """雙擊列、按 Enter 或按列按鈕: 失敗 → 開 Log; 完成 → 開結果檔"""
        outcome = self.table.outcome_at(index)
        if outcome is None:
            return
        action = action_of(outcome)
        if action == "log":
            self.open_log_requested.emit()
        elif action == "open" and outcome.result_file is not None:
            self._open(outcome.result_file)

    def _open_report(self) -> None:
        report = self._report
        if isinstance(report, AnalysisReport) and report.report_html is not None:
            self._open(report.report_html)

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

    @staticmethod
    def _row_rect(left: QWidget, button: QWidget) -> QRect:
        """「?」所在那一列 (全域座標): 卡片放在這一列之外, 不蓋住它"""
        rect = QRect(left.mapToGlobal(QPoint(0, 0)), left.size())
        return rect.united(QRect(button.mapToGlobal(QPoint(0, 0)), button.size()))

    def _copy_path(self) -> None:
        self._copy(self._copy_text)

    def _copy_error(self) -> None:
        self._copy(self._error or "")

    def _copy(self, text: str) -> None:
        clipboard = QApplication.clipboard()
        if clipboard is None:
            return
        clipboard.setText(text)
        self.show_toast(tr("已複製"))
