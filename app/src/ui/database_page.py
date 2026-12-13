"""資料庫頁: 建立與合併 BLAST 資料庫的介面

Database page: build or merge BLAST databases. The flow itself lives in src/blastdb.py; this file
only explains what to prepare, shows the check results under each field, shows what will happen,
and runs the job in the background.

不替使用者猜、不自動下載、不默默略過: 介面的工作是說明、檢查、執行。
流程: 欄位變動 → 背景呼叫 prepare_* (檢查; 不寫輸出資料夾) → 通過就顯示「將要做什麼」, 按開始才執行。
輸出資料夾已有同名資料庫時, 開始前用確認框問使用者 (唯一的對話框), 同意才以 allow_overwrite 重新檢查並執行。
"""

from dataclasses import dataclass, replace
from pathlib import Path
import re
import threading
import time
from typing import TYPE_CHECKING, cast

from PySide6.QtCore import QObject, Qt, QTimer, Signal, Slot
from PySide6.QtGui import QCloseEvent, QKeySequence, QResizeEvent, QShortcut
from PySide6.QtWidgets import (
    QApplication,
    QHBoxLayout,
    QLineEdit,
    QMessageBox,
    QScrollArea,
    QSizePolicy,
    QSpacerItem,
    QVBoxLayout,
    QWidget,
)

from src.blastdb import (
    BuildRequest,
    BuildResult,
    BuildRun,
    BuildSummary,
    DatabaseJobError,
    DatabasePreflightError,
    DatabaseSource,
    FieldProblem,
    MergeRequest,
    MergeResult,
    MergeRun,
    MergeSummary,
    prepare_build,
    prepare_merge,
)
from src.ngs import get_database_name, scan_databases
from src.ui import fish_lines, tokens
from src.ui.analysis import (
    ARROW,
    CLOCK_MS,
    NO_FEEDBACK,
    POLL_MS,
    TRAILING_COLONS,
    ActionBar,
    BarMode,
    Feedback,
    FeedbackKind,
    ProgressPanel,
    RunSummary,
    SectionHeader,
    StepRow,
    format_elapsed,
    path_problem_feedback,
)
from src.ui.fish_lines import DB_BUILD, DB_MERGE, Say
from src.ui.page_base import TAB_DATABASE, AnalysisPageBase, Shell, TabSpec
from src.ui.paint import BadgeState, MilestoneState
from src.ui.tokens import SIZE
from src.ui.widgets import (
    Banner,
    Button,
    ButtonKind,
    GroupCard,
    Segment,
    chain_tab_order,
    fit_wrapped_height,
    label,
)
from src.ui.worker import TaskRunner
from src.utils.background import TaskCancelled
from src.utils.i18n import N_, join_items, tr
from src.utils.logger_utils import get_logger
from src.utils.path_utils import (
    blast_path_problem,
    get_database_examples_dir,
    open_with_default_app,
)
from src.utils.subprocess_utils import describe_error

if TYPE_CHECKING:
    from collections.abc import Callable

logger = get_logger(__name__)

PREPARE_DEBOUNCE_MS = 400  # 欄位停止變動多久後才開始檢查 (毫秒)
MAX_SOURCES = 6  # 合併時最多幾個來源 (畫面上的來源列數)
DEFAULT_SOURCES = 2
GIB = 1024**3
MIB = 1024**2
# 動作列與蝦虎要用的欄位代號 (依序是「還缺」的列出順序)
# accession2taxid 只在沒選序列對照表時必填 (選了表, 每條序列是否都有著落由後端檢查時判斷)
BUILD_REQUIRED = ("fasta", "accession2taxid", "taxdb", "title", "output")
ACCESSION_OPTIONAL_WITH = "seq_table"
MERGE_REQUIRED = ("sources", "name", "output")
# 編號圓: 列代號 → 它所屬的區段 (同一區段的列都沒有錯誤且必填的有填, 編號圓才是完成)
BUILD_GROUPS: dict[str, tuple[str, ...]] = {
    "fasta": ("fasta", "accession2taxid", "seq_table"),
    "taxdb": ("taxdb",),
    "title": ("title", "output"),
}
# 後端回報進度的分界 (src/blastdb.py 的 _say 比例): 查 taxid 到 0.75、整理標頭 0.75、建庫 0.8、安裝 0.95
BUILD_STEP_STARTS = (0.0, 0.75, 0.8, 0.95)
# 併庫: 複製到 0.9、產生別名檔 0.95
MERGE_STEP_STARTS = (0.0, 0.95)
# 含 NN 分卷的副檔名 (資料庫檔案 .nal、.ndb 等); 選到任何一個都視為選了這個資料庫
DATABASE_SUFFIXES = (".nal", ".ndb", ".nin", ".nsq", ".nhr")
VOLUME_RE = re.compile(r"\.\d{2}$")
SENTENCE_END = re.compile(chr(0x3002) + r"|\.\s")  # 句號 (中文) 或「句點加空白」(英文)

# 檔案列的選擇對話框: 列代號 → (對話框標題, 檔案種類名稱, 副檔名樣式)
BROWSE: dict[str, tuple[str, str, str]] = {
    "fasta": (N_("選擇序列 FASTA"), N_("序列檔"), "*.fasta *.fa *.fna *.fas"),
    "accession2taxid": (N_("選擇 accession2taxid"), N_("對應檔"), "*.gz *.txt *.accession2taxid"),
    "seq_table": (N_("選擇序列對照表"), N_("序列對照表"), "*.csv *.tsv *.txt *.xlsx"),
    "taxdb": (N_("選擇 taxdb.tar.gz"), N_("壓縮檔"), "*.tar.gz *.gz *.tgz"),
    "source": (N_("選擇 BLAST 資料庫檔案"), N_("BLAST 資料庫"), "*.nal *.ndb *.nin"),
}

STEP_LABELS_BUILD = (
    ("1", N_("對應 taxid"), N_("對應 taxid")),
    ("2", N_("整理標頭"), N_("整理多重 accession 標頭")),
    ("3", N_("建庫"), N_("建立 BLAST 資料庫")),
    ("4", N_("安裝"), N_("安裝 BLAST 資料庫與 taxdb")),
)
STEP_LABELS_MERGE = (
    ("1", N_("複製"), N_("複製來源 BLAST 資料庫")),
    ("2", N_("別名檔"), N_("產生別名檔")),
)

# 欄位下方的一行說明 (這是什麼、為什麼需要、去哪裡拿); 欄位有檢查結果時由結果取代
HINTS: dict[str, str] = {
    "fasta": N_("目標序列；可至 NCBI NT 下載"),
    "accession2taxid": N_("依 accession 查出 taxid；可至 NCBI Taxonomy FTP 下載"),
    "seq_table": N_("兩欄：序列編號、taxid（CSV、TSV 或 xlsx）"),
    "taxdb": N_("taxid 轉學名；可至 NCBI BLAST FTP 下載"),
    "title": N_("英文字母、數字、_ 與 -；分析頁選單的顯示名稱"),
    "output": N_("放建好的資料庫；路徑不可有中文"),
    "source": N_("選 .nal 或 .ndb 檔，或只有一個資料庫的資料夾"),
    "name": N_("不可和來源同名；分析頁顯示「(Combined) 名稱」"),
    "merge_output": N_("合併結果放這裡；不在這裡的來源會複製進來"),
}


# 自己定序的序列 (序列對照表) 的入口文字與展開後的說明; 蝦虎與錯誤訊息引用同一個入口名稱
OWN_OPEN_TEXT = N_("有自己定序的序列（沒有 accession）")
OWN_CLOSE_TEXT = N_("收合")
OWN_NOTE_TEXT = N_(
    "自己定序的序列沒有 accession，查不到物種，要用序列對照表指定。\n"
    "表有兩欄：序列編號（FASTA 標頭 > 後、第一個空白前的部分）、taxid；taxid 到 NCBI Taxonomy 用學名查。\n"
    "填好後會列出 taxdb 反查的學名，請核對。序列全是自己定序的，accession2taxid 可不選。"
)


def count_text(value: int) -> str:
    """序列數等計數: 千分位 (與結果頁的讀數同一寫法)"""
    return f"{value:,}"


def format_size(size: int) -> str:
    """位元組數的短文字 (GB 或 MB, 一位小數)"""
    if size >= GIB:
        return tr("{value:.1f} GB", value=size / GIB)
    return tr("{value:.1f} MB", value=size / MIB)


def step_for_fraction(fraction: float | None, starts: tuple[float, ...]) -> int:
    """後端回報的完成比例對應的步驟 (從 0 起算); None 或負數是第一步"""
    if fraction is None:
        return 0
    index = 0
    for i, start in enumerate(starts):
        if fraction + 1e-9 >= start:
            index = i
    return index


def parse_source(text: str) -> DatabaseSource | str:
    """來源列的內容 → 資料庫來源; 不能用時回傳原因 (已翻譯)

    接受 .nal / .ndb / .nin / .nsq / .nhr 檔 (名稱去掉副檔名與分卷號), 或只有一個資料庫的資料夾。
    只做路徑層級的判斷; 檔案是否齊全、是否為核酸庫由 prepare_merge 檢查。
    """
    path = Path(text)
    if path.is_dir():
        try:
            names = sorted({get_database_name(n) for n in scan_databases(path)})
        except OSError as error:
            return tr("無法讀取資料夾：{error}", error=error)
        if not names:
            return tr("這個資料夾裡沒有 .nal / .ndb")
        if len(names) > 1:
            return tr(
                "資料夾裡有 {count} 個 BLAST 資料庫，請選其中一個的 .nal 或 .ndb 檔",
                count=len(names),
            )
        return DatabaseSource(path, names[0])
    if not path.exists():
        return tr("找不到檔案或資料夾")
    if path.suffix.lower() not in DATABASE_SUFFIXES:
        return tr("要選 BLAST 資料庫檔案（.nal 或 .ndb）")
    return DatabaseSource(path.parent, VOLUME_RE.sub("", path.stem))


def _first_line(text: str) -> str:
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    return lines[0].rstrip(TRAILING_COLONS) if lines else ""


def problem_feedback(problem: FieldProblem) -> Feedback:
    """後端的欄位問題 → 回饋行: 第一行放在欄位下方, 完整清單 (items 或其餘說明行) 用「詳細」展開

    第一行太長時只放第一句 (到句號), 其餘 (通常是怎麼處理) 放在展開清單上方的說明, 不會被省略號吃掉。
    code="exists" 是需要使用者決定的事 (開始時會問), 用警告色; 其餘是錯誤。
    """
    lines = [line.strip() for line in problem.message.splitlines() if line.strip()]
    rest = tuple((item,) for item in problem.items) or tuple((line,) for line in lines[1:])
    if problem.code == "exists":  # 後端的說明很長, 這裡只需要告訴使用者接下來會發生什麼
        return Feedback(
            FeedbackKind.WARNING,
            tr("已有同名 BLAST 資料庫，開始時會問是否覆蓋"),
            rest,
            toggle_text=tr("詳細"),
        )
    kind = FeedbackKind.ERROR
    first = _first_line(problem.message)
    end = SENTENCE_END.search(first)
    head, tail = (first[: end.start()], first[end.end() :]) if end else (first, "")
    note = tail.strip() if rest else ""
    if tail and not rest:
        head, rest = first, ()
    return Feedback(kind, head or problem.title, rest, toggle_text=tr("詳細"), detail_note=note)


@dataclass(frozen=True)
class _Outcome:
    """背景檢查的結果 (token 用來丟棄過期的結果)"""

    token: int
    op: str
    request: object
    run: object | None = None
    error: DatabasePreflightError | None = None
    failure: BaseException | None = None


class _Signals(QObject):
    """背景檢查回報結果用的訊號 (從背景執行緒發, 在主執行緒收)"""

    prepared = Signal(object)


class DatabasePage(AnalysisPageBase):
    """資料庫頁: 頁內分段控制切換「建立資料庫」與「合併資料庫」; 流程是 src/blastdb.py 的 prepare_* → run()"""

    mode_key = "database"

    def __init__(self, shell: Shell, parent: QWidget | None = None) -> None:
        super().__init__(shell, parent)
        self._now: Callable[[], float] = time.monotonic
        self._op = DB_BUILD
        self._compact = False
        self._running = False
        self._other_title: str | None = None
        self._runner: TaskRunner | None = None
        self._run_op = DB_BUILD
        self._started = 0.0
        self._step = 0
        self._fraction: float | None = None
        self._text = ""
        self._last_progress = 0.0
        self._cancel_requested_at: float | None = None
        self._view = "form"  # "form" | "run" | "result"
        self._result: object | None = None
        self._failure: str = ""
        self._failure_title = ""
        self._failure_summary = ""
        self._sticky: tuple[BarMode, list[tuple[str, str]], bool] | None = (
            None  # (模式, 片段, 已取消)
        )
        self._last_say: Say | None = None
        self._held_say: Say | None = None
        self._last_fact = ""
        self._gaps: list[QSpacerItem] = []
        # 檢查狀態
        self._token = 0
        self._plan_ready = (
            False  # 上一次 _refresh 時是否已可開始 (捲到「將要做什麼」只在轉變時做一次)
        )
        self._preparing = False
        self._prepared: BuildRun | MergeRun | None = None
        self._prepare_cancel: threading.Event | None = None
        self._allow_overwrite = False
        self._start_when_prepared = False
        self._run_steps = STEP_LABELS_BUILD
        self._problems: tuple[FieldProblem, ...] = ()
        self._general_error = ""
        self._ok: dict[str, Feedback] = {}  # 檢查通過後各欄位的回饋 (列代號 → 回饋)
        self._signals = _Signals()
        self._signals.prepared.connect(self._on_prepared)
        self._debounce = QTimer(self)
        self._debounce.setSingleShot(True)
        self._debounce.setInterval(PREPARE_DEBOUNCE_MS)
        self._debounce.timeout.connect(self._start_prepare)

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)
        self.form_view = QWidget()
        outer.addWidget(self.form_view)
        self._build_form()
        self._build_run_view(outer)
        self._build_result_view(outer)

        self.action = ActionBar()
        self.action.start_clicked.connect(self._on_start_clicked)
        self.action.cancel_clicked.connect(self.cancel_run)
        self.action.log_clicked.connect(self.shell.show_log)

        self._clock = QTimer(self)
        self._clock.setInterval(CLOCK_MS)
        self._clock.timeout.connect(self._tick)
        self._poll = QTimer(self)
        self._poll.setInterval(POLL_MS)
        self._poll.timeout.connect(self._refresh_action)
        self._shortcuts: list[QShortcut] = []
        for keys in ("Ctrl+Return", "Ctrl+Enter"):
            shortcut = QShortcut(QKeySequence(keys), self)
            shortcut.activated.connect(self._start_if_ready)
            self._shortcuts.append(shortcut)
        self.setup_tab_order()
        self._set_op(DB_BUILD)

    # --- 建構: 表單 ---

    def _gap(self, layout: QVBoxLayout) -> None:
        item = QSpacerItem(
            0, SIZE["block_gap"], QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Fixed
        )
        layout.addSpacerItem(item)
        self._gaps.append(item)

    def _section(
        self, layout: QVBoxLayout, title: str, help_id: str | None = None
    ) -> SectionHeader:
        header = SectionHeader(title, help_id)
        layout.addWidget(header)
        layout.addSpacing(SIZE["section_gap"])
        return header

    def _build_form(self) -> None:
        form = QVBoxLayout(self.form_view)
        form.setContentsMargins(0, SIZE["block_gap"], 0, SIZE["block_gap"])
        form.setSpacing(0)
        self._form_layout = form

        bar = QHBoxLayout()
        bar.setContentsMargins(0, 0, 0, 0)
        bar.setSpacing(tokens.SPACE["sm"])
        self.segments: dict[str, Segment] = {}
        for op, text in ((DB_BUILD, tr("建立 BLAST 資料庫")), (DB_MERGE, tr("合併 BLAST 資料庫"))):
            segment = Segment(text)
            segment.clicked.connect(lambda _checked=False, o=op: self._set_op(o))
            self.segments[op] = segment
            bar.addWidget(segment)
        bar.addStretch(1)
        form.addLayout(bar)
        form.addSpacing(SIZE["section_gap"] + tokens.SPACE["sm"])

        # 建立資料庫
        self.build_view = QWidget()
        build = QVBoxLayout(self.build_view)
        build.setContentsMargins(0, 0, 0, 0)
        build.setSpacing(0)
        self.build_rows: dict[str, StepRow] = {
            "fasta": StepRow(1, tr("序列 FASTA"), kind="file", help_id="db-fasta"),
            "accession2taxid": StepRow(
                None, "accession2taxid", kind="file", help_id="db-accession2taxid"
            ),
            "seq_table": StepRow(None, tr("序列對照表"), kind="file"),
            "taxdb": StepRow(2, "taxdb", kind="file", help_id="db-taxdb"),
            "title": StepRow(
                3, tr("BLAST 資料庫名稱"), kind="text", placeholder=tr("例：12S_fish")
            ),
            "output": StepRow(None, tr("輸出資料夾"), kind="path"),
        }
        self.build_headers = [
            self._sequences_card(build),
            self._card(build, tr("物種資訊"), ("taxdb",)),
            self._card(build, tr("名稱與輸出資料夾"), ("title", "output"), help_id="db-output"),
        ]
        form.addWidget(self.build_view)

        # 合併資料庫
        self.merge_view = QWidget()
        merge = QVBoxLayout(self.merge_view)
        merge.setContentsMargins(0, 0, 0, 0)
        merge.setSpacing(0)
        self.merge_rows: dict[str, StepRow] = {}
        self.merge_header = SectionHeader(tr("要合併的 BLAST 資料庫"), "db-merge-sources")
        merge.addWidget(self.merge_header)
        merge.addSpacing(SIZE["section_gap"])
        self.sources_card = GroupCard()
        merge.addWidget(self.sources_card)
        self.add_source_button = Button(tr("再加一個來源"), ButtonKind.LINK)
        self.add_source_button.clicked.connect(self._add_source_row)
        for _ in range(DEFAULT_SOURCES):
            self._add_source_row()
        add_bar = QHBoxLayout()
        add_bar.setContentsMargins(SIZE["row_pad"], SIZE["section_gap"], 0, 0)
        add_bar.addWidget(self.add_source_button)
        add_bar.addStretch(1)
        merge.addLayout(add_bar)
        self.merge_rows["name"] = StepRow(
            2, tr("合併後名稱"), kind="text", placeholder=tr("例：Mix_12S")
        )
        self.merge_rows["output"] = StepRow(None, tr("輸出資料夾"), kind="path")
        self.merge_out_header = self._card(
            merge, tr("名稱與輸出資料夾"), ("name", "output"), self.merge_rows
        )
        form.addWidget(self.merge_view)

        # 將要做什麼
        self._gap(form)
        self.plan_header = SectionHeader(tr("將要做什麼"), "db-plan")
        form.addWidget(self.plan_header)
        form.addSpacing(SIZE["section_gap"])
        self.plan = RunSummary()
        form.addWidget(self.plan)
        form.addStretch(1)
        self.plan_header.hide()
        self.plan.hide()
        self._wire_rows(self.build_rows)
        self._wire_rows({k: r for k, r in self.merge_rows.items() if not k.startswith("source")})

    def _sequences_card(self, layout: QVBoxLayout) -> SectionHeader:
        """「序列與物種對照」: 預設只有 FASTA 與 accession2taxid; 自己定序的序列 (序列對照表) 收在入口後面

        入口 (文字連結) 在面板下方; 展開後依序是三行說明與對照表那一列。欄位有值、有錯誤或建庫時
        發現對不到 taxid 的序列時自動展開 (見 _sync_own_sequences); 右側的「範例檔」開啟範例資料夾。
        """
        header = self._section(layout, tr("序列與物種對照"), "db-sequences")
        card = GroupCard()
        for key in ("fasta", "accession2taxid"):
            card.add_row(self.build_rows[key])
        layout.addWidget(card)

        self.own_toggle = Button(tr(OWN_OPEN_TEXT), ButtonKind.LINK)
        self.own_toggle.clicked.connect(self._toggle_own_sequences)
        self.examples_button = Button(tr("範例檔"), ButtonKind.LINK)
        self.examples_button.clicked.connect(self._open_examples)
        bar = QHBoxLayout()
        bar.setContentsMargins(SIZE["row_pad"], SIZE["section_gap"], SIZE["row_pad"], 0)
        bar.addWidget(self.own_toggle)
        bar.addStretch(1)
        bar.addWidget(self.examples_button)
        layout.addLayout(bar)

        self.own_box = QWidget()
        own = QVBoxLayout(self.own_box)
        own.setContentsMargins(0, 0, 0, 0)
        own.setSpacing(0)
        self._gap(own)
        self.own_header = self._section(own, tr("自己定序的序列"), "db-own-sequences")
        self.own_note = label(tr(OWN_NOTE_TEXT), "meta", wrap=True)
        self.own_note.setContentsMargins(SIZE["row_pad"], 0, SIZE["row_pad"], 0)
        own.addWidget(self.own_note)
        own.addSpacing(SIZE["section_gap"])
        table_card = GroupCard()
        table_card.add_row(self.build_rows["seq_table"])
        own.addWidget(table_card)
        self.own_box.hide()
        layout.addWidget(self.own_box)
        self._own_open = False
        return header

    def _card(
        self,
        layout: QVBoxLayout,
        title: str,
        keys: tuple[str, ...],
        rows: dict[str, StepRow] | None = None,
        help_id: str | None = None,
    ) -> SectionHeader:
        """一個區段: 標題列 + 面板 (列在 rows 裡); 區段之間留 block_gap"""
        table = rows if rows is not None else self.build_rows
        if layout.count() > 0:
            self._gap(layout)
        header = self._section(layout, title, help_id)
        card = GroupCard()
        for key in keys:
            card.add_row(table[key])
        layout.addWidget(card)
        return header

    def _add_source_row(self) -> None:
        index = len([k for k in self.merge_rows if k.startswith("source")]) + 1
        if index > MAX_SOURCES:
            return
        key = f"source{index}"
        row = StepRow(
            1 if index == 1 else None, tr("來源 BLAST 資料庫 {number}", number=index), kind="file"
        )
        self.merge_rows[key] = row
        self.sources_card.add_row(row)
        self._wire_rows({key: row})
        row.set_compact(self._compact)
        self.add_source_button.setVisible(index < MAX_SOURCES)
        if self.isVisible():
            self._refresh()

    def _wire_rows(self, rows: dict[str, StepRow]) -> None:
        for key, row in rows.items():
            row.setAcceptDrops(True)
            row.committed.connect(lambda _text: self._on_edited())
            if row.browse_button is not None:
                row.browse_clicked.connect(lambda k=key, r=row: self._browse(k, r))

    # --- 建構: 執行中與結果 ---

    def _build_run_view(self, outer: QVBoxLayout) -> None:
        self.run_view = QWidget()
        run = QVBoxLayout(self.run_view)
        run.setContentsMargins(0, SIZE["block_gap"], 0, SIZE["block_gap"])
        run.setSpacing(0)
        self.progress = ProgressPanel()
        self.progress.set_per_sample(False)
        run.addWidget(self.progress)
        self._gap(run)
        run.addWidget(SectionHeader(tr("這次的設定")))
        run.addSpacing(SIZE["section_gap"])
        self.run_summary = RunSummary()
        run.addWidget(self.run_summary)
        run.addStretch(1)
        self.run_view.hide()
        outer.addWidget(self.run_view)

    def _build_result_view(self, outer: QVBoxLayout) -> None:
        self.result_view = QWidget()
        result = QVBoxLayout(self.result_view)
        result.setContentsMargins(0, SIZE["block_gap"], 0, SIZE["block_gap"])
        result.setSpacing(0)
        self.result_header = SectionHeader(tr("結果"))
        result.addWidget(self.result_header)
        result.addSpacing(SIZE["section_gap"])
        self.result_card = RunSummary()
        result.addWidget(self.result_card)
        self.failure_banner = Banner("error", tr("失敗"), dismissible=False)
        self.failure_banner.hide()
        result.addWidget(self.failure_banner)
        buttons = QHBoxLayout()
        buttons.setContentsMargins(0, SIZE["block_gap"] // 2, 0, 0)
        buttons.setSpacing(tokens.SPACE["sm"])
        self.open_folder_button = Button(tr("開啟輸出資料夾"), ButtonKind.SECONDARY, "folder")
        self.open_record_button = Button(tr("開啟紀錄檔"), ButtonKind.GHOST, "log")
        self.open_report_button = Button(tr("開啟多重 taxid 報告"), ButtonKind.GHOST, "table")
        for button in (self.open_folder_button, self.open_record_button, self.open_report_button):
            buttons.addWidget(button)
        buttons.addStretch(1)
        result.addLayout(buttons)
        self.result_note = label("", "meta", wrap=True)
        self.result_note.setContentsMargins(0, SIZE["block_gap"] // 2, 0, 0)
        result.addWidget(self.result_note)
        result.addStretch(1)
        self.open_folder_button.clicked.connect(lambda: self._open_result("folder"))
        self.open_record_button.clicked.connect(lambda: self._open_result("record"))
        self.open_report_button.clicked.connect(lambda: self._open_result("report"))
        self.result_view.hide()
        outer.addWidget(self.result_view)

    # --- 頁面介面 (page_base) ---

    def mode_title(self) -> str:
        return tr("BLAST 資料庫")

    def tabs(self) -> list[TabSpec]:
        return [TabSpec(TAB_DATABASE, tr("建立與合併"))]

    def current_tab(self) -> str:
        return TAB_DATABASE

    def set_current_tab(self, key: str) -> None:
        """只有一個分頁, 不需切換"""

    def header_fact(self) -> str:
        if self._running:
            return tr("已執行 {time}", time=format_elapsed(self._now() - self._started))
        return ""

    def content_width(self) -> int:
        return SIZE["col_form"]

    def bottom_bar(self) -> QWidget:
        return self.action

    def set_compact(self, compact: bool) -> None:
        self._compact = compact
        gap = SIZE["block_gap_compact" if compact else "block_gap"]
        for item in self._gaps:
            item.changeSize(0, gap, QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Fixed)
        for view in (self.form_view, self.run_view, self.result_view):
            layout = view.layout()
            if layout is not None:
                layout.setContentsMargins(0, gap, 0, gap)
                layout.invalidate()
        for row in [*self.build_rows.values(), *self.merge_rows.values()]:
            row.set_compact(compact)
        self.run_summary.set_compact(compact)
        # 結果與「將要做什麼」不收成一列: 這是使用者要讀的內容, 不是重複的設定 (頁面本來就能捲動)
        self.updateGeometry()

    def show_toast(self, text: str) -> None:
        self.action.show_toast(text)

    def is_running(self) -> bool:
        return self._running

    def request_stop(self) -> None:
        if self._running:
            self.cancel_run()

    def on_other_mode_running(self, mode_title: str | None) -> None:
        self._other_title = mode_title
        self._refresh_action()

    def on_ref_changed(self) -> None:
        """資料庫頁不用中文名對照表"""

    def closeEvent(self, event: QCloseEvent) -> None:
        self._cancel_prepare()
        super().closeEvent(event)

    # --- 操作切換與欄位 ---

    def _rows(self) -> dict[str, StepRow]:
        return self.build_rows if self._op == DB_BUILD else self.merge_rows

    def set_op(self, op: str) -> None:
        """切換「建立資料庫」或「合併資料庫」 (程式與測試用; 使用者點分段控制)"""
        self._set_op(op)

    @property
    def op(self) -> str:
        return self._op

    def _set_op(self, op: str) -> None:
        if self._running:
            return
        self._op = op
        self.build_view.setVisible(op == DB_BUILD)
        self.merge_view.setVisible(op == DB_MERGE)
        for key, segment in self.segments.items():
            segment.setChecked(key == op)
        self._view = "form"
        self._sync_views()
        self._on_edited()
        self.tabs_changed.emit()

    def text_of(self, key: str) -> str:
        field = self._rows()[key].path_field
        return field.path() if field is not None else ""

    def fill(self, op: str, **values: str) -> None:
        """程式填值 (預覽、測試、驗證用): 設定欄位並立即開始檢查; 來源用 source1、source2 …"""
        self._set_op(op)
        wanted = max(
            (int(k.removeprefix("source")) for k in values if k.startswith("source")), default=0
        )
        while (
            op == DB_MERGE and len([k for k in self.merge_rows if k.startswith("source")]) < wanted
        ):
            self._add_source_row()
        rows = self._rows()
        for key, text in values.items():
            field = rows[key].path_field
            assert field is not None
            field.set_path(text)
        self._on_edited()

    def _browse(self, key: str, row: StepRow) -> None:
        if key == "output":
            chosen = row.browse_folder(tr("選擇輸出資料夾"))
        else:
            title, kind, patterns = BROWSE["source" if key.startswith("source") else key]
            name_filter = "{} ({});;{} (*)".format(tr(kind), patterns, tr("所有檔案"))
            chosen = row.browse_file(tr(title), name_filter)
        if chosen and row.path_field is not None:
            row.path_field.set_path(chosen)
            self._on_edited()

    def _on_edited(self) -> None:
        """任何欄位有動: 丟掉舊的檢查結果與保留的訊息, 稍後重新檢查"""
        self._cancel_prepare()
        self._allow_overwrite = False
        self._start_when_prepared = False
        self._sticky = None
        self._problems = ()
        self._general_error = ""
        self._ok = self._path_feedbacks()
        self.plan_header.hide()
        self.plan.hide()
        self._refresh()
        if self._running or self._view != "form":
            return
        if self._missing() or self._ok:
            return
        self._debounce.start()

    def _path_feedbacks(self) -> dict[str, Feedback]:
        """欄位送出時就能判斷的路徑問題 (列代號 → 錯誤回饋): 不必等其他欄位填完, 也不必等背景檢查

        BLAST 工具讀不到的路徑 (Windows 上含中文) 與後端 prepare_* 用同一個函式 (path_utils.blast_path_problem),
        所以前端看到的原因就是按開始時後端會擋的原因。建庫與合併的輸出資料夾要檢查;
        FASTA 與合併的來源不必 (見 blast_path_problem 的說明)。
        """
        text = self.text_of("output")
        found = blast_path_problem(Path(text), tr("輸出資料夾")) if text else None
        if found is None:
            return {}
        return {"output": path_problem_feedback(found)}

    # --- 缺什麼 ---

    def _filled_sources(self) -> list[tuple[str, str]]:
        filled: list[tuple[str, str]] = []
        for key, row in self.merge_rows.items():
            if key.startswith("source") and row.path_field is not None and row.path_field.path():
                filled.append((key, row.path_field.path()))
        return filled

    def _missing(self) -> list[str]:
        """必填欄位中還沒填的欄位代號 (空白才算; 有錯的不算缺)"""
        if self._op == DB_BUILD:
            return [k for k in self._build_required() if not self.text_of(k)]
        missing = []
        if len(self._filled_sources()) < DEFAULT_SOURCES:
            missing.append("sources")
        missing += [k for k in ("name", "output") if not self.text_of(k)]
        return missing

    def _build_required(self) -> tuple[str, ...]:
        """建庫的必填欄位 (依「還缺」的列出順序); 選了序列對照表時 accession2taxid 不算必填"""
        if self.text_of(ACCESSION_OPTIONAL_WITH):
            return tuple(k for k in BUILD_REQUIRED if k != "accession2taxid")
        return BUILD_REQUIRED

    def _missing_names(self, missing: list[str]) -> list[str]:
        names = {
            "fasta": tr("序列 FASTA"),
            "accession2taxid": "accession2taxid",
            "taxdb": "taxdb",
            "title": tr("BLAST 資料庫名稱"),
            "output": tr("輸出資料夾"),
            "sources": tr("來源 BLAST 資料庫"),
            "name": tr("合併後名稱"),
        }
        return [names[k] for k in missing]

    # --- 背景檢查 ---

    def _build_request(self) -> BuildRequest | None:
        if self._missing():
            return None
        table, accession = self.text_of("seq_table"), self.text_of("accession2taxid")
        return BuildRequest(
            fasta=Path(self.text_of("fasta")),
            accession2taxid=Path(accession) if accession else None,
            taxdb=Path(self.text_of("taxdb")),
            title=self.text_of("title"),
            output_dir=Path(self.text_of("output")),
            seq_table=Path(table) if table else None,
            allow_overwrite=self._allow_overwrite,
        )

    def _merge_request(self) -> MergeRequest | None:
        """來源列先在本機判斷 (路徑層級); 有錯就顯示在該列並回傳 None"""
        if self._missing():
            return None
        sources: list[DatabaseSource] = []
        errors: dict[str, str] = {}
        for key, text in self._filled_sources():
            parsed = parse_source(text)
            if isinstance(parsed, str):
                errors[key] = parsed
            else:
                sources.append(parsed)
        if errors:
            for key, reason in errors.items():
                self._ok[key] = Feedback(FeedbackKind.ERROR, reason)
            self._refresh()
            return None
        return MergeRequest(
            sources=tuple(sources),
            name=self.text_of("name"),
            output_dir=Path(self.text_of("output")),
            allow_overwrite=self._allow_overwrite,
        )

    def _start_prepare(self) -> None:
        """依目前欄位在背景檢查 (舊的檢查先取消); 通過後 _on_prepared 顯示摘要"""
        if self._running or self._view != "form":
            return
        request = self._build_request() if self._op == DB_BUILD else self._merge_request()
        if request is None:
            return
        self._cancel_prepare()
        self._token += 1
        token, op = self._token, self._op
        cancel = threading.Event()
        self._prepare_cancel = cancel
        self._preparing = True
        self._refresh_action()
        threading.Thread(
            target=self._prepare_worker, args=(token, op, request, cancel), daemon=True
        ).start()
        self._publish()

    def _prepare_worker(
        self, token: int, op: str, request: object, cancel: threading.Event
    ) -> None:
        outcome = _Outcome(token, op, request)
        try:
            if op == DB_BUILD:
                run: object = prepare_build(cast("BuildRequest", request), cancel=cancel)
            else:
                run = prepare_merge(cast("MergeRequest", request))
            outcome = replace(outcome, run=run)
        except TaskCancelled:
            return
        except DatabasePreflightError as error:
            outcome = replace(outcome, error=error)
        except Exception as error:
            logger.exception(tr("BLAST 資料庫檢查發生未預期的錯誤"))
            outcome = replace(outcome, failure=error)
        try:
            self._signals.prepared.emit(outcome)
        except RuntimeError:  # 頁面已銷毀
            self._discard(outcome.run)

    @staticmethod
    def _discard(run: object | None) -> None:
        """不執行的檢查結果要清掉 (建庫的 taxdb 暫存)"""
        discard = getattr(run, "discard", None)
        if callable(discard):
            discard()

    def _cancel_prepare(self) -> None:
        self._debounce.stop()
        if self._prepare_cancel is not None:
            self._prepare_cancel.set()
            self._prepare_cancel = None
        self._token += 1  # 在途的結果一律過期
        self._preparing = False
        self._discard(self._prepared)
        self._prepared = None

    @Slot(object)
    def _on_prepared(self, payload: object) -> None:
        outcome = cast("_Outcome", payload)
        if outcome.token != self._token or self._running:
            self._discard(outcome.run)  # 過期: 欄位在檢查期間又改了
            return
        self._preparing = False
        self._prepare_cancel = None
        if outcome.failure is not None:
            self._general_error = describe_error(outcome.failure)
        elif outcome.error is not None:
            self._apply_problems(outcome.error)
        else:
            self._prepared = cast("BuildRun | MergeRun", outcome.run)
            self._apply_summary(self._prepared)
        if self._start_when_prepared:
            self._start_when_prepared = False
            if self._prepared is not None:
                self._begin(self._prepared)
                return
        self._refresh()

    # --- 檢查結果顯示 ---

    def _row_key(self, field: str, problem: FieldProblem | None = None) -> str:
        """後端欄位代號 → 列代號 (來源問題依訊息裡的來源名稱找列, 找不到放第一列)"""
        mapping = {"title": "title", "name": "name", "output": "output"}
        if field in mapping:
            return mapping[field]
        if field == "sources":
            text = problem.message + "\n".join(problem.items) if problem else ""
            for key, value in self._filled_sources():
                parsed = parse_source(value)
                name = (
                    VOLUME_RE.sub("", Path(value).stem) if isinstance(parsed, str) else parsed.name
                )
                if name in text:
                    return key
            filled = self._filled_sources()
            return filled[0][0] if filled else "source1"
        return field

    def _apply_problems(self, error: DatabasePreflightError) -> None:
        self._problems = error.problems
        for problem in error.problems:
            if problem.field == "tools":
                self._general_error = problem.message
                continue
            self._ok[self._row_key(problem.field, problem)] = problem_feedback(problem)

    def _apply_summary(self, run: BuildRun | MergeRun) -> None:
        summary = run.summary
        if isinstance(summary, BuildSummary):
            self._apply_build_summary(summary)
        else:
            self._apply_merge_summary(cast("MergeSummary", summary))

    def apply_build_summary(self, summary: BuildSummary) -> None:
        """顯示檢查通過的建庫摘要 (預覽用; 一般流程由背景檢查呼叫)"""
        self._apply_build_summary(summary)
        self._refresh()

    def apply_merge_summary(self, summary: MergeSummary) -> None:
        self._apply_merge_summary(summary)
        self._refresh()

    def _apply_build_summary(self, s: BuildSummary) -> None:
        ok = FeedbackKind.OK
        self._ok["fasta"] = Feedback(ok, tr("{count} 條序列", count=count_text(s.fasta_sequences)))
        if s.accession2taxid_path is not None:
            self._ok["accession2taxid"] = Feedback(
                ok,
                tr(
                    "將讀取 {name}（{size}）",
                    name=s.accession2taxid_path.name,
                    size=format_size(s.accession2taxid_bytes),
                ),
            )
        elif not self.text_of("accession2taxid"):
            self._ok["accession2taxid"] = Feedback(
                FeedbackKind.MUTED, tr("不需要：序列都由序列對照表指定")
            )
        if s.table_entries:
            rows = tuple(
                (e.seq_id, e.taxid, e.name if e.name is not None else tr("taxdb 查不到"))
                for e in s.table_entries
            )
            note = (
                tr("第 1 列（{header}）視為標題列，已略過", header=join_items(s.table_header))
                if s.table_header
                else ""
            )
            self._ok["seq_table"] = Feedback(
                ok,
                tr("{count} 條序列由序列對照表指定", count=len(s.table_entries)),
                rows,
                (tr("序列編號"), "taxid", tr("學名（taxdb 反查，請確認）")),
                tr("確認學名"),
                note,
            )
        self._ok["taxdb"] = Feedback(ok, tr("可讀取"))
        self._ok["title"] = Feedback(ok, tr("名稱可用"))
        files = tuple((name,) for name in s.planned_files)
        text = tr("將產生 {count} 個檔案", count=len(files))
        if s.will_overwrite:
            text = tr(
                "將覆蓋 {count} 個既有檔案，產生 {total} 個檔案",
                count=len(s.will_overwrite),
                total=len(files),
            )
        self._ok["output"] = Feedback(
            FeedbackKind.WARNING if s.will_overwrite else ok, text, files, (), tr("查看清單")
        )
        items = [
            (tr("序列"), tr("{count} 條", count=count_text(s.fasta_sequences))),
            (tr("taxid 來源"), self._taxid_source_text(s.from_table, s.from_accession)),
        ]
        if s.multi_header_sequences:
            items.append(
                (
                    tr("多重 accession 標頭"),
                    tr(
                        "{count} 條（只留一個，另寫報告）",
                        count=count_text(s.multi_header_sequences),
                    ),
                )
            )
        items.append((tr("磁碟空間"), self._space_text(s.estimated_bytes, s.free_bytes)))
        self._show_plan(items)

    def _apply_merge_summary(self, s: MergeSummary) -> None:
        for (key, _text), info in zip(self._filled_sources(), s.sources, strict=False):
            kind = tr("別名庫") if info.kind == "combined" else tr("資料庫")
            self._ok[key] = Feedback(
                FeedbackKind.OK,
                tr(
                    "{kind} {name} · {count} 個檔案，{size}",
                    kind=kind,
                    name=info.name,
                    count=len(info.files),
                    size=format_size(info.total_bytes),
                ),
            )
        self._ok["name"] = Feedback(FeedbackKind.OK, tr("名稱可用"))
        files = tuple((name,) for name in s.planned_files)
        # planned_files 是別名檔與紀錄檔 (與下方「要複製的檔案」是不同的檔案), 寫出名稱而不只是個數
        if s.will_overwrite:
            text = tr("將覆蓋既有的別名檔，並新增紀錄檔")
        else:
            text = tr("將新增別名檔與紀錄檔")
        self._ok["output"] = Feedback(
            FeedbackKind.WARNING if s.will_overwrite else FeedbackKind.OK,
            text,
            files,
            (),
            tr("查看清單"),
        )
        copy = (
            tr("{count} 個檔案，{size}", count=s.copy_files, size=format_size(s.copy_bytes))
            if s.copy_files
            else tr("不需要（來源都在輸出資料夾）")
        )
        items = [
            (tr("來源"), join_items(info.name for info in s.sources)),
            (tr("要複製到輸出資料夾"), copy),
        ]
        if s.taxdb_copied_from is not None:
            items.append((tr("taxdb"), tr("從 {path} 複製", path=s.taxdb_copied_from)))
        items.append((tr("磁碟空間"), self._space_text(s.copy_bytes, s.free_bytes)))
        self._show_plan(items)

    @staticmethod
    def _taxid_source_text(from_table: int, from_accession: int) -> str:
        """taxid 的來源條數; 沒用對照表 (0 條) 時不提對照表, 免得沒碰過它的人看不懂"""
        if from_table == 0:
            return tr("accession2taxid {accession} 條", accession=count_text(from_accession))
        return tr(
            "序列對照表 {table} 條 · accession2taxid {accession} 條",
            table=count_text(from_table),
            accession=count_text(from_accession),
        )

    @staticmethod
    def _space_text(need: int, free: int | None) -> str:
        if free is None:
            return tr("預估需要 {need}，可用空間查不到", need=format_size(need))
        return tr("預估需要 {need}，可用 {free}", need=format_size(need), free=format_size(free))

    def _show_plan(self, items: list[tuple[str, str]]) -> None:
        short = " · ".join(value for _label, value in items[:2])
        self.plan.set_items(items, short)
        self.plan_header.show()
        self.plan.show()

    # --- 欄位列的回饋與編號圓 ---

    def _feedback_for(self, key: str) -> Feedback:
        if key in self._ok:
            return self._ok[key]
        hint = key
        if self._op == DB_MERGE:
            hint = (
                "source"
                if key.startswith("source")
                else ("merge_output" if key == "output" else key)
            )
        text = HINTS.get(hint, "")
        return Feedback(FeedbackKind.MUTED, tr(text)) if text else NO_FEEDBACK

    def _refresh(self) -> None:
        rows = self._rows()
        for key, row in rows.items():
            # 只有訊息與編號圓用錯誤色; 路徑欄不標紅 (路徑本身沒有錯, 紅色會把視線帶離訊息)
            row.set_feedback(self._feedback_for(key))
        self._sync_own_sequences()
        self._refresh_badges()
        self._refresh_action()
        self._reveal_plan_when_ready()
        self._publish()

    # --- 自己定序的序列 (序列對照表) 的展開區塊 ---

    def own_sequences_forced(self) -> bool:
        """區塊必須展開: 對照表欄有值、欄位有錯誤, 或建庫時發現對不到 taxid 的序列"""
        row = self.build_rows["seq_table"]
        field = row.path_field
        return (
            bool(field is not None and field.path())
            or row.feedback.kind is FeedbackKind.ERROR
            or any(p.code == "unmapped" for p in self._problems)
        )

    def own_sequences_open(self) -> bool:
        """區塊目前是否展開 (使用者點開, 或被迫展開)"""
        return self._own_open

    def set_own_sequences_open(self, show: bool) -> None:
        """程式與預覽用: 展開或收合 (被迫展開時收合無效, 與按鈕的行為一致)"""
        self._own_open = show or self.own_sequences_forced()
        self._sync_own_sequences()

    def _toggle_own_sequences(self) -> None:
        self.set_own_sequences_open(not self._own_open)

    def _sync_own_sequences(self) -> None:
        """依目前狀態顯示或收起區塊; 被迫展開時入口連結隱藏 (欄位正在用, 不提供收合), 用完清空後恢復"""
        forced = self.own_sequences_forced()
        if forced:
            self._own_open = True
        self.own_box.setVisible(self._own_open)
        self._fit_own_note()
        self.own_toggle.setVisible(not forced)
        self.own_toggle.setText(tr(OWN_CLOSE_TEXT if self._own_open else OWN_OPEN_TEXT))

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self._fit_own_note()

    def _fit_own_note(self) -> None:
        """展開區塊的三行說明固定成寬度算出的高度 (外層版面不做 height-for-width, 同 StepRow._fit_note)"""
        width = self.width()  # 標籤佔滿頁面寬, 左右內距在標籤自己的 contentsMargins 裡
        fit_wrapped_height(self.own_note, width)

    def _open_examples(self) -> None:
        try:
            open_with_default_app(get_database_examples_dir())
        except OSError as error:
            self.show_toast(tr("無法開啟：{error}", error=error))

    def _has_error(self, keys: tuple[str, ...]) -> bool:
        rows = self._rows()
        return any(k in rows and rows[k].feedback.kind is FeedbackKind.ERROR for k in keys)

    def _refresh_badges(self) -> None:
        rows = self._rows()
        if self._op == DB_BUILD:
            groups: dict[str, tuple[str, ...]] = BUILD_GROUPS
            required = self._build_required()
            needs = {key: tuple(k for k in keys if k in required) for key, keys in groups.items()}
        else:
            groups = {
                "source1": tuple(k for k in rows if k.startswith("source")),
                "name": ("name", "output"),
            }
            needs = {"source1": ("source1", "source2"), "name": ("name", "output")}
        assigned = False
        for key, keys in groups.items():
            done = all(self.text_of(k) for k in needs[key]) and not self._has_error(keys)
            if self._has_error(keys):
                state = BadgeState.ERROR
            elif done:
                state = BadgeState.DONE
            elif not assigned:
                state, assigned = BadgeState.NOW, True
            else:
                state = BadgeState.TODO
            rows[key].set_state(state)

    # --- 動作列 ---

    def _only_exists(self) -> bool:
        return bool(self._problems) and all(p.code == "exists" for p in self._problems)

    def is_ready(self) -> bool:
        """可以按開始: 檢查通過 (或只剩「要不要覆蓋」需要使用者決定), 沒有別的工作在跑"""
        if self._running or self._other_title is not None or TaskRunner.any_running():
            return False
        if self._view != "form" or self._preparing or self._general_error:
            return False
        return self._prepared is not None or self._only_exists()

    def _blocked_reason(self) -> list[tuple[str, str]] | None:
        if self._other_title is not None:
            return [("muted", tr("{mode} 分析進行中", mode=self._other_title))]
        if TaskRunner.any_running():
            return [("muted", tr("上一個工作停止中"))]
        if self._preparing:
            return self._checking_parts()
        if missing := self._missing():
            return [("muted", tr("還缺：{items}", items=join_items(self._missing_names(missing))))]
        if self._general_error:
            return [("error", _first_line(self._general_error))]
        bad = [p for p in self._problems if p.code != "exists"]
        if bad:
            return [("error", bad[0].title)]
        if any(f.kind is FeedbackKind.ERROR for f in self._ok.values()):
            first = next(f for f in self._ok.values() if f.kind is FeedbackKind.ERROR)
            return [("error", first.text)]
        if self._prepared is None and not self._only_exists():
            return self._checking_parts()
        return None

    @staticmethod
    def _checking_parts() -> list[tuple[str, str]]:
        return [("muted", tr("檢查中…"))]

    def _refresh_action(self) -> None:
        bar = self.action
        if self._running:
            return
        bar.start_button.setText(self._start_text())
        if self._view == "result":
            if self._failure:
                bar.set_state(
                    BarMode.READY, [("error", self._result_title())], "xcircle", tokens.ERROR
                )
            else:
                parts = [("strong", self._result_title()), ("muted", self._result_detail())]
                bar.set_state(BarMode.READY, parts, "check", tokens.SUCCESS)
            bar.start_button.setText(tr("回到設定"))
            return
        if TaskRunner.any_running():
            self._poll.start()
        else:
            self._poll.stop()
        blocked = self._blocked_reason()
        if self._sticky is not None:
            mode, parts, cancelled = self._sticky
            if blocked is None:
                bar.set_state(mode, parts, "info", tokens.TEXT_FAINT)
                return
            if cancelled and blocked == self._checking_parts():
                # 取消後重新檢查期間: 「已取消」照舊顯示 (不可開始), 檢查完才換成可以開始
                bar.set_state(BarMode.BLOCKED, parts, "info", tokens.TEXT_FAINT)
                return
        if blocked is not None:
            bar.set_state(BarMode.BLOCKED, blocked)
            return
        bar.set_state(BarMode.READY, self._ready_parts(), "check", tokens.SUCCESS)

    def _start_text(self) -> str:
        return tr("開始建庫") if self._op == DB_BUILD else tr("開始合併")

    def _ready_parts(self) -> list[tuple[str, str]]:
        name = self.text_of("title" if self._op == DB_BUILD else "name")
        summary = self._prepared.summary if self._prepared is not None else None
        if isinstance(summary, BuildSummary):
            what = tr("{count} 條序列", count=count_text(summary.fasta_sequences))
        elif isinstance(summary, MergeSummary):
            what = (
                tr("複製 {size}", size=format_size(summary.copy_bytes))
                if summary.copy_files
                else tr("不需複製")
            )
        else:
            what = tr("需要你確認覆蓋")
        return [
            ("strong", tr("可以開始")),
            ("muted", tr("{what} {arrow} {name}", what=what, arrow=ARROW, name=name)),
        ]

    def _reveal_plan_when_ready(self) -> None:
        """由「不可開始」變成「可以開始」那一刻, 把「將要做什麼」捲進視野 (只捲一次, 之後不拉回來)

        正在輸入框打字時 (焦點在 QLineEdit) 延到它 editingFinished 再捲, 避免打字時畫面跳動。
        """
        ready = self.is_ready() and not self.plan.isHidden()
        was, self._plan_ready = self._plan_ready, ready
        if not ready or was:
            return
        focus = QApplication.focusWidget()
        if isinstance(focus, QLineEdit) and self.isAncestorOf(focus):
            focus.editingFinished.connect(
                self._scroll_to_plan, Qt.ConnectionType.SingleShotConnection
            )
            return
        QTimer.singleShot(0, self._scroll_to_plan)

    def _scroll_to_plan(self) -> None:
        if self.plan.isHidden() or self._view != "form":
            return
        parent = self.parentWidget()
        while parent is not None and not isinstance(parent, QScrollArea):
            parent = parent.parentWidget()
        if parent is None:
            return
        parent.ensureWidgetVisible(self.plan, 0, SIZE["block_gap"])
        parent.ensureWidgetVisible(self.plan_header, 0, SIZE["block_gap"])  # 放不下時以標題為準

    def _tab_chain(self) -> list[QWidget]:
        chain: list[QWidget] = list(self.segments.values())
        for key, row in self.build_rows.items():
            chain += row.focus_chain()
            if key == "accession2taxid":  # 入口與範例檔連結在這兩列之後、對照表那一列之前
                chain += [self.own_toggle, self.examples_button]
        for row in self.merge_rows.values():
            chain += row.focus_chain()
        chain.append(self.add_source_button)
        chain += self.action.focus_chain()
        return chain

    def setup_tab_order(self) -> None:
        chain = self._tab_chain()
        chain_tab_order(chain)
        self.tab_chain = chain

    # --- 開始 / 取消 ---

    def _start_if_ready(self) -> None:
        if self.is_ready() and self.isVisible():
            self._on_start_clicked()

    def _on_start_clicked(self) -> None:
        if self._view == "result":
            self.back_to_form()
            return
        if not self.is_ready():
            return
        self._sticky = None
        if self._prepared is None and self._only_exists():
            if not self.ask_overwrite():
                return
            self._allow_overwrite = True  # 重新檢查 (要把 allow_overwrite 帶進去) 後自動開始
            self._start_when_prepared = True
            self._problems = ()
            self._ok = {}
            self._start_prepare()
            return
        assert self._prepared is not None
        self._begin(self._prepared)

    def overwrite_names(self) -> list[str]:
        """已有同名資料庫時, 會被覆蓋的檔名 (後端 exists 問題的 items)"""
        return [item for p in self._problems if p.code == "exists" for item in p.items]

    def ask_overwrite(self) -> bool:
        """輸出資料夾已有同名資料庫: 用確認框問使用者 (唯一的對話框); 回傳 True 代表同意覆蓋"""
        names = self.overwrite_names()
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Warning)
        box.setWindowTitle(tr("已有同名的 BLAST 資料庫"))
        box.setText(
            tr(
                "輸出資料夾已有同名的 BLAST 資料庫，繼續會覆蓋 {count} 個檔案：{names}",
                count=len(names),
                names=join_items(names[:5]) + ("…" if len(names) > 5 else ""),
            )
        )
        keep = box.addButton(tr("不覆蓋"), QMessageBox.ButtonRole.RejectRole)
        replace_button = box.addButton(tr("覆蓋"), QMessageBox.ButtonRole.DestructiveRole)
        box.setDefaultButton(keep)
        box.setEscapeButton(keep)
        box.exec()
        return box.clickedButton() is replace_button

    def back_to_form(self) -> None:
        """結果畫面回到設定 (欄位保留, 重新檢查)"""
        self._view = "form"
        self._result = None
        self._sync_views()
        self._on_edited()
        self.tabs_changed.emit()

    def set_run_steps(self, op: str) -> None:
        """進度面板換成這個操作的步驟與流程說明「?」(開始與預覽畫面共用)"""
        build = op == DB_BUILD
        steps = STEP_LABELS_BUILD if build else STEP_LABELS_MERGE
        self._run_op = op
        self._run_steps = steps
        self.progress.set_help("db-build-flow" if build else "db-merge-flow")
        self.progress.set_steps([(letter, tr(short)) for letter, short, _full in steps])

    def _begin(self, run: BuildRun | MergeRun) -> None:
        self.set_run_steps(self._op)
        self._prepared = None  # run() 會自己清暫存; 之後要重新檢查才有新的 run
        self._token += 1
        now = self._now()
        self._started, self._last_progress = now, now
        self._step, self._fraction, self._text = 0, None, ""
        self._cancel_requested_at = None
        self._running = True
        self._poll.stop()
        self.run_summary.set_items(*self._run_summary_items())
        self._view = "run"
        self._update_running()
        self._sync_views()
        self._clock.start()
        runner = TaskRunner()  # 不給 parent: 視窗關閉後背景執行緒仍可能送訊號
        self._runner = runner
        runner.progress.connect(self._on_progress)
        runner.done.connect(self._on_done)
        runner.failed.connect(self._on_failed)
        runner.cancelled.connect(self._on_cancelled)
        self.running_changed.emit(True)
        self.progress_changed.emit(None)
        self.tabs_changed.emit()
        self._publish()
        runner.start(cast("Callable[..., object]", run.run))

    def _run_summary_items(self) -> tuple[list[tuple[str, str]], str]:
        output = self.text_of("output")
        if self._run_op == DB_BUILD:
            items = [
                (tr("序列 FASTA"), Path(self.text_of("fasta")).name),
                (tr("BLAST 資料庫名稱"), self.text_of("title")),
                (tr("輸出"), output),
            ]
        else:
            items = [
                (tr("來源"), join_items(Path(t).name for _k, t in self._filled_sources())),
                (tr("合併後名稱"), self.text_of("name")),
                (tr("輸出"), output),
            ]
        # 收合列只放前兩項 (輸出資料夾名稱常與資料庫名稱相同, 全放會重複)
        return items, " · ".join(value for _label, value in items[:2])

    def cancel_run(self) -> None:
        """按下取消: 後端在讀寫的區塊之間檢查, 已建立的檔案會清掉"""
        if not self._running or self._runner is None or self._cancel_requested_at is not None:
            return
        self._cancel_requested_at = self._now()
        self._runner.cancel()
        self._update_running()
        self._publish()

    def _step_name(self, index: int) -> str:
        """第 index 步 (從 0 起算) 的完整名稱: 進度列標題與失敗訊息共用"""
        steps = self._run_steps
        return tr(steps[min(max(index, 0), len(steps) - 1)][2])

    def _step_title(self, index: int) -> str:
        steps = self._run_steps
        letter = steps[min(max(index, 0), len(steps) - 1)][0]
        return tr("{letter} · {name}", letter=letter, name=self._step_name(index))

    def _update_running(self) -> None:
        total = len(self._run_steps)
        cancelling = self._cancel_requested_at is not None
        meta = (
            tr("取消中，等這一步跑完")
            if cancelling
            else tr("第 {step}/{total} 步", step=self._step + 1, total=total)
        )
        self.progress.set_state(
            self._step_title(self._step),
            meta,
            self._step,
            MilestoneState.CANCEL if cancelling else MilestoneState.RUN,
            None,
        )
        if cancelling:
            self.action.set_state(
                BarMode.CANCELLING,
                [("strong", tr("取消中")), ("muted", tr("這一步結束後停下，並清掉這次產生的檔案"))],
            )
        else:
            where = self._text or tr("第 {step}/{total} 步", step=self._step + 1, total=total)
            text = (
                tr("建庫中 · {where}", where=where)
                if self._run_op == DB_BUILD
                else tr("合併中 · {where}", where=where)
            )
            self.action.set_state(BarMode.RUNNING, [("muted", text)])

    def _on_progress(self, text: str, fraction: object) -> None:
        if not self._running:
            return
        self._last_progress = self._now()
        self._text = text
        if isinstance(fraction, int | float):
            self._fraction = float(fraction)
            starts = BUILD_STEP_STARTS if self._run_op == DB_BUILD else MERGE_STEP_STARTS
            self._step = step_for_fraction(self._fraction, starts)
        self._update_running()
        self.progress_changed.emit(self._fraction)
        self._publish()

    def _tick(self) -> None:
        if self._running:
            self._publish()

    def _end_run(self) -> float:
        elapsed = self._now() - self._started
        self._running = False
        self._runner = None
        self._clock.stop()
        self.progress.set_state("", "", 0, MilestoneState.IDLE, None)
        return elapsed

    def _finish(self, notify: bool) -> None:
        self._sync_views()
        self.running_changed.emit(False)
        self.tabs_changed.emit()
        self.finished.emit(notify)
        self._refresh_action()
        self._publish()

    def _on_done(self, result: object) -> None:
        self._end_run()
        self._result = result
        self._failure = ""
        self._view = "result"
        self._show_result(result)
        self._finish(True)

    def _on_failed(self, error: object) -> None:
        self._end_run()
        if isinstance(error, DatabasePreflightError):
            # 執行時才查得到的問題 (對不到 taxid 的序列): 回到設定, 錯誤寫在欄位下方
            self._view = "form"
            self._sync_views()
            self._cancel_prepare()
            self._allow_overwrite = False
            self._ok = {}
            self._apply_problems(error)
            self._sticky = (BarMode.BLOCKED, [("error", error.title)], False)
            self._refresh()
            self._finish(True)
            return
        if isinstance(error, DatabaseJobError):
            message = str(error).strip()  # 後端已寫好步驟、輸入與原始錯誤 (多行)
            cause = error.__cause__
            reason = _first_line(describe_error(cause) if cause is not None else message)
        else:
            message = describe_error(error) if isinstance(error, BaseException) else str(error)
            reason = _first_line(message)
        self._failure = message
        # 橫幅一行: 在哪一步失敗 (步驟名與進度列同一份常數) 加原始錯誤的第一行; 完整內容在「詳細」
        self._failure_summary = tr(
            "在「{step}」失敗：{reason}", step=self._step_name(self._step), reason=reason
        )
        self._failure_title = tr("建庫失敗") if self._run_op == DB_BUILD else tr("合併失敗")
        self._result = None
        self._view = "result"
        self._show_result(None)
        self._finish(True)

    def _on_cancelled(self) -> None:
        elapsed = self._end_run()
        self._view = "form"
        self._sticky = (
            BarMode.CANCELLED,
            [
                ("strong", tr("已取消")),
                ("muted", tr("已執行 {time}", time=format_elapsed(elapsed))),
            ],
            True,
        )
        self._sync_views()
        self._finish(False)
        self._reprepare_keep_sticky()

    def _reprepare_keep_sticky(self) -> None:
        """取消後原本的檢查結果已被 run() 用掉, 重新檢查才有新的可開始狀態 (保留「已取消」訊息)"""
        self._cancel_prepare()
        self._allow_overwrite = False
        self._problems = ()
        self._ok = {}
        self._general_error = ""
        self.plan_header.hide()
        self.plan.hide()
        self._refresh()
        if not self._missing():
            self._debounce.start()

    # --- 結果 ---

    def _result_title(self) -> str:
        return tr("完成") if not self._failure else self._failure_title

    def _result_detail(self) -> str:
        result = self._result
        if isinstance(result, BuildResult):
            return tr(
                "{count} 條序列 {arrow} {name}",
                count=count_text(result.sequences),
                arrow=ARROW,
                name=result.database_name,
            )
        if isinstance(result, MergeResult):
            # 與建庫同型「數量 → 產物」; 讀不到序列數 (None) 時改寫來源數, 不湊 0
            if result.sequences is not None:
                return tr(
                    "{count} 條序列 {arrow} {name}",
                    count=count_text(result.sequences),
                    arrow=ARROW,
                    name=result.name,
                )
            return tr(
                "{count} 個來源 {arrow} {name}",
                count=len(result.members),
                arrow=ARROW,
                name=result.name,
            )
        return ""

    def _show_result(self, result: object | None) -> None:
        self.failure_banner.hide()
        self.result_note.setText("")
        for button in (self.open_folder_button, self.open_record_button, self.open_report_button):
            button.setVisible(result is not None)
        if isinstance(result, BuildResult):
            items = [
                (tr("序列數"), count_text(result.sequences)),
                (tr("來源"), self._taxid_source_text(result.from_table, result.from_accession)),
                (tr("不同的 taxid 數"), self._taxid_text(result)),
                (tr("多重 taxid 的序列"), self._multi_text(result)),
                (tr("紀錄檔"), result.record_file.name),
                (tr("輸出資料夾"), str(result.output_dir)),
            ]
            self.open_report_button.setVisible(result.multi_taxid_report is not None)
            self.result_card.set_items(items, " · ".join(v for _l, v in items[:2]))
        elif isinstance(result, MergeResult):
            members = join_items(result.members)
            copied = (
                tr(
                    "{count} 個檔案，{size}",
                    count=len(result.copied_files),
                    size=format_size(result.copied_bytes),
                )
                if result.copied_files
                else tr("沒有複製")
            )
            items = [
                (tr("合併後名稱"), result.selector),
                (
                    tr("序列數"),
                    count_text(result.sequences) if result.sequences is not None else tr("讀不到"),
                ),
                (tr("成員"), members),
                (tr("複製"), copied),
                (tr("紀錄檔"), result.record_file.name),
                (tr("輸出資料夾"), str(result.output_dir)),
            ]
            self.open_report_button.hide()
            self.result_card.set_items(items, " · ".join(v for _l, v in items[:2]))
            self.result_note.setText(
                tr(
                    "在 NGS 或 Sanger 的分析頁選擇這個資料夾，「使用的 BLAST 資料庫」會看到「{selector}」。",
                    selector=result.selector,
                )
            )
        else:
            self.result_header.title.setText(tr("失敗"))
            self.result_card.set_items([], "")
            self.result_card.hide()
            self._show_failure()
            return
        self.result_header.title.setText(tr("結果"))
        self.result_card.show()

    def _show_failure(self) -> None:
        old = self.failure_banner
        banner = Banner(
            "error",
            self._failure_title,
            self._failure,
            False,
            self._failure_summary,
            icon="xcircle",  # 與底欄的失敗圖示一致
        )
        layout = self.result_view.layout()
        assert isinstance(layout, QVBoxLayout)
        layout.replaceWidget(old, banner)
        old.deleteLater()
        self.failure_banner = banner
        banner.show()

    @staticmethod
    def _taxid_text(result: BuildResult) -> str:
        if result.taxid_without_name:
            return tr(
                "{count}（{missing} 個查不到學名）",
                count=result.taxid_count,
                missing=result.taxid_without_name,
            )
        return str(result.taxid_count)

    @staticmethod
    def _multi_text(result: BuildResult) -> str:
        if not result.multi_taxid_count:
            return "0"
        name = result.multi_taxid_report.name if result.multi_taxid_report else ""
        return tr("{count} 條（報告 {name}）", count=result.multi_taxid_count, name=name)

    def _open_result(self, which: str) -> None:
        result = self._result
        if not isinstance(result, BuildResult | MergeResult):
            return
        path: Path | None
        if which == "folder":
            path = result.output_dir
        elif which == "record":
            path = result.record_file
        else:
            path = result.multi_taxid_report if isinstance(result, BuildResult) else None
        if path is None:
            return
        try:
            open_with_default_app(path)
        except OSError as error:
            self.show_toast(tr("無法開啟：{error}", error=error))

    # --- 畫面切換與蝦虎 ---

    def _sync_views(self) -> None:
        self.form_view.setVisible(self._view == "form")
        self.run_view.setVisible(self._view == "run")
        self.result_view.setVisible(self._view == "result")

    def _db_required(self) -> int:
        return len(self._build_required() if self._op == DB_BUILD else MERGE_REQUIRED)

    def _unmapped_count(self) -> int:
        for problem in self._problems:
            if problem.code == "unmapped":
                return len(problem.items)
        return 0

    def say(self, avoid: str | None = None) -> Say:
        said = self._compute_say(avoid)
        self._held_say = said
        return said

    def _compute_say(self, avoid: str | None) -> Say:
        if self._running:
            now = self._now()
            cancelling = (
                now - self._cancel_requested_at if self._cancel_requested_at is not None else None
            )
            return fish_lines.pick_db_running(
                self._run_op, self._step, now - self._last_progress, cancelling
            )
        if self._view == "result":
            if self._failure:
                return fish_lines.pick_flow_error(held=self._held_say, avoid=avoid)
            sequences = getattr(self._result, "sequences", None)
            return fish_lines.pick_db_done(self._run_op, sequences)
        if self._sticky is not None and self._sticky[2]:
            return fish_lines.pick_db_cancelled()
        errors = bool(self._general_error) or any(
            f.kind is FeedbackKind.ERROR for f in self._ok.values()
        )
        return fish_lines.pick_db_form(
            self._op,
            self._missing(),
            self._db_required(),
            errors=errors or bool([p for p in self._problems if p.code != "exists"]),
            unmapped=self._unmapped_count(),
            held=self._held_say,
            avoid=avoid,
        )

    def on_companion_clicked(self) -> None:
        if self._running or self._last_say is None:
            return
        said = self.say(avoid=self._last_say.line_id)
        if said != self._last_say:
            self._last_say = said
            self.say_changed.emit()

    def _publish(self) -> None:
        said = self.say()
        if said != self._last_say:
            self._last_say = said
            self.say_changed.emit()
        fact = self.header_fact()
        if fact != self._last_fact:
            self._last_fact = fact
            self.header_changed.emit()
