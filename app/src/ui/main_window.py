"""主視窗: 側邊欄 + 工作區 (標頭、橫幅、可捲動內容、Log 面板、底部列)

Main window: sidebar and the work area (header, banners, scrolling content, log panel, bottom bar).

外殼負責啟動檢查橫幅、視窗位置記憶、語言切換、快捷鍵、執行中的標題與提醒、分析中關視窗的確認、
緊湊模式的判定; 頁面只透過 page_base.Shell 與它溝通 (介面定義與每個方法的時機見 page_base.py)。
工作區沒有獨立的狀態列: 提示顯示在頁面的底部列左側 (page.show_toast)。
"""

from collections.abc import Callable, Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import ClassVar

import pandas as pd
from PySide6.QtCore import (
    QEvent,
    QObject,
    QPoint,
    QPointF,
    QRect,
    QSize,
    Qt,
    QTimer,
    QVariantAnimation,
)
from PySide6.QtGui import (
    QCloseEvent,
    QColor,
    QGuiApplication,
    QKeySequence,
    QPainter,
    QPaintEvent,
    QPen,
    QResizeEvent,
    QShortcut,
    QShowEvent,
)
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QHBoxLayout,
    QLayout,
    QLayoutItem,
    QMainWindow,
    QMessageBox,
    QScrollArea,
    QSizePolicy,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from src.ui import icons, paint, theme, tokens
from src.ui.database_page import DatabasePage
from src.ui.doc_viewer import DocSource, DocViewer
from src.ui.fish_lines import notice_text
from src.ui.log_panel import LogPanel, QtLogHandler
from src.ui.ngs_page import NgsPage
from src.ui.page_base import (
    PRIMARY_MODES,
    AnalysisPageBase,
    RefStatus,
    classify_ref,
    mode_name,
)
from src.ui.rail import Rail
from src.ui.sanger_page import SangerPage
from src.ui.tokens import SIZE
from src.ui.widgets import Banner, PopupMenu
from src.ui.worker import TaskRunner
from src.utils import ui_state
from src.utils.excel_utils import ensure_supplement_file, read_reference_date
from src.utils.i18n import LANGUAGES, get_language, join_items, set_language, tr
from src.utils.logger_utils import get_logger
from src.utils.path_utils import (
    find_latest_ref_file,
    get_changelog_path,
    get_readme_path,
    get_ref_dir,
    get_user_ref_path,
    open_with_default_app,
)
from src.utils.tools import (
    AppVersion,
    ToolStatus,
    append_version,
    check_tools,
    format_diagnostics,
    format_outdated_warning,
    format_problems,
    get_app_version,
    get_version_number,
    get_window_title,
    load_registry,
)

logger = get_logger(__name__)

# 啟動後多久才做啟動檢查 (毫秒): 讓視窗先畫出來
STARTUP_CHECK_DELAY_MS = 200
# 關視窗後等背景工作結束的輪詢間隔 (毫秒)
SHUTDOWN_POLL_MS = 200
# 視窗標題列用來判斷「位置還在螢幕內」的點: 視窗水平中央、上緣下方這麼多像素
TITLEBAR_PROBE_Y = 10
# 啟動永遠進這個類型 (不還原上次停在哪)
DEFAULT_MODE = "ngs"
# 目前類型 → 切換入口的圖示 (NGS 頁顯示層析峰, 因為入口通往 Sanger; 反之亦然)
SWITCH_ICONS = {"ngs": "wave", "sanger": "dna", "database": "wave"}
# 主要入口的圖示 (側邊欄分頁之後的項目)
ENTRY_ICONS = {"ngs": "flask", "database": "database"}

# 版本選單的項目代碼
GUIDE_KEY = "guide"  # 說明視窗的兩份文件
CHANGELOG_KEY = "changelog"
DOC_WINDOW = "docs"  # _viewers 裡說明視窗的鍵 (只有一個視窗)
MENU_CHANGELOG = "changelog"
MENU_REPORT = "report"
MENU_LOG = "log"

# --- 啟動檢查 ---


@dataclass(frozen=True)
class StartupInfo:
    """啟動檢查的結果: 程式版本、工具狀態、啟動前自動下載的失敗訊息"""

    app_version: AppVersion
    tool_statuses: list[ToolStatus]
    download_errors: list[str]


def collect_startup_info(download_errors: Sequence[str] = ()) -> StartupInfo:
    """做啟動檢查 (程式是否最新、工具是否可用); 結果同時寫進 log

    這裡只收集不擋啟動 (離線時仍可用既有工具分析); 真正擋下分析的是各流程開始前的檢查。
    """
    app_version = get_app_version()
    logger.info(
        tr(
            "Trim2Sort 版本：{label} branch={branch} behind={behind} 本機修改={modified}",
            label=app_version.label,
            branch=app_version.branch,
            behind=app_version.behind,
            modified=list(app_version.modified_files),
        )
    )
    outdated = format_outdated_warning(app_version)
    if outdated:
        logger.warning(outdated)
    statuses = check_tools(load_registry().tools)
    return StartupInfo(app_version, statuses, list(download_errors))


@dataclass(frozen=True)
class BannerSpec:
    """要顯示的一個橫幅 (已翻譯); message 是標題後面的一句說明 (可為空)"""

    key: str
    kind: str
    title: str
    detail: str
    message: str = ""


def build_banner_specs(info: StartupInfo) -> list[BannerSpec]:
    """依啟動檢查結果決定橫幅; 沒有問題時回傳空清單"""
    specs: list[BannerSpec] = []
    outdated = format_outdated_warning(info.app_version)
    if outdated:
        specs.append(
            BannerSpec(
                "outdated", "warning", tr("程式不是最新版本"), outdated, notice_text("outdated")
            )
        )
    problems = format_problems(info.tool_statuses)
    download_text = "\n".join(info.download_errors)
    if problems:
        names = join_items(s.name for s in info.tool_statuses if not s.ok)
        detail = problems
        if download_text:
            detail += tr("\n\n自動下載失敗的原因：\n") + download_text
        specs.append(
            BannerSpec(
                "tools",
                "error",
                tr("工具檢查失敗：{names}", names=names),
                append_version(detail),
                notice_text("tools"),
            )
        )
    elif download_text:
        # 工具能執行但下載 / 更新失敗: 目前用的可能不是清單指定的版本, 不能因為「還跑得動」就不說
        detail = (
            tr("工具目前可以執行，但自動下載或更新沒有成功，使用中的版本可能與清單不同：\n\n")
            + download_text
        )
        specs.append(
            BannerSpec(
                "download",
                "warning",
                tr("工具自動下載失敗，使用中的版本可能與清單不同"),
                append_version(detail),
            )
        )
    return specs


# --- 視窗位置 ---


def resolve_window_rect(saved: dict[str, int] | None, screens: Sequence[QRect]) -> QRect:
    """決定視窗的位置與大小

    預設 1040x660, 螢幕可用區較小時取可用區的 96%; 有記錄時沿用記錄的大小
    (不小於最小值、不大於主螢幕可用區); 記錄的位置不在任何螢幕內時置中於主螢幕。
    screens 是各螢幕的可用區, 第一個是主螢幕。
    """
    primary = screens[0]
    fraction = SIZE["screen_fraction_pct"] / 100
    max_w, max_h = primary.width(), primary.height()
    if saved is None:
        # 取預設與可用區 96% 的較小者, 但不小於最小尺寸 (否則 Qt 會自己撐大, 回報的幾何就不實)
        width = max(SIZE["window_min_w"], min(SIZE["window_default_w"], round(max_w * fraction)))
        height = max(SIZE["window_min_h"], min(SIZE["window_default_h"], round(max_h * fraction)))
    else:
        width = min(max(saved["width"], SIZE["window_min_w"]), max_w)
        height = min(max(saved["height"], SIZE["window_min_h"]), max_h)
    if saved is not None:
        probe = QPoint(saved["x"] + width // 2, saved["y"] + TITLEBAR_PROBE_Y)
        if any(screen.contains(probe) for screen in screens):
            return QRect(saved["x"], saved["y"], width, height)
    x = primary.x() + (primary.width() - width) // 2
    y = primary.y() + (primary.height() - height) // 2
    return QRect(x, y, width, height)


def count_supplement_rows(path: Path) -> int | None:
    """補充表有幾筆 (Scientific_name 有值的列); 檔案不存在或讀不出來回傳 None (不是 0 筆)"""
    if not path.is_file():
        return None
    try:
        table = pd.read_excel(path, engine="openpyxl", dtype=str)
    except Exception as e:
        logger.warning(tr("讀取補充表失敗：{path}", path=path) + f" ({e})")
        return None
    if "Scientific_name" not in table.columns:
        return None
    names = table["Scientific_name"].dropna().astype(str).str.strip()
    return int((names != "").sum())


# --- 工作區零件 ---


class WorkspaceHeader(QWidget):
    """工作區標頭 (高 44, 下緣 1px EDGE): 左「模式 > 分頁」, 右一項事實; 左右緣對齊內容欄"""

    def __init__(self) -> None:
        super().__init__()
        self.setFixedHeight(SIZE["header_h"])
        self._mode = ""
        self._page = ""
        self._fact = ""
        self._x0 = SIZE["col_margin"]
        self._width = 0

    @property
    def crumb(self) -> tuple[str, str]:
        return self._mode, self._page

    @property
    def fact(self) -> str:
        return self._fact

    def set_crumb(self, mode: str, page: str) -> None:
        self._mode, self._page = mode, page
        self.update()

    def set_fact(self, text: str) -> None:
        self._fact = text
        self.update()

    def set_column(self, x0: int, width: int) -> None:
        self._x0, self._width = x0, width
        self.update()

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        height = self.height()
        painter.fillRect(self.rect(), QColor(tokens.BG))
        painter.setPen(QPen(QColor(tokens.EDGE), SIZE["border"]))
        painter.drawLine(QPointF(0, height - 0.5), QPointF(self.width(), height - 0.5))
        crumb, current = tokens.TYPE["crumb"], tokens.TYPE["crumb_current"]
        x = self._x0
        x += paint.draw_text(
            painter, x, 0, self._mode, crumb.px, tokens.TEXT_FAINT, crumb.weight, h=height
        )
        icons.paint(painter, "chev_r", x + 4, (height - 14) / 2, 14, tokens.TEXT_DISABLED)
        x += 4 + 14 + 4
        advance = paint.draw_text(
            painter, x, 0, self._page, current.px, tokens.INK, current.weight, h=height
        )
        if self._fact:
            meta = tokens.TYPE["header_meta"]
            left = x + advance + tokens.SPACE["lg"]
            right = self._x0 + self._width
            paint.draw_text(
                painter, left, 0, self._fact, meta.px, tokens.TEXT_FAINT, meta.weight,
                w=right - left, h=height, align="r", elide=right - left,
            )  # fmt: skip


class BottomBar(QWidget):
    """底部容器 (高 52, 底 BG, 上緣 1px EDGE): 放頁面交出的動作列; 執行中上緣有 2px 黃色總進度

    進度線由外殼依 progress_changed 畫 (240ms 平滑); 左右內距對齊內容欄。
    """

    def __init__(self) -> None:
        super().__init__()
        self.setFixedHeight(SIZE["bar_h"])
        self._layout = QHBoxLayout(self)  # QStackedLayout 不套用邊距, 所以外面包一層 box layout
        self._layout.setContentsMargins(0, SIZE["border"], 0, 0)
        self._stack = QStackedWidget()
        self._layout.addWidget(self._stack)
        self._fraction: float | None = None
        self._shown = 0.0
        self._anim = QVariantAnimation(self)
        self._anim.setEasingCurve(theme.OUT_CUBIC)
        self._anim.valueChanged.connect(self._on_step)

    @property
    def fraction(self) -> float | None:
        """目標進度 (None = 沒有進度線)"""
        return self._fraction

    def add_bar(self, widget: QWidget) -> None:
        self._stack.addWidget(widget)

    def show_bar(self, widget: QWidget) -> None:
        self._stack.setCurrentWidget(widget)

    def set_column(self, left: int, right: int) -> None:
        self._layout.setContentsMargins(left, SIZE["border"], right, 0)

    def set_progress(self, fraction: float | None, animate: bool = True) -> None:
        """總進度 (0-1) 或 None (不畫線)"""
        self._anim.stop()
        self._fraction = fraction
        if fraction is None:
            self._shown = 0.0
            self.update()
            return
        ms = theme.motion_ms("track_fill") if animate else 0
        if ms == 0:
            self._shown = fraction
            self.update()
            return
        self._anim.setDuration(ms)
        self._anim.setStartValue(self._shown)
        self._anim.setEndValue(float(fraction))
        self._anim.start()

    def _on_step(self, value: object) -> None:
        if isinstance(value, float):
            self._shown = value
            self.update()

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.fillRect(self.rect(), QColor(tokens.BG))
        painter.setPen(QPen(QColor(tokens.EDGE), SIZE["border"]))
        painter.drawLine(QPointF(0, 0.5), QPointF(self.width(), 0.5))
        if self._fraction is not None:
            painter.fillRect(
                QRect(0, 0, round(self.width() * self._shown), SIZE["bar_progress_h"]),
                QColor(tokens.BRAND_YELLOW),
            )


class _ColumnLayout(QLayout):
    """單一子元件的版面: 寬 = 內容欄寬、水平置中、高度填滿

    欄寬在每次排版時依「拿到的矩形寬」現算, 不靠 resize 事件先去改邊距: 事件還沒送達
    (剛建立、尚未進事件迴圈就截圖) 時, 用事件算的邊距會是舊的, 欄位會比標頭與底部列寬。
    最小寬只算子元件自己的最小寬, 不讓路徑之類的長內容撐住容器。
    """

    def __init__(self, host: "ColumnHost") -> None:
        super().__init__(host)
        self._host = host
        self._item: QLayoutItem | None = None

    def addItem(self, item: QLayoutItem) -> None:
        self._item = item

    def count(self) -> int:
        return 0 if self._item is None else 1

    def itemAt(self, index: int) -> QLayoutItem | None:
        return self._item if index == 0 else None

    def takeAt(self, index: int) -> QLayoutItem | None:
        item, self._item = (self._item, None) if index == 0 else (None, self._item)
        return item

    def sizeHint(self) -> QSize:
        return self.minimumSize() if self._item is None else self._item.sizeHint()

    def minimumSize(self) -> QSize:
        return QSize(0, 0) if self._item is None else self._item.minimumSize()

    def setGeometry(self, rect: QRect) -> None:
        super().setGeometry(rect)
        if self._item is None:
            return
        available = rect.width() - self._host.reserve()
        width = self._host.column_width(available)
        self._item.setGeometry(
            QRect(rect.x() + (available - width) // 2, rect.y(), width, rect.height())
        )


class ColumnHost(QWidget):
    """捲動內容的容器: 頁面寬 = 內容欄寬、水平置中、頂端對齊 (排版見 _ColumnLayout)"""

    def __init__(self, page: AnalysisPageBase) -> None:
        super().__init__()
        self.page = page
        # 捲軸還沒出現時要先扣掉的寬度 (由 PageScroll 設定): 內容欄的左右緣不隨捲軸有無而移動
        self.reserve: Callable[[], int] = lambda: 0
        self._layout = _ColumnLayout(self)
        self._layout.addWidget(page)

    def column_width(self, available: int | None = None) -> int:
        """內容欄寬: min(頁面要的寬, 可用寬 - 2 * 欄邊距)"""
        width = self.width() if available is None else available
        return max(0, min(self.page.content_width(), width - 2 * SIZE["col_margin"]))

    def refit(self) -> None:
        """頁面要的寬改變時 (分頁切換) 重新排版"""
        self._layout.invalidate()


class PageScroll(QScrollArea):
    """一頁的可捲動內容區 (只有這裡捲動)"""

    def __init__(self, page: AnalysisPageBase) -> None:
        super().__init__()
        self.host = ColumnHost(page)
        self.host.reserve = self.scrollbar_reserve
        self.setWidget(self.host)
        self.setWidgetResizable(True)
        self.setFrameShape(QScrollArea.Shape.NoFrame)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)

    def scrollbar_reserve(self) -> int:
        """還沒顯示的捲軸要預先留的寬度: 捲軸出現與否內容欄都在同一個位置, 展開清單或開 Log 時整頁不會跳"""
        shown = max(0, self.width() - self.viewport().width())
        return max(0, SIZE["scrollbar_w"] - shown)


# --- 主視窗 ---


class MainWindow(QMainWindow):
    """Trim2Sort 主視窗 (實作 page_base.Shell)"""

    # 還活著的視窗 (切換語言會建新視窗再關舊的; 避免新視窗被 Python 回收)
    _alive: ClassVar[list["MainWindow"]] = []

    def __init__(
        self,
        startup: StartupInfo | None = None,
        download_errors: Sequence[str] = (),
        dismissed: set[str] | None = None,
        ref_override: str = "",
        defer_startup_check: bool = True,
    ) -> None:
        super().__init__()
        MainWindow._alive.append(self)
        self._startup = startup
        self._download_errors = list(download_errors)
        self._dismissed: set[str] = set(dismissed or ())
        self._ref_override = ref_override
        self._ref_path = ""
        self._ref_status = classify_ref("", None)
        self._rebuilding = False
        self._progress: float | None = None
        self._viewers: dict[str, DocViewer] = {}
        self._compact = False
        self._in_relayout = False
        self._focus_set = False
        self.banners: list[Banner] = []
        self._menus: list[PopupMenu] = []

        self.setWindowTitle(get_window_title("Trim2Sort"))
        self.setMinimumSize(QSize(SIZE["window_min_w"], SIZE["window_min_h"]))

        handler = QtLogHandler.install()
        central = QWidget()
        central.setFocusPolicy(
            Qt.FocusPolicy.ClickFocus
        )  # 啟動時焦點放這裡, 不落在第一個按鈕上 (會出現焦點框)
        self.setCentralWidget(central)
        outer = QHBoxLayout(central)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        # 先建工作區再建側邊欄: Tab 鍵依元件建立順序走, 側邊欄在最後
        self.work = QWidget()
        self.work.setObjectName("WorkArea")
        work_layout = QVBoxLayout(self.work)
        work_layout.setContentsMargins(0, 0, 0, 0)
        work_layout.setSpacing(0)
        self.header = WorkspaceHeader()
        work_layout.addWidget(self.header)
        self.banner_area = QWidget()
        self.banner_layout = QVBoxLayout(self.banner_area)
        self.banner_layout.setContentsMargins(
            SIZE["col_margin"], SIZE["banner_top"], SIZE["col_margin"], 0
        )
        self.banner_layout.setSpacing(SIZE["banner_gap"])
        self.banner_area.hide()
        work_layout.addWidget(self.banner_area)
        self.stack = QStackedWidget()
        self.stack.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        work_layout.addWidget(self.stack, 1)
        self.log_panel = LogPanel(handler)
        work_layout.addWidget(self.log_panel)
        self.bottom = BottomBar()
        work_layout.addWidget(self.bottom)

        self.pages: dict[str, AnalysisPageBase] = {}
        self.scrolls: dict[str, PageScroll] = {}
        self._current = (
            DEFAULT_MODE  # 頁面建好時捲動區的範圍變化就會觸發 _relayout_chrome, 要先有目前類型
        )
        for page in (NgsPage(self), SangerPage(self), DatabasePage(self)):
            self.pages[page.mode_key] = page
            scroll = PageScroll(page)
            self.scrolls[page.mode_key] = scroll
            self.stack.addWidget(scroll)
            self.bottom.add_bar(page.bottom_bar())
            page.running_changed.connect(lambda r, p=page: self._on_running_changed(p, r))
            page.progress_changed.connect(self._on_progress)
            page.finished.connect(self._on_finished)
            page.tabs_changed.connect(lambda p=page: self._on_page_changed(p))
            page.header_changed.connect(lambda p=page: self._on_page_changed(p))
            page.say_changed.connect(lambda p=page: self._on_page_changed(p))
            scroll.verticalScrollBar().rangeChanged.connect(self._relayout_chrome)
            scroll.viewport().installEventFilter(self)
        self.work.installEventFilter(self)

        self.rail = Rail()
        outer.addWidget(self.rail)
        outer.addWidget(self.work, 1)
        self.rail.tab_selected.connect(self._on_tab_selected)
        self.rail.switch_requested.connect(self._on_switch_requested)
        self.rail.mode_selected.connect(self.select_mode)
        self.rail.guide_requested.connect(self.open_guide)
        self.rail.version_clicked.connect(self._show_version_menu)
        self.rail.language_clicked.connect(self._show_language_menu)
        self.rail.companion.clicked.connect(self._on_companion_clicked)
        self.log_panel.open_changed.connect(lambda _open: self._relayout_chrome())

        self._add_shortcuts()
        self._refresh_ref()
        for page in self.pages.values():  # 頁面建好時對照表還沒選, 這裡補上
            page.on_ref_changed()
            page.setup_tab_order()  # 表單與動作列這時才在同一個視窗裡
        self.select_mode(DEFAULT_MODE)
        self._apply_geometry()
        self._refresh_footer()

        if startup is not None:
            self._apply_startup(startup)
        elif defer_startup_check:
            QTimer.singleShot(STARTUP_CHECK_DELAY_MS, self._run_startup_check)

    # --- 建構 ---

    def _add_shortcuts(self) -> None:
        bindings: list[tuple[str, object]] = [
            ("Ctrl+1", lambda: self.select_mode("ngs")),
            ("Ctrl+2", lambda: self.select_mode("sanger")),
            ("Ctrl+3", lambda: self.select_mode("database")),
            ("Ctrl+L", lambda: self.show_log(animate=False)),
            ("F1", self.open_guide),
        ]
        self._shortcuts: list[QShortcut] = []
        for keys, handler in bindings:
            shortcut = QShortcut(QKeySequence(keys), self)
            shortcut.activated.connect(handler)  # type: ignore[arg-type]
            self._shortcuts.append(shortcut)

    def _apply_geometry(self) -> None:
        screens = [s.availableGeometry() for s in QGuiApplication.screens()]
        if not screens:
            return
        self.setGeometry(resolve_window_rect(ui_state.load_window(), screens))

    # --- Shell 介面 ---

    @property
    def page(self) -> AnalysisPageBase:
        """目前顯示的頁面"""
        return self.pages[self._current]

    def toast(self, text: str) -> None:
        """在目前頁面的動作列左側顯示短暫提示"""
        self.page.show_toast(text)

    def show_log(self, animate: bool = True) -> None:
        """開關 Log 面板"""
        self.log_panel.set_open(not self.log_panel.is_open, animate)

    def is_compact(self) -> bool:
        """緊湊模式 (內容可視高 < SIZE["compact_below"])"""
        return self._compact

    def copy_diagnostics(self) -> None:
        """複製診斷資訊 (版本、環境、工具狀態) 到剪貼簿"""
        try:
            text = format_diagnostics(self.tool_statuses())
        except Exception as e:
            logger.exception(tr("組合診斷資訊失敗：{error}", error=e))
            self._error_box(tr("無法取得診斷資訊"), str(e))
            return
        QGuiApplication.clipboard().setText(text)
        logger.info(tr("已複製診斷資訊到剪貼簿"))
        self.toast(tr("已複製診斷資訊"))

    def current_ref_path(self) -> str:
        """目前使用的對照表 (手動更換的優先, 否則自動選最新); 找不到時為空字串"""
        return self._ref_path

    def ref_status(self) -> RefStatus:
        """目前對照表的狀態"""
        return self._ref_status

    def supplement_count(self) -> int | None:
        """補充表的筆數; 查不到為 None"""
        return count_supplement_rows(get_user_ref_path())

    def tool_statuses(self) -> list[ToolStatus]:
        """啟動檢查的工具狀態 (還沒檢查過時先檢查一次)"""
        if self._startup is None:
            self._run_startup_check()
        assert self._startup is not None
        return self._startup.tool_statuses

    def open_guide(self) -> None:
        """開啟使用說明 (README.md)"""
        self._open_document(GUIDE_KEY)

    def open_changelog(self) -> None:
        """開啟更新日誌 (app/docs/CHANGELOG.md)"""
        self._open_document(CHANGELOG_KEY)

    # --- 類型與頁面 ---

    def select_mode(self, mode: str) -> None:
        """切到指定類型的頁面 (不做動畫; 另一頁的內容保留); 分析中不切換"""
        if mode != self._current and self._running_page() is not None:
            return
        self._current = mode
        self.stack.setCurrentWidget(self.scrolls[mode])
        self.bottom.show_bar(self.page.bottom_bar())
        self._sync_page(self.page)
        self._relayout_chrome()

    @property
    def current_mode(self) -> str:
        return self._current

    def _running_page(self) -> AnalysisPageBase | None:
        return next((p for p in self.pages.values() if p.is_running()), None)

    def _other_mode(self) -> str:
        """「切換到 …」的目標: 主要入口 (NGS、資料庫) 通往 Sanger, Sanger 回到 NGS"""
        return "sanger" if self._current in PRIMARY_MODES else "ngs"

    def _entry_modes(self) -> list[str]:
        """側邊欄分頁之後的主要入口: 除了目前頁面與「切換到 …」目標之外的主要入口"""
        return [m for m in PRIMARY_MODES if m not in (self._current, self._other_mode())]

    def _on_switch_requested(self) -> None:
        self.select_mode(self._other_mode())

    def _on_tab_selected(self, key: str) -> None:
        page = self.page
        if key != page.current_tab():
            page.set_current_tab(key)

    def _on_companion_clicked(self) -> None:
        """蝦虎被點: 表情與小動作在側邊欄做完了, 換句交給目前的頁面決定"""
        self.page.on_companion_clicked()

    def _on_page_changed(self, page: AnalysisPageBase) -> None:
        if page is self.page:
            self._sync_page(page)
            self._relayout_chrome()

    def _sync_page(self, page: AnalysisPageBase) -> None:
        """把頁面提供的內容 (標題、分頁、事實、神情與句子) 同步到側邊欄與標頭"""
        tabs = page.tabs()
        current = page.current_tab()
        other = mode_name(self._other_mode())
        self.rail.set_entries(
            [(m, self.pages[m].mode_title(), ENTRY_ICONS[m]) for m in self._entry_modes()]
        )
        self.rail.set_mode(
            page.mode_title(),
            tr("切換到 {mode}", mode=other),
            SWITCH_ICONS[self._current],
        )
        self.rail.set_tabs(tabs, current)
        self.rail.set_running(page.is_running())
        self.rail.set_say(page.say(), animate=self.isVisible())
        label = next((t.label for t in tabs if t.key == current), "")
        self.header.set_crumb(mode_name(page.mode_key), label)
        self.header.set_fact(page.header_fact())

    def _on_running_changed(self, page: AnalysisPageBase, running: bool) -> None:
        self._progress = None
        self.bottom.set_progress(None)
        title = page.mode_title() if running else None
        for other in self.pages.values():
            if other is not page:
                other.on_other_mode_running(title)
        if page is self.page:
            self.rail.set_running(running)
        self._refresh_title()

    def _on_progress(self, fraction: object) -> None:
        self._progress = float(fraction) if isinstance(fraction, float | int) else None
        self.bottom.set_progress(self._progress)
        self._refresh_title()

    def _on_finished(self, notify: bool) -> None:
        self._refresh_title()
        if notify:
            QApplication.alert(self)

    def _refresh_title(self) -> None:
        base = get_window_title("Trim2Sort")
        page = self._running_page()
        if page is None:
            self.setWindowTitle(base)
        elif self._progress is None:
            self.setWindowTitle(tr("{mode} - {title}", mode=page.mode_title(), title=base))
        else:
            percent = round(self._progress * 100)
            self.setWindowTitle(
                tr(
                    "{percent}% · {mode} - {title}",
                    percent=percent,
                    mode=page.mode_title(),
                    title=base,
                )
            )

    # --- 版面: 內容欄、緊湊模式、Log 高度 ---

    def eventFilter(self, watched: QObject, event: QEvent) -> bool:
        if event.type() == QEvent.Type.Resize and (
            watched is self.work or watched is self.scrolls[self._current].viewport()
        ):
            self._relayout_chrome()
        return super().eventFilter(watched, event)

    def content_column(self) -> tuple[int, int]:
        """目前內容欄在工作區座標的 (左緣, 寬): 以目前頁面捲動區的可視寬置中, 寬 = min(頁面要的寬, 可視寬 - 48)"""
        scroll = self.scrolls[self._current]
        available = (scroll.viewport().width() or self.work.width()) - scroll.scrollbar_reserve()
        width = scroll.host.column_width(available)
        return (available - width) // 2, width

    def _relayout_chrome(self, *_args: object) -> None:
        """內容欄寬變了 (視窗縮放、分頁切換、捲軸出現): 標頭、橫幅、底部列、Log 對齊, 並重判緊湊模式"""
        if self._in_relayout:
            return
        self._in_relayout = True
        try:
            scroll = self.scrolls[self._current]
            scroll.host.refit()
            x0, width = self.content_column()
            right = max(0, self.work.width() - x0 - width)
            self.header.set_column(x0, width)
            self.banner_layout.setContentsMargins(x0, SIZE["banner_top"], right, 0)
            self.bottom.set_column(x0, right)
            # Log 是貼齊工作區的 dock (不與內容欄對齊: log 需要寬度), 左右內距固定
            self.log_panel.set_column_margin(SIZE["col_margin"])
            self.log_panel.set_target_height(self._log_height())
            self._update_compact()
        finally:
            self._in_relayout = False

    def _log_height(self) -> int:
        """Log 面板高: 200; 剩餘內容可視高會 < 300 時 160"""
        banner_h = self.banner_area.height() if not self.banner_area.isHidden() else 0
        free = self.work.height() - SIZE["header_h"] - banner_h - SIZE["bar_h"]
        short = free - SIZE["log_h"] < SIZE["log_short_below"]
        return SIZE["log_h_short"] if short else SIZE["log_h"]

    def _update_compact(self) -> None:
        height = self.scrolls[self._current].viewport().height()
        if height <= 0:
            return
        compact = height < SIZE["compact_below"]
        if compact != self._compact:
            self._compact = compact
            for page in self.pages.values():
                page.set_compact(compact)

    def showEvent(self, event: QShowEvent) -> None:
        super().showEvent(event)
        if not self._focus_set:
            self._focus_set = True
            if (central := self.centralWidget()) is not None:
                central.setFocus(Qt.FocusReason.OtherFocusReason)

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self.rail.set_small_goby(self.height() < SIZE["goby_small_below"])

    # --- 啟動檢查與橫幅 ---

    def _run_startup_check(self) -> None:
        if self._startup is None:
            self._apply_startup(collect_startup_info(self._download_errors))

    def _apply_startup(self, info: StartupInfo) -> None:
        self._startup = info
        self._refresh_footer()
        for spec in build_banner_specs(info):
            self.add_banner(spec)

    def add_banner(self, spec: BannerSpec) -> None:
        """在工作區頂端加一個橫幅 (本次執行已關閉過的同 key 橫幅不再出現)"""
        if spec.key in self._dismissed:
            return
        banner = Banner(spec.kind, spec.title, spec.detail, message=spec.message)
        banner.dismissed.connect(lambda key=spec.key: self._on_banner_dismissed(key))
        banner.setProperty("key", spec.key)
        self.banner_layout.addWidget(banner)
        self.banners.append(banner)
        self.banner_area.setVisible(True)
        self._relayout_chrome()

    def _on_banner_dismissed(self, key: str) -> None:
        self._dismissed.add(key)
        if all(banner.isHidden() for banner in self.banners):
            self.banner_area.hide()
        self._relayout_chrome()

    # --- 頁尾與選單 ---

    def _tools_ok(self) -> bool | None:
        """工具是否都可用: None 是啟動檢查還沒完成 (不知道, 不可當成正常)"""
        if self._startup is None:
            return None
        return all(s.ok for s in self._startup.tool_statuses)

    def _refresh_footer(self) -> None:
        # 版本號直接讀 pyproject.toml: 啟動檢查還沒跑完 (_startup 是 None) 時也要顯示版本
        version = get_version_number()
        text = f"v{version}" if version else tr("版本號查不到")
        ok = self._tools_ok()
        dot = tokens.TEXT_FAINT if ok is None else (tokens.SUCCESS if ok else tokens.ERROR)
        self.rail.set_version(text, dot)

    def _show_menu(self, menu: PopupMenu, anchor: QWidget, align: str) -> None:
        self._menus = [menu]  # 只留最近一個, 舊的交給 Qt 回收
        menu.setParent(self, menu.windowFlags())
        menu.popup(anchor, align, up=True)

    def build_version_menu(self) -> PopupMenu:
        """版本選單: 版本、工具狀態、更新日誌、回報問題、顯示 Log"""
        menu = PopupMenu()
        menu.min_width = SIZE["menu_version_w"]
        info = self._startup
        if info is not None:
            menu.add_note(tr("Trim2Sort {label}", label=info.app_version.label))
            failed = [s.name for s in info.tool_statuses if not s.ok]
            if failed:
                menu.add_note(tr("工具檢查失敗：{names}", names=join_items(failed)), tokens.ERROR)
            else:
                names = join_items(s.name for s in info.tool_statuses)
                menu.add_note(tr("工具正常：{names}", names=names), tokens.SUCCESS)
            menu.add_separator()
        else:
            menu.add_note(tr("工具：檢查中"), tokens.TEXT_FAINT)
            menu.add_separator()
        menu.add_item(MENU_CHANGELOG, tr("更新日誌"))
        menu.add_item(MENU_REPORT, tr("回報問題"))
        menu.add_separator()
        menu.add_item(MENU_LOG, tr("顯示 Log"), shortcut="Ctrl+L")
        menu.triggered.connect(self._on_version_action)
        return menu

    def _show_version_menu(self) -> None:
        self._show_menu(self.build_version_menu(), self.rail.version_anchor, "left")

    def _on_version_action(self, key: str) -> None:
        if key == MENU_CHANGELOG:
            self.open_changelog()
        elif key == MENU_REPORT:
            self.copy_diagnostics()
        elif key == MENU_LOG:
            self.show_log()

    def build_language_menu(self) -> PopupMenu:
        """語言選單: 中文 / English, 目前項打勾"""
        menu = PopupMenu()
        menu.min_width = SIZE["menu_language_w"]
        for code, name in LANGUAGES.items():
            menu.add_item(code, name, checked=code == get_language())
        menu.triggered.connect(self._on_language_selected)
        return menu

    def _show_language_menu(self) -> None:
        self._show_menu(self.build_language_menu(), self.rail.language_anchor, "right")

    # --- 對照表 ---

    def _refresh_ref(self) -> None:
        path = self._ref_override or find_latest_ref_file()
        generated = read_reference_date(path) if path else None
        self._ref_path = path
        self._ref_status = classify_ref(path, generated, manual=bool(self._ref_override))

    def change_ref(self) -> None:
        """跳出檔案選擇框更換對照表 (NGS 與 Sanger 共用, 重開程式後恢復自動選擇)"""
        path, _ = QFileDialog.getOpenFileName(
            self,
            tr("選擇中文名對照表"),
            str(get_ref_dir()),
            f"{tr('Excel 檔案')} (*.xlsx);;{tr('所有檔案')} (*.*)",
        )
        if not path:
            return
        self.use_ref(path)

    def use_ref(self, path: str) -> None:
        """改用指定的對照表 (手動選擇與載入 run.json 共用)"""
        self._ref_override = path
        logger.info(tr("改用手動選擇的對照表：{path}", path=path))
        self._refresh_ref()
        for page in self.pages.values():
            page.on_ref_changed()

    def open_supplement(self) -> None:
        """用預設程式開啟補充表; 不存在就先建立空表"""
        path = get_user_ref_path()
        try:
            created = ensure_supplement_file(path)
            open_with_default_app(path)
        except Exception as e:
            logger.exception(tr("無法建立補充表：{path}", path=path))
            self._error_box(
                tr("無法建立補充表"), tr("無法建立：\n{path}\n\n{error}", path=path, error=e)
            )
            return
        if created:
            self.toast(tr("已建立補充表"))
            for page in self.pages.values():
                page.on_ref_changed()

    # --- 文件與對話框 ---

    def _open_document(self, key: str) -> None:
        """開啟說明視窗並顯示指定文件 (同一個視窗內可切換使用說明與更新日誌); 讀檔失敗由視窗呼叫錯誤框"""
        viewer = self._viewers.get(DOC_WINDOW)
        if viewer is None:
            viewer = DocViewer(
                (
                    DocSource(GUIDE_KEY, tr("使用說明"), get_readme_path(), (2, 3)),
                    DocSource(CHANGELOG_KEY, tr("更新日誌"), get_changelog_path(), (2,)),
                ),
                self._error_box,
            )
            self._viewers[DOC_WINDOW] = viewer
        viewer.open(key, anchor=self)

    def _error_box(self, title: str, message: str) -> None:
        """錯誤對話框 (訊息最後附版本標示, 使用者截圖回報時帶著版本)"""
        QMessageBox.critical(self, title, append_version(message))

    # --- 語言 ---

    def _on_language_selected(self, code: str) -> None:
        """切換語言: 建立新的主視窗 (欄位由 ui_state 填回), 關掉舊的

        分析進行中不切換: 進度與總結的文字是在背景流程裡逐句產生的, 切到一半會中英夾雜,
        而且重建視窗等於把正在跑的分析丟掉。
        """
        if code == get_language():
            return
        if self._running_page() is not None or TaskRunner.any_running():
            self.toast(tr("分析進行中不能切換語言"))
            return
        set_language(code)
        ui_state.save_language(code)
        logger.info(tr("介面語言已切換為 {language}", language=code))
        self._save_state()
        replacement = MainWindow(
            self._startup,
            self._download_errors,
            self._dismissed,
            self._ref_override,
        )
        replacement.setGeometry(self.geometry())
        if self.isMaximized():
            replacement.showMaximized()
        else:
            replacement.show()
        self._rebuilding = True
        self.close()

    # --- 關閉 ---

    def _save_state(self) -> None:
        if not self.isMaximized():
            rect = self.geometry()
            ui_state.save_window(rect.x(), rect.y(), rect.width(), rect.height())

    def _confirm_stop(self) -> bool:
        """分析中關視窗的確認框 (唯一的確認框); 回傳 True 代表使用者選了停止並關閉"""
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Warning)
        box.setWindowTitle(tr("分析進行中"))
        box.setText(tr("關閉視窗會在目前這一步結束後停止分析，輸出資料夾會留下未完成的檔案。"))
        keep = box.addButton(tr("繼續分析"), QMessageBox.ButtonRole.RejectRole)
        stop = box.addButton(tr("停止並關閉"), QMessageBox.ButtonRole.DestructiveRole)
        box.setDefaultButton(keep)
        box.setEscapeButton(keep)
        box.exec()
        return box.clickedButton() is stop

    def closeEvent(self, event: QCloseEvent) -> None:
        if not self._rebuilding:
            running = [p for p in self.pages.values() if p.is_running()]
            if running:
                if not self._confirm_stop():
                    event.ignore()
                    return
                for page in running:
                    page.request_stop()
            self._save_state()
        for viewer in self._viewers.values():
            viewer.close()
        event.accept()
        if self in MainWindow._alive:
            MainWindow._alive.remove(self)
        if not self._rebuilding and TaskRunner.any_running():
            _wait_for_tasks_then_quit()


def _wait_for_tasks_then_quit() -> None:
    """視窗已關但背景工作 (外部指令) 還沒結束: 等它們結束再結束程式, 不留殭屍執行緒"""
    app = QApplication.instance()
    if app is None:
        return
    assert isinstance(app, QApplication)
    app.setQuitOnLastWindowClosed(False)
    logger.warning(tr("視窗已關閉，等待背景工作結束後才會結束程式"))
    timer = QTimer(app)

    def poll() -> None:
        if not TaskRunner.any_running():
            timer.stop()
            app.quit()

    timer.timeout.connect(poll)
    timer.start(SHUTDOWN_POLL_MS)
