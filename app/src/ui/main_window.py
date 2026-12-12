"""主視窗: 左欄 + 工作區 (兩個分析頁) + 橫幅 + Log 面板 + 狀態列

Main window: rail, work area with the two analysis pages, banners, log panel and status bar.

外殼負責啟動檢查橫幅、類型與視窗位置記憶、語言切換、快捷鍵、執行中的標題與提醒、
分析中關視窗的確認; 頁面只透過 page_base.Shell 與它溝通。
"""

from collections.abc import Sequence
from dataclasses import dataclass
import os
from pathlib import Path
from typing import ClassVar

from PySide6.QtCore import QPoint, QRect, QSize, QTimer
from PySide6.QtGui import QCloseEvent, QGuiApplication, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QMessageBox,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from src.ui import icons, tokens
from src.ui.doc_viewer import DocViewer, read_document
from src.ui.log_panel import LogPanel, QtLogHandler
from src.ui.ngs_page import NgsPage
from src.ui.page_base import AnalysisPageBase
from src.ui.rail import Rail
from src.ui.sanger_page import SangerPage
from src.ui.tokens import SIZE, SPACE, WORK_PAD_TOP, WORK_PAD_X
from src.ui.widgets import Banner, Toast, label, make_button
from src.ui.worker import TaskRunner
from src.utils import ui_state
from src.utils.excel_utils import ensure_supplement_file, read_reference_date
from src.utils.i18n import get_language, set_language, tr
from src.utils.logger_utils import get_logger
from src.utils.path_utils import (
    find_latest_ref_file,
    get_changelog_path,
    get_readme_path,
    get_ref_dir,
    get_user_ref_path,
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
    get_version_label,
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
            "Trim2Sort 版本: {label} branch={branch} behind={behind} 本機修改={modified}",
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
    """要顯示的一個橫幅 (已翻譯)"""

    key: str
    kind: str
    title: str
    detail: str


def build_banner_specs(info: StartupInfo) -> list[BannerSpec]:
    """依啟動檢查結果決定橫幅; 沒有問題時回傳空清單"""
    specs: list[BannerSpec] = []
    outdated = format_outdated_warning(info.app_version)
    if outdated:
        specs.append(BannerSpec("outdated", "warning", tr("程式不是最新版本"), outdated))
    problems = format_problems(info.tool_statuses)
    download_text = "\n".join(info.download_errors)
    if problems:
        names = ", ".join(s.name for s in info.tool_statuses if not s.ok)
        detail = problems
        if download_text:
            detail += tr("\n\n自動下載失敗的原因:\n") + download_text
        specs.append(
            BannerSpec(
                "tools", "error", tr("工具檢查失敗: {names}", names=names), append_version(detail)
            )
        )
    elif download_text:
        # 工具能執行但下載 / 更新失敗: 目前用的可能不是清單指定的版本, 不能因為「還跑得動」就不說
        detail = (
            tr("工具目前可以執行, 但自動下載 / 更新沒有成功, 使用中的版本可能與清單不同:\n\n")
            + download_text
        )
        specs.append(
            BannerSpec(
                "download",
                "warning",
                tr("工具自動下載失敗, 使用中的版本可能與清單不同"),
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
        self._rebuilding = False
        self._progress: float | None = None
        self._viewers: dict[str, DocViewer] = {}
        self.banners: list[Banner] = []

        self.setWindowTitle(get_window_title("Trim2Sort"))
        self.setMinimumSize(QSize(SIZE["window_min_w"], SIZE["window_min_h"]))

        handler = QtLogHandler.install()
        central = QWidget()
        self.setCentralWidget(central)
        outer = QHBoxLayout(central)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        # 先建工作區再建左欄: Tab 鍵依元件建立順序走, 左欄與狀態列要在最後
        work = QWidget()
        work.setObjectName("WorkArea")
        work.setParent(central)
        work_layout = QVBoxLayout(work)
        work_layout.setContentsMargins(0, 0, 0, 0)
        work_layout.setSpacing(0)
        self.banner_area = QWidget()
        self.banner_layout = QVBoxLayout(self.banner_area)
        self.banner_layout.setContentsMargins(WORK_PAD_X, WORK_PAD_TOP, WORK_PAD_X, 0)
        self.banner_layout.setSpacing(SPACE["sm"])
        self.banner_area.hide()
        work_layout.addWidget(self.banner_area)
        self.stack = QStackedWidget()
        work_layout.addWidget(self.stack, 1)
        self.log_panel = LogPanel(handler)
        work_layout.addWidget(self.log_panel)

        self.pages: dict[str, AnalysisPageBase] = {}
        for page in (NgsPage(self), SangerPage(self)):
            self.pages[page.mode_key] = page
            self.stack.addWidget(page)
            page.running_changed.connect(lambda r, p=page: self._on_running_changed(p, r))
            page.progress_changed.connect(self._on_progress)
            page.finished.connect(self._on_finished)

        self.rail = Rail(get_version_label())
        self.rail.setParent(central)
        outer.addWidget(self.rail)
        outer.addWidget(work, 1)
        self.rail.mode_selected.connect(self.select_mode)
        self.rail.guide_requested.connect(self.open_guide)
        self.rail.changelog_requested.connect(self.open_changelog)
        self.rail.report_requested.connect(self.copy_diagnostics)
        self.rail.supplement_requested.connect(self._open_supplement)
        self.rail.change_ref_requested.connect(self._change_ref)
        self.rail.language_selected.connect(self._on_language_selected)

        self._build_status_bar()
        self._add_shortcuts()
        self._refresh_ref()

        mode = ui_state.load_mode() or "ngs"
        self.select_mode(mode, remember=False)
        self._apply_geometry()

        if startup is not None:
            self._apply_startup(startup)
        elif defer_startup_check:
            QTimer.singleShot(STARTUP_CHECK_DELAY_MS, self._run_startup_check)

    # --- 建構 ---

    def _build_status_bar(self) -> None:
        bar = self.statusBar()
        bar.setSizeGripEnabled(False)
        bar.setFixedHeight(SIZE["statusbar_h"])
        self.tools_title = label(tr("工具"))
        self.tools_icon = QLabel()
        self.tools_icon.setFixedSize(SIZE["icon"], SIZE["icon"])
        self.tools_label = label("")
        holder = QWidget()
        row = QHBoxLayout(holder)
        row.setContentsMargins(SPACE["md"], 0, 0, 0)
        row.setSpacing(SPACE["xs"])
        for widget in (self.tools_title, self.tools_icon, self.tools_label):
            row.addWidget(widget)
        bar.addWidget(holder)
        self.toast_label = Toast()
        bar.addPermanentWidget(self.toast_label)
        self.log_button = make_button("Log", "status", "log", tooltip="Ctrl+L")
        self.log_button.setCheckable(True)
        self.log_button.clicked.connect(lambda: self._toggle_log(animate=True))
        self.log_panel.open_changed.connect(self.log_button.setChecked)
        bar.addPermanentWidget(self.log_button)

    def _add_shortcuts(self) -> None:
        bindings: list[tuple[str, object]] = [
            ("Ctrl+1", lambda: self.select_mode("ngs")),
            ("Ctrl+2", lambda: self.select_mode("sanger")),
            ("Ctrl+L", lambda: self._toggle_log(animate=False)),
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

    def toast(self, text: str) -> None:
        """狀態列右側的短暫提示"""
        self.toast_label.show_text(text)

    def show_log(self) -> None:
        """展開 Log 面板"""
        self.log_panel.set_open(True)

    def copy_diagnostics(self) -> None:
        """複製診斷資訊 (版本、環境、工具狀態) 到剪貼簿"""
        try:
            text = format_diagnostics(self.tool_statuses())
        except Exception as e:
            logger.exception(tr("組合診斷資訊失敗: {error}", error=e))
            self._error_box(tr("無法取得診斷資訊"), str(e))
            return
        QGuiApplication.clipboard().setText(text)
        logger.info(tr("已複製診斷資訊到剪貼簿"))
        self.toast(tr("已複製診斷資訊"))

    def current_ref_path(self) -> str:
        """目前使用的對照表 (手動更換的優先, 否則自動選最新); 找不到時為空字串"""
        return self._ref_path

    def tool_statuses(self) -> list[ToolStatus]:
        """啟動檢查的工具狀態 (還沒檢查過時先檢查一次)"""
        if self._startup is None:
            self._run_startup_check()
        assert self._startup is not None
        return self._startup.tool_statuses

    def open_guide(self) -> None:
        """開啟使用說明 (README.md)"""
        self._open_document(get_readme_path(), tr("使用說明"))

    def open_changelog(self) -> None:
        """開啟更新日誌 (app/docs/CHANGELOG.md)"""
        self._open_document(get_changelog_path(), tr("更新日誌"))

    # --- 類型與頁面 ---

    def select_mode(self, mode: str, remember: bool = True) -> None:
        """切到指定類型的頁面 (不做動畫; 另一頁的內容保留)"""
        page = self.pages[mode]
        self.stack.setCurrentWidget(page)
        self.rail.set_current_mode(mode)
        if remember:
            ui_state.save_mode(mode)

    @property
    def current_mode(self) -> str:
        return self.rail.current_mode

    def _running_page(self) -> AnalysisPageBase | None:
        return next((p for p in self.pages.values() if p.is_running()), None)

    def _on_running_changed(self, page: AnalysisPageBase, running: bool) -> None:
        self._progress = None
        title = page.mode_title() if running else None
        for other in self.pages.values():
            if other is not page:
                other.on_other_mode_running(title)
        self.rail.set_running_mode(page.mode_key if running else None, title)
        self.rail.set_language_enabled(not running)
        self._refresh_title()

    def _on_progress(self, fraction: object) -> None:
        self._progress = fraction if isinstance(fraction, float | int) else None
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

    # --- 啟動檢查與橫幅 ---

    def _run_startup_check(self) -> None:
        if self._startup is None:
            self._apply_startup(collect_startup_info(self._download_errors))

    def _apply_startup(self, info: StartupInfo) -> None:
        self._startup = info
        self._update_tools_summary(info.tool_statuses)
        for spec in build_banner_specs(info):
            self.add_banner(spec)

    def add_banner(self, spec: BannerSpec) -> None:
        """在工作區頂端加一個橫幅 (本次執行已關閉過的同 key 橫幅不再出現)"""
        if spec.key in self._dismissed:
            return
        banner = Banner(spec.kind, spec.title, spec.detail)
        banner.dismissed.connect(lambda key=spec.key: self._on_banner_dismissed(key))
        self.banner_layout.addWidget(banner)
        self.banners.append(banner)
        self.banner_area.setVisible(True)

    def _on_banner_dismissed(self, key: str) -> None:
        self._dismissed.add(key)
        if all(banner.isHidden() for banner in self.banners):
            self.banner_area.hide()

    def _update_tools_summary(self, statuses: Sequence[ToolStatus]) -> None:
        failed = [s.name for s in statuses if not s.ok]
        if failed:
            self.tools_icon.setPixmap(icons.pixmap("cross", tokens.ERROR))
            self.tools_label.setText(" · ".join(failed))
            self.tools_label.setStyleSheet(f"color: {tokens.ERROR};")
        else:
            self.tools_icon.setPixmap(icons.pixmap("check", tokens.SUCCESS))
            self.tools_label.setText(" · ".join(s.name for s in statuses))
            self.tools_label.setStyleSheet("")

    # --- Log 面板 ---

    def _toggle_log(self, animate: bool) -> None:
        self.log_panel.set_open(not self.log_panel.is_open, animate)

    # --- 對照表 ---

    def _refresh_ref(self) -> None:
        path = self._ref_override or find_latest_ref_file()
        generated = read_reference_date(path) if path else None
        self._ref_path = path
        self.rail.ref_card.set_ref(path, generated, manual=bool(self._ref_override))

    def _change_ref(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            tr("選擇中文名對照表"),
            str(get_ref_dir()),
            f"{tr('Excel 檔案')} (*.xlsx);;{tr('所有檔案')} (*.*)",
        )
        if not path:
            return
        self._ref_override = path
        logger.info(tr("改用手動選擇的對照表: {path}", path=path))
        self._refresh_ref()
        for page in self.pages.values():
            page.on_ref_changed()

    def _open_supplement(self) -> None:
        path = get_user_ref_path()
        try:
            created = ensure_supplement_file(path)
            os.startfile(path)  # type: ignore[attr-defined]
        except Exception as e:
            logger.exception(tr("無法建立補充表: {path}", path=path))
            self._error_box(
                tr("無法建立補充表"), tr("無法建立:\n{path}\n\n{error}", path=path, error=e)
            )
            return
        if created:
            self.toast(tr("已建立補充表"))

    # --- 文件與對話框 ---

    def _open_document(self, path: Path, title: str) -> None:
        viewer = self._viewers.get(path.name)
        if viewer is None or not viewer.isVisible():
            try:
                text = read_document(path)
            except OSError as e:
                self._error_box(tr("無法開啟文件"), str(e))
                return
            viewer = DocViewer(title, text, path.parent)
            self._viewers[path.name] = viewer
        viewer.show()
        viewer.raise_()
        viewer.activateWindow()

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
            self.rail.language_switch.set_current(get_language())
            self.toast(tr("分析進行中不能切換語言"))
            return
        set_language(code)
        ui_state.save_language(code)
        get_version_label.cache_clear()  # 版本標示裡有「本機有修改」這類會翻譯的片段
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
        ui_state.save_mode(self.rail.current_mode)
        if not self.isMaximized():
            rect = self.geometry()
            ui_state.save_window(rect.x(), rect.y(), rect.width(), rect.height())

    def _confirm_stop(self) -> bool:
        """分析中關視窗的確認框 (唯一的確認框); 回傳 True 代表使用者選了停止並關閉"""
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Warning)
        box.setWindowTitle(tr("分析進行中"))
        box.setText(tr("關閉視窗會在目前這一步結束後停止分析, 輸出資料夾會留下未完成的檔案。"))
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
    logger.warning(tr("視窗已關閉, 等待背景工作結束後才會結束程式"))
    timer = QTimer(app)

    def poll() -> None:
        if not TaskRunner.any_running():
            timer.stop()
            app.quit()

    timer.timeout.connect(poll)
    timer.start(SHUTDOWN_POLL_MS)
