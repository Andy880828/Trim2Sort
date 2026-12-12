"""分析頁 (NGS / Sanger) 的測試: 欄位驗證與即時回饋、開始 / 取消 / 失敗流程、設定對話框、色塊

不需要人操作: 用 offscreen 平台建立 QApplication; prepare_*_run 與 run() 一律換成假物件,
不會執行任何真的分析。
"""

from collections.abc import Callable, Iterator
from dataclasses import dataclass, field
from datetime import datetime
import os
from pathlib import Path
import re
import threading
import time

from openpyxl import load_workbook
import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QCoreApplication, QRect, Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QDialog, QLabel, QMessageBox, QPushButton, QWidget

from src.ngs import AnalysisReport, NGSConfig, NGSRequest, Sample, SampleOutcome, SampleStatus
from src.sanger import SangerReport
from src.ui import main_window, ngs_page, sanger_page
from src.ui.analysis import (
    BarMode,
    FeedbackKind,
    PipelineStrip,
    StepState,
    StripMode,
    format_elapsed,
    step_index_for,
)
from src.ui.main_window import MainWindow
from src.ui.ngs_page import NgsPage
from src.ui.sanger_page import SangerPage
from src.ui.settings_dialog import (
    PRIMER_CUSTOM,
    PRIMER_MIFISH,
    SettingsDialog,
    default_values,
)
from src.ui.theme import apply_theme
from src.ui.tokens import MONO_FAMILIES
from src.ui.worker import TaskRunner
from src.utils import i18n, ui_state
from src.utils.background import PreflightError, ProgressReporter, TaskCancelled
from src.utils.excel_utils import REF_COLUMNS
from src.utils.subprocess_utils import describe_error
from src.utils.tools import AppVersion, ToolStatus

CJK = re.compile(r"[\u3400-\u9fff]")


@pytest.fixture(scope="session")
def app() -> QApplication:
    existing = QApplication.instance()
    application = existing if isinstance(existing, QApplication) else QApplication([])
    apply_theme(application)
    return application


@pytest.fixture(autouse=True)
def _restore_language() -> Iterator[None]:
    yield
    i18n.set_language("zh")


@pytest.fixture
def state_file(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    path = tmp_path / "ui_state.json"
    monkeypatch.setattr(ui_state, "STATE_FILE", path)
    return path


@pytest.fixture(autouse=True)
def _close_stray_dialogs() -> Iterator[None]:
    """測試結束時關掉還開著的對話框: 開著的 (模態) 對話框會讓後面測試的鍵盤事件到不了主視窗"""
    yield
    for widget in QApplication.topLevelWidgets():
        if isinstance(widget, QDialog) and widget.isVisible():
            widget.close()


@pytest.fixture(autouse=True)
def _no_dialogs(monkeypatch: pytest.MonkeyPatch) -> None:
    """流程中不可跳任何對話框 (規格: 錯誤就地顯示): 一旦有人呼叫就讓測試失敗"""

    def fail(*_args: object, **_kwargs: object) -> object:
        raise AssertionError("an analysis page opened a dialog")

    for name in ("critical", "warning", "information", "question"):
        monkeypatch.setattr(QMessageBox, name, staticmethod(fail))
    monkeypatch.setattr(QMessageBox, "exec", fail)


def wait_until(condition: Callable[[], bool], timeout: float = 5.0) -> None:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        QCoreApplication.processEvents()
        if condition():
            return
        time.sleep(0.005)
    raise AssertionError("condition not met before timeout")


@pytest.fixture(autouse=True)
def _drain_threads() -> Iterator[None]:
    """測試之間不留背景執行緒 (any_running 會影響下一個測試的「收尾中」判斷)"""
    yield
    wait_until(lambda: not TaskRunner.any_running())


class FakeShell:
    """頁面需要的外殼功能 (記錄被呼叫的次數)"""

    def __init__(self, ref_path: str = "ref_fake.xlsx") -> None:
        self.ref_path = ref_path
        self.log_shown = 0
        self.diagnostics = 0
        self.toasts: list[str] = []

    def toast(self, text: str) -> None:
        self.toasts.append(text)

    def show_log(self) -> None:
        self.log_shown += 1

    def copy_diagnostics(self) -> None:
        self.diagnostics += 1

    def current_ref_path(self) -> str:
        return self.ref_path

    def tool_statuses(self) -> list[ToolStatus]:
        return []

    def open_guide(self) -> None:
        return None


# --- 假資料夾 ---


def make_database(folder: Path, taxdb: bool = True, name: str = "12S_fish_v3") -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    (folder / f"{name}.nal").write_bytes(b"")
    (folder / f"{name}.ndb").write_bytes(b"")
    (folder / f"{name}.00.ndb").write_bytes(b"")  # 附屬檔: 不可出現在下拉
    if taxdb:
        (folder / "taxdb.btd").write_bytes(b"")
        (folder / "taxdb.bti").write_bytes(b"")
    return folder


def make_samples(folder: Path, names: tuple[str, ...] = ("siteA", "siteB")) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    for name in names:
        for mate in ("R1", "R2"):
            (folder / f"{name}_{mate}.fastq").write_bytes(b"")
    return folder


@pytest.fixture
def folders(tmp_path: Path) -> dict[str, str]:
    return {
        "database_dir": str(make_database(tmp_path / "db")),
        "database": "(Combined) 12S_fish_v3",
        "samples": str(make_samples(tmp_path / "samples")),
        "outputs": str(tmp_path / "out"),
    }


@pytest.fixture
def ngs(app: QApplication, state_file: Path) -> Iterator[NgsPage]:
    page = NgsPage(FakeShell())  # type: ignore[arg-type]
    page.show()
    yield page
    page.close()


@pytest.fixture
def sanger(app: QApplication, state_file: Path) -> Iterator[SangerPage]:
    page = SangerPage(FakeShell())  # type: ignore[arg-type]
    page.show()
    yield page
    page.close()


def ready_ngs(page: NgsPage, folders: dict[str, str]) -> None:
    Path(folders["outputs"]).mkdir(parents=True, exist_ok=True)
    page.fill(**folders)


def make_ab1(folder: Path, names: tuple[str, ...]) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    for name in names:
        (folder / f"{name}.ab1").write_bytes(b"")
    return folder


# --- 欄位驗證與動作列文字 ---


def test_empty_page_lists_everything_missing(ngs: NgsPage) -> None:
    assert ngs.action.mode is BarMode.BLOCKED
    assert ngs.action.status_label.text() == "還缺: 資料庫, 樣本資料夾, 輸出資料夾"
    assert not ngs.action.start_button.isEnabled()
    assert ngs.action.start_button.toolTip() == ngs.action.status_label.text()
    assert not ngs.tabs.isTabEnabled(1)


def test_missing_text_follows_what_is_filled(ngs: NgsPage, folders: dict[str, str]) -> None:
    ngs.fill(database_dir=folders["database_dir"], database=folders["database"])
    assert ngs.action.status_label.text() == "還缺: 樣本資料夾, 輸出資料夾"
    ngs.fill(samples=folders["samples"])
    assert ngs.action.status_label.text() == "還缺: 輸出資料夾"
    assert not ngs.action.start_button.isEnabled()


def test_ready_state_enables_start(ngs: NgsPage, folders: dict[str, str]) -> None:
    ready_ngs(ngs, folders)
    assert ngs.action.mode is BarMode.READY
    assert ngs.action.status_label.text() == "可以開始: 2 個樣本"
    assert ngs.action.start_button.isEnabled()
    assert ngs.action.start_button.toolTip() == "Ctrl+Enter"


def test_database_feedback(ngs: NgsPage, tmp_path: Path) -> None:
    field = ngs.database_row.path_field
    assert field is not None
    # 沒有資料庫: 下拉停用, 錯誤回饋, 還缺資料庫
    empty = tmp_path / "empty_db"
    empty.mkdir()
    ngs.fill(database_dir=str(empty))
    assert not ngs.db_combo.isEnabled()
    assert ngs.database_row.feedback.kind is FeedbackKind.ERROR
    assert ngs.database_row.feedback_text == "這個資料夾裡沒有 .nal / .ndb"
    assert "資料庫" in ngs.action.status_label.text()
    # 缺 taxdb: 警告但不擋; .NN.ndb 附屬檔不出現在下拉
    ngs.fill(database_dir=str(make_database(tmp_path / "db2", taxdb=False)))
    assert ngs.db_combo.isEnabled()
    assert [ngs.db_combo.itemText(i) for i in range(ngs.db_combo.count())] == [
        "(Combined) 12S_fish_v3",
        "12S_fish_v3",
    ]
    assert ngs.database_row.feedback.kind is FeedbackKind.WARNING
    assert "taxdb.btd / taxdb.bti" in ngs.database_row.feedback_text
    # 資料夾不存在
    ngs.fill(database_dir=str(tmp_path / "nope"))
    assert ngs.database_row.feedback_text == "資料夾不存在, 請重新選擇"
    assert not ngs.db_combo.isEnabled()


def test_samples_ok_has_expandable_list(ngs: NgsPage, folders: dict[str, str]) -> None:
    ready_ngs(ngs, folders)
    row = ngs.samples_row
    assert row.feedback.kind is FeedbackKind.OK
    assert row.feedback_text == "找到 2 個樣本"
    assert not row.expanded
    row.toggle_list()
    assert row.expanded
    assert row.list_row_count == 2
    assert row.feedback.detail_rows[0] == ("siteA", "siteA_R1.fastq", "siteA_R2.fastq")


def test_pairing_problems_block_start_and_expand(
    ngs: NgsPage, folders: dict[str, str], tmp_path: Path
) -> None:
    samples = Path(folders["samples"])
    (samples / "siteB_R2.fastq").unlink()
    (samples / "notes.fastq").write_bytes(b"")
    ready_ngs(ngs, folders)
    row = ngs.samples_row
    assert row.feedback.kind is FeedbackKind.ERROR
    assert re.search(r", 另有 1 個問題$", row.feedback_text)
    assert row.toggle_button.text() == "查看全部"
    row.toggle_list()
    assert row.list_row_count == 2
    assert ngs.action.status_label.text() == "樣本檔案無法配對"
    assert ngs.action.mode is BarMode.BLOCKED
    assert not ngs.action.start_button.isEnabled()


def test_unreadable_samples_folder_blocks_start(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    def boom(_folder: Path) -> list[Path]:
        raise PermissionError("denied")

    monkeypatch.setattr(ngs_page, "list_sequence_files", boom)
    ready_ngs(ngs, folders)
    assert ngs.samples_row.feedback_text == "無法讀取樣本資料夾: denied"
    assert not ngs.action.start_button.isEnabled()
    assert ngs.action.status_label.text() == "無法讀取樣本資料夾"


def test_missing_samples_folder_is_an_error_not_zero_samples(
    ngs: NgsPage, folders: dict[str, str], tmp_path: Path
) -> None:
    ready_ngs(ngs, folders)
    ngs.fill(samples=str(tmp_path / "gone"))
    assert ngs.samples_row.feedback.kind is FeedbackKind.ERROR
    assert not ngs.action.start_button.isEnabled()
    assert "0" not in ngs.samples_row.feedback_text


def test_outputs_feedback(ngs: NgsPage, folders: dict[str, str]) -> None:
    outputs = Path(folders["outputs"])
    ready_ngs(ngs, folders)
    assert ngs.outputs_row.feedback.kind is FeedbackKind.MUTED
    assert ngs.outputs_row.feedback_text == "資料夾是空的"
    (outputs / "C_quality").mkdir()
    ngs.fill()
    assert ngs.outputs_row.feedback.kind is FeedbackKind.WARNING
    assert ngs.outputs_row.feedback_text == "已有上次的結果, 開始分析時會清除"
    assert ngs.action.start_button.isEnabled()  # 警告不擋開始
    # 其他無關檔案: 沒有提示
    (outputs / "C_quality").rmdir()
    (outputs / "x.txt").write_text("x")
    ngs.fill()
    assert ngs.outputs_row.feedback.kind is FeedbackKind.NONE


def test_outputs_equal_to_samples_is_an_error(ngs: NgsPage, folders: dict[str, str]) -> None:
    ready_ngs(ngs, folders)
    ngs.fill(outputs=folders["samples"])
    assert ngs.outputs_row.feedback.kind is FeedbackKind.ERROR
    assert ngs.outputs_row.feedback_text == "輸出資料夾不能是樣本資料夾"
    assert not ngs.action.start_button.isEnabled()
    assert ngs.action.status_label.text() == "輸出資料夾不能是樣本資料夾"


# --- Sanger 即時回饋 ---


def test_sanger_feedback_and_result_name_hint(
    sanger: SangerPage, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    assert sanger.action.status_label.text() == "還缺: 資料庫, 樣本資料夾, 輸出資料夾"
    samples = make_ab1(tmp_path / "ab1", ("S1", "S2", "S3"))
    outputs = tmp_path / "out"
    outputs.mkdir()
    sanger.fill(samples=str(samples), outputs=str(outputs), database="Teleostei-12S")
    assert sanger.samples_row.feedback_text == "找到 3 個 ab1 檔"
    assert sanger.samples_row.feedback.detail_rows[0] == ("S1", "S1.ab1")
    now = datetime.now()
    assert sanger.outputs_row.feedback_text == f"結果檔名為 {now.month}.{now.day}_N=3.xlsx"
    assert sanger.action.status_label.text() == "可以開始: 3 個樣本"
    assert sanger.summary_label.text() == "Primer: MiFish.fa · 品質修剪 30"


def test_sanger_no_ab1_and_duplicate_ids(sanger: SangerPage, tmp_path: Path) -> None:
    empty = tmp_path / "empty"
    empty.mkdir()
    sanger.fill(samples=str(empty))
    assert sanger.samples_row.feedback_text == "資料夾內沒有 .ab1 檔"
    assert sanger.samples_row.feedback.kind is FeedbackKind.ERROR
    # a.ab1 與 a_Primer-Added.ab1 的樣本編號相同
    dup = make_ab1(tmp_path / "dup", ("a", "a_Primer-Added", "b"))
    sanger.fill(samples=str(dup))
    assert sanger.samples_row.feedback_text == "1 個樣本編號重複"
    assert sanger.samples_row.feedback.detail_rows == (("a",),)
    assert not sanger.action.start_button.isEnabled()


# --- 開始前檢查 ---


@dataclass
class FakeRun:
    """假的分析: 依 script 回報進度; gate 被 set 前停在中間 (測試取消與執行中畫面)"""

    samples: list[Sample] = field(default_factory=lambda: [Sample("a", Path("a1"), Path("a2"))])
    sample_count: int = 1
    gate: threading.Event = field(default_factory=threading.Event)
    result: object = None
    error: BaseException | None = None
    started: threading.Event = field(default_factory=threading.Event)

    def run(self, report: ProgressReporter, cancel: threading.Event) -> object:
        report("步驟 1/9 修剪 Primers: a", 0.0)
        report("步驟 3/9 品質控制: a", 0.25)
        self.started.set()
        while not self.gate.wait(0.01):
            if cancel.is_set():
                raise TaskCancelled
        if cancel.is_set():
            raise TaskCancelled
        if self.error is not None:
            raise self.error
        report("步驟 9/9 整理結果: a", 0.99)
        return self.result


def fake_report(tmp_path: Path) -> AnalysisReport:
    outcome = SampleOutcome("a", SampleStatus.OK, otus=3, species=2, reads=10)
    return AnalysisReport((outcome,), (), tmp_path)


def no_dialog_forms(page: NgsPage) -> None:
    assert not QApplication.activeModalWidget()


@pytest.mark.parametrize(
    ("field_name", "row_name"),
    [("database", "database_row"), ("samples", "samples_row"), ("outputs", "outputs_row")],
)
def test_preflight_error_shows_under_its_field_without_dialog(
    ngs: NgsPage,
    folders: dict[str, str],
    monkeypatch: pytest.MonkeyPatch,
    field_name: str,
    row_name: str,
) -> None:
    ready_ngs(ngs, folders)
    message = "第一行說明:\n第二行細節\n第三行細節"

    def boom(_request: object) -> object:
        raise PreflightError(field_name, "找不到資料庫", message)

    monkeypatch.setattr(ngs_page, "prepare_ngs_run", boom)
    ngs.start_analysis()
    row = getattr(ngs, row_name)
    assert row.feedback.kind is FeedbackKind.ERROR
    assert row.feedback_text == "第一行說明"
    assert row.feedback.detail_rows == (("第二行細節",), ("第三行細節",))
    assert ngs.action.status_label.text() == "無法開始: 找不到資料庫"
    assert ngs.action.start_button.isEnabled()  # 修好後可再按
    assert not ngs.is_running()
    assert row.path_field is not None
    assert row.path_field.property("error") is True
    assert ngs.focusWidget() is row.focus_target() or not ngs.isActiveWindow()
    no_dialog_forms(ngs)
    # 動任何欄位就清掉保留的訊息與欄位錯誤
    ngs.outputs_row.committed.emit("")  # 訊號不經處理: 欄位錯誤仍在
    ngs._on_outputs_changed()
    assert not ngs.action.status_label.text().startswith("無法開始")
    assert row.feedback.kind is not FeedbackKind.ERROR or field_name == "outputs"


@pytest.mark.parametrize("field_name", ["tools", "general"])
def test_tool_and_general_preflight_errors_go_to_action_bar(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch, field_name: str
) -> None:
    ready_ngs(ngs, folders)
    full = "cutadapt: 找不到\nvsearch: 找不到"

    def boom(_request: object) -> object:
        raise PreflightError(field_name, "工具檢查失敗", full)

    monkeypatch.setattr(ngs_page, "prepare_ngs_run", boom)
    ngs.start_analysis()
    assert ngs.action.status_label.text() == "無法開始: 工具檢查失敗"
    assert ngs.action.detail_button.isVisibleTo(ngs)
    ngs.action.toggle_detail()
    assert ngs.action.detail_expanded
    assert ngs.action.detail_edit.toPlainText() == full
    for row in ngs.rows().values():
        assert row.feedback.kind is not FeedbackKind.ERROR
    # 動作列重算 (例如輪詢) 不會收掉使用者展開的詳細內容
    ngs._refresh_action()
    assert ngs.action.detail_expanded


def test_unexpected_error_while_preparing_is_shown_not_raised(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)

    def boom(_request: object) -> object:
        raise RuntimeError("disk exploded")

    monkeypatch.setattr(ngs_page, "prepare_ngs_run", boom)
    ngs.start_analysis()
    assert ngs.action.status_label.text() == "無法開始: 無法開始分析"
    assert ngs.action.detail_edit.toPlainText() == "disk exploded"
    assert not ngs.is_running()


# --- 開始 → 進度 → 完成 ---


def form_locked(page: NgsPage | SangerPage) -> bool:
    """輸入 (路徑欄、選擇鈕、下拉) 全部停用; 回饋行的「查看清單」維持可用 (唯讀資訊)"""
    inputs = [
        w
        for row in page.rows().values()
        for w in (row.path_field, row.browse_button, *row._extras)
        if w is not None
    ]
    assert inputs
    return all(not w.isEnabled() for w in inputs) and all(
        row.toggle_button.isEnabled() for row in page.rows().values()
    )


def test_run_to_completion_switches_to_results(
    ngs: NgsPage, folders: dict[str, str], tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    run = FakeRun(result=fake_report(tmp_path))
    requests: list[NGSRequest] = []

    def prepare(request: NGSRequest) -> FakeRun:
        requests.append(request)
        return run

    monkeypatch.setattr(ngs_page, "prepare_ngs_run", prepare)
    ready_ngs(ngs, folders)
    running: list[bool] = []
    progress: list[object] = []
    finished: list[bool] = []
    ngs.running_changed.connect(running.append)
    ngs.progress_changed.connect(progress.append)
    ngs.finished.connect(finished.append)
    shown: list[object] = []
    monkeypatch.setattr(ngs.results, "show_ngs_report", shown.append)

    ngs.action.start_button.click()
    assert running == [True]
    assert ngs.is_running()
    assert form_locked(ngs)
    assert not ngs.settings_button.isEnabled()
    assert ngs.action.mode is BarMode.RUNNING
    assert ngs.action.cancel_button.isVisibleTo(ngs)
    assert ngs.action.cancel_button.text() == "取消"
    assert ngs.action.elapsed_text.startswith("已執行 00:0")
    # 傳給流程的請求帶著頁面的值與外殼目前的對照表
    request = requests[0]
    assert str(request.samples_dir) == folders["samples"]
    assert request.database_selector == "(Combined) 12S_fish_v3"
    assert request.config.ref_path == "ref_fake.xlsx"

    wait_until(lambda: ngs.action.status_label.text() == "步驟 3/9 品質控制: a")
    assert ngs.action.progress_target == pytest.approx(0.25)
    assert ngs.action.strip.mode is StripMode.RUNNING
    assert ngs.action.strip.current == 2
    assert progress[-1] == pytest.approx(0.25)
    assert ngs.tabs.currentIndex() == 0

    run.gate.set()
    wait_until(lambda: not ngs.is_running())
    assert shown == [run.result]
    assert ngs.tabs.isTabEnabled(1)
    assert ngs.tabs.currentIndex() == 1
    assert ngs.stack.currentIndex() == 1
    assert running == [True, False]
    assert finished == [True]
    assert not form_locked(ngs)
    assert ngs.action.status_label.text() == "分析結束, 看「結果」分頁"
    assert ngs.action.mode is BarMode.FINISHED
    assert ngs.action.start_button.isEnabled()
    assert ngs.action.strip.mode is StripMode.DONE
    # 動欄位後色塊與訊息回到一般狀態
    ngs._on_outputs_changed()
    assert ngs.action.strip.mode is StripMode.IDLE
    assert ngs.action.status_label.text() == "可以開始: 2 個樣本"


def test_report_view_buttons_are_wired_to_the_shell(ngs: NgsPage) -> None:
    ngs.results.open_log_requested.emit()
    ngs.results.report_problem_requested.emit()
    shell = ngs.shell
    assert isinstance(shell, FakeShell)
    assert (shell.log_shown, shell.diagnostics) == (1, 1)


def test_sanger_run_delivers_sanger_report(
    sanger: SangerPage, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    report = SangerReport(1, 1, (), tmp_path / "r.xlsx", None, ())
    run = FakeRun(result=report)
    run.sample_count = 1
    monkeypatch.setattr(sanger_page, "prepare_sanger_run", lambda _r: run)
    samples = make_ab1(tmp_path / "ab1", ("S1",))
    outputs = tmp_path / "out"
    outputs.mkdir()
    sanger.fill(samples=str(samples), outputs=str(outputs), database="Teleostei-COI")
    shown: list[object] = []
    monkeypatch.setattr(sanger.results, "show_sanger_report", shown.append)
    sanger.start_analysis()
    assert next(t for _l, t in sanger.action.strip._steps) == "1 讀取 ab1 檔"
    run.gate.set()
    wait_until(lambda: not sanger.is_running())
    assert shown == [report]
    assert sanger.tabs.currentIndex() == 1


# --- 取消 ---


def test_cancel_flow(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    run = FakeRun()
    monkeypatch.setattr(ngs_page, "prepare_ngs_run", lambda _r: run)
    ready_ngs(ngs, folders)
    finished: list[bool] = []
    running: list[bool] = []
    ngs.finished.connect(finished.append)
    ngs.running_changed.connect(running.append)
    ngs.start_analysis()
    wait_until(run.started.is_set)
    wait_until(lambda: ngs.action.progress_target > 0.2)
    ngs.action.cancel_button.click()
    assert ngs.action.mode is BarMode.CANCELLING
    assert ngs.action.cancel_button.text() == "取消中…"
    assert not ngs.action.cancel_button.isEnabled()
    assert ngs.action.status_label.text() == "取消中: 本步驟結束後停止"
    assert ngs.action.strip.mode is StripMode.CANCELLING
    assert ngs.is_running()  # 還沒結束: 外殼仍視為分析中
    # 取消中再來進度訊息, 文字不會被蓋掉
    ngs._on_progress("步驟 4/9 過濾長度: a", 0.5)
    assert ngs.action.status_label.text() == "取消中: 本步驟結束後停止"
    wait_until(lambda: not ngs.is_running())
    assert finished == [False]
    assert running == [True, False]
    assert ngs.tabs.currentIndex() == 0
    assert not ngs.tabs.isTabEnabled(1)
    assert ngs.action.status_label.text() == "已取消。輸出資料夾內是未完成的中間檔, 請勿使用。"
    assert ngs.action.mode is BarMode.CANCELLED
    assert ngs.action.start_button.isEnabled()
    assert not form_locked(ngs)
    # 保留到下一次操作
    ngs._refresh_action()
    assert ngs.action.mode is BarMode.CANCELLED
    ngs._on_samples_changed()
    assert ngs.action.mode is BarMode.READY


def test_request_stop_cancels_a_running_page(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    run = FakeRun()
    monkeypatch.setattr(ngs_page, "prepare_ngs_run", lambda _r: run)
    ready_ngs(ngs, folders)
    ngs.request_stop()  # 沒在分析: 不做事
    assert not ngs.is_running()
    ngs.start_analysis()
    wait_until(run.started.is_set)
    ngs.request_stop()
    wait_until(lambda: not ngs.is_running())
    assert ngs.action.mode is BarMode.CANCELLED


# --- 失敗 ---


def test_pipeline_failure_goes_to_results_error(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    error = RuntimeError("boom\nsecond line")
    run = FakeRun(error=error)
    monkeypatch.setattr(ngs_page, "prepare_ngs_run", lambda _r: run)
    ready_ngs(ngs, folders)
    errors: list[str] = []
    monkeypatch.setattr(ngs.results, "show_error", errors.append)
    finished: list[bool] = []
    ngs.finished.connect(finished.append)
    ngs.start_analysis()
    run.gate.set()
    wait_until(lambda: not ngs.is_running())
    assert errors == [describe_error(error)] == ["boom"]
    assert ngs.tabs.currentIndex() == 1
    assert ngs.action.status_label.text() == "分析失敗, 看「結果」分頁"
    assert ngs.action.start_button.isEnabled()
    assert finished == [True]


# --- 另一頁分析中 / 收尾中 ---


def test_other_mode_running_disables_start_with_reason(
    ngs: NgsPage, folders: dict[str, str]
) -> None:
    ready_ngs(ngs, folders)
    ngs.on_other_mode_running("Sanger")
    assert not ngs.action.start_button.isEnabled()
    assert ngs.action.status_label.text() == "Sanger 分析進行中"
    assert ngs.action.start_button.toolTip() == ngs.action.status_label.text()
    ngs._start_if_ready()
    assert not ngs.is_running()
    ngs.on_other_mode_running(None)
    assert ngs.action.start_button.isEnabled()


def test_previous_analysis_still_stopping_recovers_by_itself(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    busy = [True]
    monkeypatch.setattr(TaskRunner, "any_running", staticmethod(lambda: busy[0]))
    ngs._refresh_action()
    assert not ngs.action.start_button.isEnabled()
    assert ngs.action.status_label.text() == "上一個分析停止中"
    busy[0] = False
    wait_until(lambda: ngs.action.start_button.isEnabled())
    assert ngs.action.status_label.text() == "可以開始: 2 個樣本"


def test_main_window_blocks_other_page_while_one_runs(
    app: QApplication,
    state_file: Path,
    folders: dict[str, str],
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    ref = tmp_path / "ref_20261212.xlsx"
    ref.write_bytes(b"")
    monkeypatch.setattr(main_window, "find_latest_ref_file", lambda: str(ref))
    monkeypatch.setattr(main_window, "read_reference_date", lambda _p: None)
    info = main_window.StartupInfo(
        AppVersion("abc1234", "main", 0, (), "4.5.0"),
        [ToolStatus(n, Path(n), None, "1", None) for n in ("cutadapt", "vsearch", "blastn")],
        [],
    )
    run = FakeRun()
    monkeypatch.setattr(ngs_page, "prepare_ngs_run", lambda _r: run)
    window = MainWindow(info)
    window.show()
    try:
        ngs_p, sanger_p = window.pages["ngs"], window.pages["sanger"]
        assert isinstance(ngs_p, NgsPage)
        ready_ngs(ngs_p, folders)
        ngs_p.start_analysis()
        assert sanger_p.is_running() is False
        assert isinstance(sanger_p, SangerPage)
        assert sanger_p.action.status_label.text() == "NGS 分析進行中"
        assert not sanger_p.action.start_button.isEnabled()
        assert window.windowTitle().endswith("Trim2Sort") or "NGS" in window.windowTitle()
        run.gate.set()
        wait_until(lambda: not ngs_p.is_running())
        wait_until(lambda: sanger_p.action.status_label.text() != "NGS 分析進行中")
    finally:
        window._rebuilding = True
        window.close()
        QCoreApplication.processEvents()


# --- ui_state ---


def test_saved_fields_are_restored_and_validated(
    app: QApplication, state_file: Path, folders: dict[str, str]
) -> None:
    Path(folders["outputs"]).mkdir()
    ui_state.save_state(
        "ngs",
        {
            "database_path": folders["database_dir"],
            "database_selector": "12S_fish_v3",
            "samples_path": folders["samples"],
            "outputs_path": folders["outputs"],
        },
    )
    page = NgsPage(FakeShell())  # type: ignore[arg-type]
    try:
        assert page.database_row.path_field is not None
        assert page.database_row.path_field.path() == folders["database_dir"]
        assert page.db_combo.currentText() == "12S_fish_v3"
        assert page.samples_row.feedback_text == "找到 2 個樣本"  # 開頁面就驗證
        assert page.action.mode is BarMode.READY
    finally:
        page.close()


def test_missing_saved_folder_is_not_restored(
    app: QApplication, state_file: Path, folders: dict[str, str], tmp_path: Path
) -> None:
    ui_state.save_state(
        "ngs", {"samples_path": str(tmp_path / "gone"), "database_path": folders["database_dir"]}
    )
    page = NgsPage(FakeShell())  # type: ignore[arg-type]
    try:
        assert page.samples_row.path_field is not None
        assert page.samples_row.path_field.path() == ""
        assert page.database_row.path_field is not None
        assert page.database_row.path_field.path() == folders["database_dir"]
    finally:
        page.close()


def test_choices_are_saved_when_chosen_and_when_started(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    Path(folders["outputs"]).mkdir()
    assert ngs.samples_row.path_field is not None
    ngs.samples_row.path_field.set_path(folders["samples"])
    ngs._on_samples_changed()
    assert ui_state.load_state("ngs", ui_state.NGS_FOLDER_KEYS, ()) == {
        "samples_path": folders["samples"]
    }
    ready_ngs(ngs, folders)
    ngs._on_outputs_changed()
    saved = ui_state.load_state("ngs", ui_state.NGS_FOLDER_KEYS, ui_state.NGS_TEXT_KEYS)
    assert saved == {
        "database_path": folders["database_dir"],
        "database_selector": "(Combined) 12S_fish_v3",
        "samples_path": folders["samples"],
        "outputs_path": folders["outputs"],
    }
    # 開始時再存一次: 先清掉再開始
    ui_state.save_state("ngs", {})
    run = FakeRun()
    monkeypatch.setattr(ngs_page, "prepare_ngs_run", lambda _r: run)
    ngs.start_analysis()
    assert ui_state.load_state("ngs", ui_state.NGS_FOLDER_KEYS, ui_state.NGS_TEXT_KEYS) == saved
    run.gate.set()
    wait_until(lambda: not ngs.is_running())


def test_sanger_fields_are_saved_and_restored(
    app: QApplication, state_file: Path, tmp_path: Path
) -> None:
    samples = make_ab1(tmp_path / "ab1", ("S1",))
    outputs = tmp_path / "out"
    outputs.mkdir()
    first = SangerPage(FakeShell())  # type: ignore[arg-type]
    first.fill(samples=str(samples), outputs=str(outputs), database="Teleostei-COI")
    first._on_samples_changed()
    first.close()
    page = SangerPage(FakeShell())  # type: ignore[arg-type]
    try:
        assert page.db_combo.currentText() == "Teleostei-COI"
        assert page.samples_row.feedback_text == "找到 1 個 ab1 檔"
        assert page.summary_label.text() == "Primer: COIF1R1.fa · 品質修剪 30"
    finally:
        page.close()


# --- 設定 ---


def make_dialog(app: QApplication, auto: dict[str, str] | None = None) -> SettingsDialog:
    dialog = SettingsDialog(default_values(), auto or {"cutadapt": "C:\\x\\cutadapt.exe"})
    dialog.show()
    return dialog


def test_settings_validation_shows_errors_under_fields_and_stays_open(app: QApplication) -> None:
    dialog = make_dialog(app)
    dialog.mode_combo.setCurrentIndex(dialog.mode_combo.findData(PRIMER_CUSTOM))
    dialog.forward_edit.setText("ACGTX!")
    dialog.quality_edit.setText("abc")
    dialog.length_edit.setText("-5")
    dialog.reverse_edit.setText("")
    dialog.accept()
    assert dialog.isVisible()  # 有錯不關閉
    for key in ("forward", "reverse", "quality", "length"):
        assert dialog.errors[key].isVisibleTo(dialog), key
    assert "X ! " not in dialog.errors["forward"].text()
    assert "X" in dialog.errors["forward"].text()
    assert "不可空白" in dialog.errors["reverse"].text()
    assert "須為整數" in dialog.errors["quality"].text()
    assert "不可為負數" in dialog.errors["length"].text()
    assert dialog.forward_edit.property("error") is True
    # 修好後可以確定, 錯誤清掉
    dialog.forward_edit.setText("acgt")
    dialog.reverse_edit.setText("TTGA")
    dialog.quality_edit.setText("25")
    dialog.length_edit.setText("100")
    dialog.accept()
    assert dialog.result() == SettingsDialog.DialogCode.Accepted
    values = dialog.values()
    assert (values.forward_primer, values.reverse_primer) == ("ACGT", "TTGA")
    assert (values.quality_threshold, values.length_threshold) == (25, 100)
    assert values.primer_mode == PRIMER_CUSTOM


def test_settings_mifish_locks_primers_and_restores_custom(app: QApplication) -> None:
    dialog = make_dialog(app)
    defaults = default_values()
    assert dialog.forward_edit.isReadOnly()
    dialog.mode_combo.setCurrentIndex(dialog.mode_combo.findData(PRIMER_CUSTOM))
    assert not dialog.forward_edit.isReadOnly()
    dialog.forward_edit.setText("ACGT")
    dialog.mode_combo.setCurrentIndex(dialog.mode_combo.findData(PRIMER_MIFISH))
    assert dialog.forward_edit.text() == defaults.forward_primer
    dialog.mode_combo.setCurrentIndex(dialog.mode_combo.findData(PRIMER_CUSTOM))
    assert dialog.forward_edit.text() == "ACGT"  # 切回自訂時還在


def test_settings_restore_defaults(app: QApplication) -> None:
    dialog = make_dialog(app)
    dialog.mode_combo.setCurrentIndex(dialog.mode_combo.findData(PRIMER_CUSTOM))
    dialog.quality_edit.setText("33")
    dialog.length_edit.setText("abc")
    dialog.accept()
    assert dialog.errors["length"].isVisibleTo(dialog)
    dialog.restore_button.click()
    assert dialog.primer_mode() == PRIMER_MIFISH
    assert dialog.quality_edit.text() == str(default_values().quality_threshold)
    assert not dialog.errors["length"].isVisibleTo(dialog)
    assert dialog.values() == default_values()


def test_tool_rows_show_auto_manual_or_missing(app: QApplication, tmp_path: Path) -> None:
    manual = tmp_path / "vsearch.exe"
    manual.write_bytes(b"")
    dialog = make_dialog(app, {"cutadapt": "C:\\x\\cutadapt.exe", "vsearch": "", "blastn": ""})
    assert dialog.tool_status_text("cutadapt") == "自動偵測"
    assert dialog.tool_status_text("vsearch") == "找不到"  # 查不到就是找不到, 不是空白或預設值
    dialog.tool_fields["vsearch"].setText(str(manual))
    assert dialog.tool_status_text("vsearch") == "手動指定"
    assert dialog.tool_overrides() == {"vsearch": str(manual)}
    dialog.tool_fields["blastn"].setText(str(tmp_path / "missing.exe"))
    assert dialog.tool_status_text("blastn") == "找不到"
    dialog.restore_button.click()
    assert dialog.tool_overrides() == {}


def test_applying_settings_marks_summary_modified(ngs: NgsPage) -> None:
    assert ngs.summary_label.text() == "MiFish-U · Q20 · ≥150 bp"
    values = default_values()
    changed = type(values)(PRIMER_MIFISH, values.forward_primer, values.reverse_primer, 25, 120)
    ngs.apply_settings(changed)
    assert ngs.summary_label.text() == "MiFish-U · Q25 · ≥120 bp · 已修改"
    assert ngs.config.quality_threshold == 25
    ngs.apply_settings(default_values())
    assert ngs.summary_label.text() == "MiFish-U · Q20 · ≥150 bp"
    ngs.apply_settings(
        type(values)(
            PRIMER_MIFISH,
            values.forward_primer,
            values.reverse_primer,
            20,
            150,
            {"vsearch": "D:\\v.exe"},
        )
    )
    assert ngs.summary_label.text().endswith("· 已修改")
    assert ngs.tool_overrides == {"vsearch": "D:\\v.exe"}


def test_settings_are_not_remembered(ngs: NgsPage, state_file: Path) -> None:
    ngs.apply_settings(type(default_values())(PRIMER_CUSTOM, "ACGT", "TTGA", 31, 99))
    ngs._on_outputs_changed()
    assert "Q31" not in (state_file.read_text(encoding="utf-8") if state_file.exists() else "")
    fresh = NgsPage(FakeShell())  # type: ignore[arg-type]
    try:
        assert fresh.config.quality_threshold == NGSConfig().quality_threshold
    finally:
        fresh.close()


def test_open_settings_applies_accepted_values(
    ngs: NgsPage, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(ngs, "auto_tools", lambda: {})

    def accept_with_changes(dialog: SettingsDialog) -> int:
        dialog.quality_edit.setText("27")
        dialog.accept()
        return int(dialog.result())

    monkeypatch.setattr(SettingsDialog, "exec", accept_with_changes)
    ngs.open_settings()
    assert ngs.config.quality_threshold == 27
    assert ngs.summary_label.text().endswith("已修改")
    monkeypatch.setattr(SettingsDialog, "exec", lambda _d: 0)
    ngs.open_settings()  # 取消: 不變
    assert ngs.config.quality_threshold == 27


# --- 色塊與進度 ---


@pytest.mark.parametrize(
    ("fraction", "total", "expected"),
    [
        (0.0, 9, 0),
        (0.1, 9, 0),
        (0.12, 9, 1),
        (0.34, 9, 3),
        (0.99, 9, 8),
        (1.0, 9, 8),
        (0.5, 4, 2),
        (None, 9, 0),
    ],
)
def test_step_index_from_fraction(fraction: float | None, total: int, expected: int) -> None:
    assert step_index_for(fraction, total) == expected


def test_pipeline_strip_cell_states_and_tooltips(app: QApplication) -> None:
    strip = PipelineStrip([("A", "A 修剪 → A_x"), ("B", "B 合併 → B_x"), ("C", "C 品質 → C_x")])
    assert strip.cell_states() == [StepState.TODO] * 3
    strip.set_progress(StripMode.RUNNING, 1)
    assert strip.cell_states() == [StepState.DONE, StepState.NOW, StepState.TODO]
    assert strip.tooltip_at(1) == "B 合併 → B_x"
    strip.set_progress(StripMode.CANCELLING, 1)
    assert strip.cell_states()[1] is StepState.NOW
    strip.set_progress(StripMode.DONE)
    assert strip.cell_states() == [StepState.DONE] * 3
    strip.set_progress(StripMode.IDLE)
    assert strip.cell_states() == [StepState.TODO] * 3
    assert not strip.breathing


def test_strip_breathes_only_while_running_and_stops_after(
    app: QApplication, monkeypatch: pytest.MonkeyPatch
) -> None:
    from src.ui import theme

    monkeypatch.setattr(theme, "animations_enabled", lambda: True)
    strip = PipelineStrip([("A", "a"), ("B", "b")])
    strip.show()
    strip.set_progress(StripMode.RUNNING, 0)
    assert strip.breathing
    strip.set_progress(StripMode.RUNNING, 1)
    strip.set_progress(StripMode.IDLE)
    assert not strip.breathing
    assert strip._opacity == 1.0
    monkeypatch.setattr(theme, "animations_enabled", lambda: False)
    strip.set_progress(StripMode.RUNNING, 0)
    assert not strip.breathing  # 系統關閉動畫: 不呼吸


def test_ngs_strip_tooltips_come_from_steps(ngs: NgsPage) -> None:
    strip = ngs.action.strip
    assert len(strip.cell_states()) == 9
    assert strip.tooltip_at(2) == "C 品質控制 → C_quality"
    i18n.set_language("en")
    english = NgsPage(FakeShell())  # type: ignore[arg-type]
    try:
        assert english.action.strip.tooltip_at(2) == "C Quality control → C_quality"
    finally:
        english.close()


@pytest.mark.parametrize(
    ("seconds", "text"),
    [(0, "00:00"), (59.9, "00:59"), (252, "04:12"), (3600, "1:00:00"), (3725, "1:02:05")],
)
def test_format_elapsed(seconds: float, text: str) -> None:
    assert format_elapsed(seconds) == text


def test_elapsed_label_follows_clock(app: QApplication, state_file: Path) -> None:
    now = [100.0]
    page = NgsPage(FakeShell())  # type: ignore[arg-type]
    try:
        page.action._now = lambda: now[0]
        page.action.set_mode(BarMode.RUNNING, "x")
        page.action.start_clock()
        assert page.action.elapsed_text == "已執行 00:00"
        now[0] = 165.0
        page.action._update_elapsed()
        assert page.action.elapsed_text == "已執行 01:05"
    finally:
        page.close()


# --- 鍵盤與 Tab 順序 ---


def test_tab_order_follows_spec(ngs: NgsPage) -> None:
    chain = ngs.tab_chain
    wanted = [
        ngs.database_row.path_field,
        ngs.database_row.browse_button,
        ngs.db_combo,
        ngs.samples_row.path_field,
        ngs.samples_row.browse_button,
        ngs.outputs_row.path_field,
        ngs.outputs_row.browse_button,
        ngs.action.start_button,
        ngs.action.cancel_button,
        ngs.settings_button,
        ngs.tabs,
    ]
    positions = [chain.index(w) for w in wanted if w is not None]
    assert positions == sorted(positions)
    assert chain[-1] is ngs.tabs
    assert chain[chain.index(ngs.settings_button) + 1] is ngs.tabs


def test_ctrl_enter_only_starts_when_ready(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    run = FakeRun()
    monkeypatch.setattr(ngs_page, "prepare_ngs_run", lambda _r: run)
    ngs._start_if_ready()
    assert not ngs.is_running()  # 還缺欄位
    ready_ngs(ngs, folders)
    ngs._start_if_ready()
    assert ngs.is_running()
    run.gate.set()
    wait_until(lambda: not ngs.is_running())


def test_enter_in_path_field_validates(ngs: NgsPage, folders: dict[str, str]) -> None:
    field = ngs.samples_row.path_field
    assert field is not None
    field.setText(folders["samples"])
    field.returnPressed.emit()
    assert ngs.samples_row.feedback_text == "找到 2 個樣本"


# --- 主視窗: 關閉確認、Tab 順序、快捷鍵、左欄對照表 ---


@pytest.fixture
def window(
    app: QApplication, state_file: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> Iterator[MainWindow]:
    ref = tmp_path / "ref_20261212.xlsx"
    ref.write_bytes(b"")
    monkeypatch.setattr(main_window, "find_latest_ref_file", lambda: str(ref))
    monkeypatch.setattr(main_window, "read_reference_date", lambda _p: datetime.now())
    info = main_window.StartupInfo(
        AppVersion("abc1234", "main", 0, (), "4.5.0"),
        [ToolStatus(n, Path(n), None, "1", None) for n in ("cutadapt", "vsearch", "blastn")],
        [],
    )
    win = MainWindow(info)
    win.show()
    yield win
    win._rebuilding = True  # 收尾: 不跳確認框
    win.close()
    QCoreApplication.processEvents()


def answer_confirm_box(monkeypatch: pytest.MonkeyPatch, choice: str) -> dict[str, object]:
    """取代 QMessageBox 的 exec (不真的跳框): 記下按鈕與預設鍵, 並假裝使用者按了 choice"""
    seen: dict[str, object] = {"opened": 0}

    def fake_exec(box: QMessageBox) -> int:
        seen["opened"] = int(str(seen["opened"])) + 1
        seen["buttons"] = [b.text() for b in box.buttons()]
        default, escape = box.defaultButton(), box.escapeButton()
        seen["default"] = default.text() if default is not None else None
        seen["escape"] = escape.text() if escape is not None else None
        return 0

    def fake_clicked(box: QMessageBox) -> object:
        return next(b for b in box.buttons() if b.text() == choice)

    monkeypatch.setattr(QMessageBox, "exec", fake_exec)
    monkeypatch.setattr(QMessageBox, "clickedButton", fake_clicked)
    return seen


def test_closing_during_analysis_asks_and_keep_is_default(
    window: MainWindow, monkeypatch: pytest.MonkeyPatch
) -> None:
    ngs_p = window.pages["ngs"]
    seen = answer_confirm_box(monkeypatch, "繼續分析")
    stops: list[str] = []
    monkeypatch.setattr(ngs_p, "is_running", lambda: True)
    monkeypatch.setattr(ngs_p, "request_stop", lambda: stops.append("stop"))
    window.close()
    assert seen["opened"] == 1
    assert seen["buttons"] == ["繼續分析", "停止並關閉"]
    assert seen["default"] == "繼續分析", "預設鍵必須是不會中斷分析的那個"
    assert seen["escape"] == "繼續分析"
    assert window.isVisible(), "選繼續分析時視窗不可關閉"
    assert stops == []


def test_closing_during_analysis_stop_requests_cancel(
    window: MainWindow, monkeypatch: pytest.MonkeyPatch
) -> None:
    ngs_p = window.pages["ngs"]
    answer_confirm_box(monkeypatch, "停止並關閉")
    stops: list[str] = []
    monkeypatch.setattr(ngs_p, "is_running", lambda: True)
    monkeypatch.setattr(ngs_p, "request_stop", lambda: stops.append("stop"))
    window.close()
    assert stops == ["stop"]
    assert not window.isVisible()


def test_closing_when_idle_does_not_ask(
    window: MainWindow, monkeypatch: pytest.MonkeyPatch
) -> None:
    seen = answer_confirm_box(monkeypatch, "停止並關閉")
    window.close()
    assert seen["opened"] == 0
    assert not window.isVisible()


def focus_chain(window: MainWindow, start: QWidget) -> list[QWidget]:
    """從 start 起依 Tab 順序走一圈, 只留看得到且 Tab 鍵會停的元件"""
    chain: list[QWidget] = []
    current = start.nextInFocusChain()
    while current is not None and current is not start and len(chain) < 500:
        if current.isVisibleTo(window) and current.focusPolicy() & Qt.FocusPolicy.TabFocus:
            chain.append(current)
        current = current.nextInFocusChain()
    return [start, *chain]


def test_tab_order_in_whole_window_puts_rail_and_status_bar_last(window: MainWindow) -> None:
    """規格 3.5: 表單 -> 開始 -> 設定 -> 分頁列, 然後才是左欄與狀態列 (實際走一圈焦點鏈)"""
    ngs_p = window.pages["ngs"]
    assert isinstance(ngs_p, NgsPage)
    first = ngs_p.database_row.path_field
    assert first is not None
    chain = focus_chain(window, first)
    page_order = [
        first,
        ngs_p.database_row.browse_button,
        ngs_p.db_combo,
        ngs_p.samples_row.path_field,
        ngs_p.samples_row.browse_button,
        ngs_p.outputs_row.path_field,
        ngs_p.outputs_row.browse_button,
        ngs_p.action.start_button,
        ngs_p.settings_button,
        ngs_p.tabs,
    ]
    positions = [chain.index(w) for w in page_order if w is not None]
    assert positions == sorted(positions)
    rail_positions = [i for i, w in enumerate(chain) if window.rail.isAncestorOf(w)]
    assert len(rail_positions) >= 8, "左欄的類型項、補充表、更換、三個連結、語言鈕都要在焦點鏈上"
    assert min(rail_positions) > chain.index(ngs_p.tabs)
    log_position = chain.index(window.log_button)
    assert log_position > max(rail_positions)
    assert not any(window.pages["sanger"].isAncestorOf(w) for w in chain), "沒顯示的頁面不可在鏈上"
    # 焦點鏈走完一圈後, 狀態列的 Log 鈕是最後一個
    assert chain[-1] is window.log_button or chain[-1] is ngs_p.scroll_area


def test_ctrl_enter_key_event_starts_analysis(
    window: MainWindow, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ngs_p = window.pages["ngs"]
    assert isinstance(ngs_p, NgsPage)
    run = FakeRun()
    monkeypatch.setattr(ngs_page, "prepare_ngs_run", lambda _r: run)
    window.activateWindow()
    assert QTest.qWaitForWindowActive(window)
    field = ngs_p.samples_row.path_field
    assert field is not None
    field.setFocus()
    assert QApplication.focusWidget() is field
    QTest.keyClick(field, Qt.Key.Key_Return, Qt.KeyboardModifier.ControlModifier)
    assert not ngs_p.is_running(), "欄位還沒填完, Ctrl+Enter 不可開始"
    ready_ngs(ngs_p, folders)
    QTest.keyClick(field, Qt.Key.Key_Return, Qt.KeyboardModifier.ControlModifier)
    assert ngs_p.is_running()
    run.gate.set()
    wait_until(lambda: not ngs_p.is_running())


def test_supplement_button_creates_empty_table_with_headers(
    window: MainWindow, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    target = tmp_path / "docs" / "custom_ref.xlsx"
    opened: list[object] = []
    monkeypatch.setattr(main_window, "get_user_ref_path", lambda: target)
    monkeypatch.setattr(main_window.os, "startfile", opened.append, raising=False)
    assert not target.exists()
    window.rail.ref_card.supplement_button.click()
    assert opened == [target]
    header = [cell.value for cell in load_workbook(target).active[1]]
    assert header == list(REF_COLUMNS)
    assert load_workbook(target).active.max_row == 1, "新建的補充表只有欄名"
    # 已存在時不可覆蓋
    target.write_bytes(target.read_bytes())
    before = target.stat().st_mtime_ns
    window.rail.ref_card.supplement_button.click()
    assert target.stat().st_mtime_ns == before
    assert len(opened) == 2


def test_changing_ref_table_reaches_ngs_config_and_sanger_request(
    window: MainWindow,
    folders: dict[str, str],
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    new_ref = tmp_path / "other" / "ref_custom.xlsx"
    new_ref.parent.mkdir()
    new_ref.write_bytes(b"")
    monkeypatch.setattr(
        main_window.QFileDialog,
        "getOpenFileName",
        staticmethod(lambda *_a, **_k: (str(new_ref), "")),
    )
    window.rail.ref_card.change_button.click()
    assert window.current_ref_path() == str(new_ref)
    assert window.rail.ref_card.name_label.toolTip() == str(new_ref)
    assert window.rail.ref_card.manual_label.isVisibleTo(window), "手動選擇要標示出來"

    ngs_p, sanger_p = window.pages["ngs"], window.pages["sanger"]
    assert isinstance(ngs_p, NgsPage) and isinstance(sanger_p, SangerPage)
    ngs_requests: list[NGSRequest] = []
    sanger_requests: list[object] = []
    monkeypatch.setattr(
        ngs_page, "prepare_ngs_run", lambda request: (ngs_requests.append(request), FakeRun())[1]
    )
    monkeypatch.setattr(
        sanger_page,
        "prepare_sanger_run",
        lambda request: (sanger_requests.append(request), FakeRun())[1],
    )
    ready_ngs(ngs_p, folders)
    ngs_p.start_analysis()
    assert [r.config.ref_path for r in ngs_requests] == [str(new_ref)]
    ngs_run = ngs_p._run
    assert isinstance(ngs_run, FakeRun)
    ngs_run.gate.set()
    wait_until(lambda: not ngs_p.is_running())

    samples = make_ab1(tmp_path / "ab1", ("S1",))
    outputs = tmp_path / "sanger_out"
    outputs.mkdir()
    sanger_p.fill(samples=str(samples), outputs=str(outputs), database="Teleostei-12S")
    sanger_p.start_analysis()
    assert [getattr(r, "ref_path", None) for r in sanger_requests] == [str(new_ref)]
    sanger_run = sanger_p._run
    assert isinstance(sanger_run, FakeRun)
    sanger_run.gate.set()
    wait_until(lambda: not sanger_p.is_running())


# --- 語言 ---


def texts(widget: QWidget) -> list[str]:
    result = [w.text() for w in widget.findChildren(QLabel)]
    result += [w.text() for w in widget.findChildren(QPushButton)]
    return [t for t in result if t]


def test_english_pages_and_dialog_have_no_chinese(
    app: QApplication, state_file: Path, folders: dict[str, str]
) -> None:
    i18n.set_language("en")
    page = NgsPage(FakeShell())  # type: ignore[arg-type]
    sanger_p = SangerPage(FakeShell())  # type: ignore[arg-type]
    try:
        Path(folders["outputs"]).mkdir(exist_ok=True)
        page.fill(**folders)
        page.samples_row.toggle_list()
        dialog = page.make_settings_dialog()
        for widget in (page, sanger_p, dialog):
            leftovers = [t for t in texts(widget) if CJK.search(t)]
            assert not leftovers, leftovers
        assert page.action.status_label.text() == "Ready: 2 samples"
        assert page.action.start_button.text() == "Analyze"
        assert (
            sanger_p.action.status_label.text()
            == "Missing: Database, Samples folder, Output folder"
        )
    finally:
        page.close()
        sanger_p.close()


# --- 設計審查修正 ---


def _results_page(page: NgsPage) -> int:
    stack = page.results._stack
    assert stack is not None
    return stack.currentIndex()


def test_new_run_clears_and_disables_results_tab(
    ngs: NgsPage, folders: dict[str, str], tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from src.ui.results_view import PAGE_EMPTY, PAGE_REPORT

    first = FakeRun(result=fake_report(tmp_path))
    first.gate.set()
    second = FakeRun(result=fake_report(tmp_path))
    runs = iter([first, second])
    monkeypatch.setattr(ngs_page, "prepare_ngs_run", lambda _r: next(runs))
    ready_ngs(ngs, folders)
    ngs.start_analysis()
    wait_until(lambda: not ngs.is_running())
    assert ngs.tabs.isTabEnabled(1) and ngs.tabs.currentIndex() == 1
    assert _results_page(ngs) == PAGE_REPORT
    # 再開始一次: 結果分頁立刻清空並停用, 畫面回到「分析」分頁
    ngs.start_analysis()
    assert ngs.is_running()
    assert not ngs.tabs.isTabEnabled(1)
    assert ngs.tabs.currentIndex() == 0
    assert _results_page(ngs) == PAGE_EMPTY
    # 取消後維持停用 (輸出資料夾裡只剩未完成的檔案)
    wait_until(second.started.is_set)
    ngs.cancel_analysis()
    wait_until(lambda: not ngs.is_running())
    assert not ngs.tabs.isTabEnabled(1)
    assert _results_page(ngs) == PAGE_EMPTY
    assert ngs.action.strip.mode is StripMode.CANCELLED


def test_cancelled_strip_keeps_finished_cells_and_marks_the_stopped_one(app: QApplication) -> None:
    strip = PipelineStrip([(c, c) for c in "ABCDE"])
    strip.set_progress(StripMode.CANCELLED, 2)
    assert strip.cell_states() == [StepState.DONE, StepState.DONE] + [StepState.TODO] * 3
    assert not strip.breathing


def test_idle_strip_uses_quiet_colors_and_running_restores_them(app: QApplication) -> None:
    from PySide6.QtGui import QColor

    from src.ui import tokens

    strip = PipelineStrip([("A", "a"), ("B", "b")])
    _bg, text, edge = strip._shown[0]
    assert (edge, text) == (QColor(tokens.STEP_IDLE_EDGE), QColor(tokens.STEP_IDLE_TEXT))
    strip.set_progress(StripMode.RUNNING, 0)
    strip._color_anim.stop()
    strip._shown = list(strip._to)
    assert strip._shown[1][2] == QColor(tokens.STEP_TODO_EDGE)


def test_strip_pauses_breathing_when_hidden_and_restarts_from_full_opacity(
    app: QApplication, monkeypatch: pytest.MonkeyPatch
) -> None:
    from src.ui import theme

    monkeypatch.setattr(theme, "animations_enabled", lambda: True)
    strip = PipelineStrip([("A", "a"), ("B", "b")])
    strip.show()
    strip.set_progress(StripMode.RUNNING, 0)
    assert strip.breathing
    strip._on_breathe(0.7)
    strip.hide()
    assert not strip.breathing
    assert strip._opacity == 1.0
    strip.show()
    assert strip.breathing
    assert strip._opacity == 1.0
    # 視窗最小化 (offscreen 平台不一定送 hide 事件, 直接走視窗狀態分支)
    monkeypatch.setattr(strip.window(), "isMinimized", lambda: True)
    strip._sync_breathe()
    assert not strip.breathing


def test_ready_text_is_ink_not_muted(ngs: NgsPage, folders: dict[str, str]) -> None:
    ready_ngs(ngs, folders)
    assert ngs.action.status_label.property("tone") == "default"
    ngs.fill(samples="")
    assert ngs.action.status_label.property("tone") == "muted"


def test_empty_feedback_hides_its_row_and_steps_have_one_gap(
    ngs: NgsPage, folders: dict[str, str]
) -> None:
    from src.ui.tokens import SPACE

    assert ngs.form_layout.spacing() == SPACE["xxl"]
    assert ngs.samples_row._feedback_box.isHidden()
    ready_ngs(ngs, folders)
    assert not ngs.samples_row._feedback_box.isHidden()
    # 「查看清單」緊接在說明文字後面, 不貼右緣
    QCoreApplication.processEvents()
    text, toggle = ngs.samples_row._text, ngs.samples_row.toggle_button
    assert toggle.geometry().left() - text.geometry().right() <= SPACE["sm"] + 1


def test_secondary_buttons_do_not_keep_focus_after_a_mouse_click(
    ngs: NgsPage, folders: dict[str, str]
) -> None:
    from src.ui.widgets import make_button

    for role in ("secondary", "text", "rail", "rail_link", "status"):
        assert make_button("x", role).focusPolicy() == Qt.FocusPolicy.TabFocus
    ready_ngs(ngs, folders)
    toggle = ngs.samples_row.toggle_button
    QTest.mouseClick(toggle, Qt.MouseButton.LeftButton)
    assert ngs.samples_row.expanded, "點擊要照常作用"
    assert ngs.window().focusWidget() is not toggle
    # 程式主動給焦點 (開始前檢查失敗) 仍然有效
    toggle.setFocus()
    assert ngs.window().focusWidget() is toggle


def test_primary_button_fades_without_touching_the_style_sheet(
    app: QApplication, monkeypatch: pytest.MonkeyPatch
) -> None:
    from src.ui import theme
    from src.ui.widgets import PrimaryButton

    monkeypatch.setattr(theme, "animations_enabled", lambda: True)
    button = PrimaryButton("go")
    button.show()
    button._fade_to("#FFE45C")
    assert button.fading
    button._apply(button._anim.endValue())
    assert button.styleSheet() == "", "插值不可逐格 setStyleSheet (會重算整顆按鈕的樣式)"
    QTest.mousePress(button, Qt.MouseButton.LeftButton)
    QTest.mouseRelease(button, Qt.MouseButton.LeftButton)
    assert not button.fading


def test_path_fields_use_native_separators(ngs: NgsPage, folders: dict[str, str]) -> None:
    import sys

    if sys.platform != "win32":
        pytest.skip("分隔符號只在 Windows 轉換")
    field = ngs.samples_row.path_field
    assert field is not None
    forward = Path(folders["samples"]).as_posix()
    ngs.fill(samples=forward)
    assert "/" not in field.text() and "/" not in field.path()
    # 使用者貼上正斜線路徑: 確認後欄位改成反斜線
    field.setText(forward)
    field.editingFinished.emit()
    assert field.text() == field.path() and "/" not in field.text()


def test_banner_detail_is_capped_at_four_lines_and_links_are_short(app: QApplication) -> None:
    from src.ui.tokens import ANALYSIS_SIZE, SIZE, SPACE, TYPE
    from src.ui.widgets import Banner

    banner = Banner("warning", "t", "\n".join(f"line {i}" for i in range(10)))
    assert banner.detail_edit is not None and banner.detail_button is not None
    expected = ANALYSIS_SIZE["banner_detail_lines"] * TYPE["body"].line + 2 * SPACE["sm"]
    assert banner.detail_edit.height() == expected
    banner.show()
    assert banner.detail_button.height() <= SIZE["banner_link_h"] + 2


def test_tab_row_has_a_baseline_and_focus_ring_in_the_theme(ngs: NgsPage) -> None:
    from src.ui import theme, tokens

    tab_row = ngs.tabs.parent()
    assert tab_row is not None and tab_row.objectName() == "TabRow"
    assert ngs.tabs.tabRect(0).width() >= tokens.SIZE["tab_min_w"]
    qss = theme.build_qss()
    assert "outline: none" not in qss
    focus_rule = next(line for line in qss.splitlines() if line.startswith("QTabBar::tab:focus"))
    assert f"solid {tokens.FOCUS}" in focus_rule


def test_ctrl_o_opens_the_result_folder_only_on_the_results_tab(
    ngs: NgsPage, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from src.ui import results_view

    opened: list[Path] = []
    monkeypatch.setattr(results_view, "open_path", opened.append)
    ngs.activateWindow()
    assert QTest.qWaitForWindowActive(ngs)
    ngs.results.show_ngs_report(fake_report(tmp_path))
    QTest.keyClick(ngs, Qt.Key.Key_O, Qt.KeyboardModifier.ControlModifier)
    assert opened == [], "在「分析」分頁不作用"
    ngs._show_results_tab()
    QTest.keyClick(ngs, Qt.Key.Key_O, Qt.KeyboardModifier.ControlModifier)
    assert opened == [tmp_path]


def test_database_dir_field_says_what_to_enter(ngs: NgsPage, sanger: SangerPage) -> None:
    field = ngs.database_row.path_field
    assert field is not None
    assert field.placeholderText() == "資料庫所在的資料夾"
    samples_field = ngs.samples_row.path_field
    assert samples_field is not None and samples_field.placeholderText() == "尚未選擇"


SETTINGS_TOOLS = {"cutadapt": "C:/x/cutadapt.exe", "vsearch": "C:/x/vsearch.exe", "blastn": ""}


def test_settings_dialog_scrolls_on_a_shorter_screen(
    app: QApplication, monkeypatch: pytest.MonkeyPatch
) -> None:
    class Short:
        def availableGeometry(self) -> QRect:
            return QRect(0, 0, 1366, 400)

    monkeypatch.setattr(SettingsDialog, "screen", lambda _self: Short())
    dialog = SettingsDialog(default_values(), SETTINGS_TOOLS)
    dialog.show()
    QCoreApplication.processEvents()
    assert dialog.height() <= 400
    assert dialog._scroll.verticalScrollBar().isVisible()
    assert (
        dialog.ok_button.mapTo(dialog, dialog.ok_button.rect().bottomLeft()).y() <= dialog.height()
    )
    dialog.close()


def test_settings_dialog_tool_rows_and_mono_primers(app: QApplication) -> None:
    tools = {
        "cutadapt": "C:\\a\\bin\\cutadapt.exe",
        "vsearch": "C:\\a\\bin\\vsearch.exe",
        "blastn": "",
    }
    dialog = SettingsDialog(default_values(), tools)
    dialog.show()
    QCoreApplication.processEvents()
    assert dialog.forward_edit.font().family() in MONO_FAMILIES, "Primer 序列要用等寬字型"
    edit = dialog.tool_fields["cutadapt"]
    assert edit.cursorPosition() == len(edit.text()), "顯示路徑的結尾 (執行檔名)"
    assert tools["cutadapt"] in edit.toolTip()
    assert dialog.tool_status["cutadapt"].isHidden(), "自動偵測是正常狀態, 不佔一行"
    assert not dialog.tool_status["blastn"].isHidden(), "找不到要顯示"
    edit.setText("C:\\elsewhere\\cutadapt.exe")
    assert dialog.tool_status["cutadapt"].isHidden() is False
    dialog.close()


# 版面高度和字型有關, offscreen 平台沒有任何系統字型 (量出來的字寬不是真的), 所以這組檢查在子行程用真實視窗平台量
REAL_FONT_SCAN = r"""
import json, sys, tempfile
from pathlib import Path
sys.path.insert(0, sys.argv[1])
from PySide6.QtCore import QCoreApplication, QRect
from PySide6.QtWidgets import QApplication
from src.ui.analysis import BarMode
from src.ui.ngs_page import NgsPage
from src.ui.settings_dialog import SettingsDialog, default_values
from src.ui.theme import apply_theme
from src.ui.tokens import SIZE
from src.utils import i18n, ui_state

ui_state.STATE_FILE = Path(tempfile.mkdtemp()) / "s.json"
app = QApplication([])
apply_theme(app)


class Shell:
    def toast(self, t): pass
    def show_log(self): pass
    def copy_diagnostics(self): pass
    def current_ref_path(self): return ""
    def tool_statuses(self): return []
    def open_guide(self): pass


class Screen545:
    def availableGeometry(self):
        return QRect(0, 0, 1092, 545)


SettingsDialog.screen = lambda self: Screen545()
result = {"bar": {}, "dialog": {}}
for lang in ("en", "zh"):
    i18n.set_language(lang)
    page = NgsPage(Shell())
    page.resize(SIZE["window_min_w"] - SIZE["rail_w"], 480)
    page.show()
    texts = {
        "running": i18n.tr("步驟 {number}/{total} {label}: {name}", number=8, total=9,
                           label=i18n.tr("BLAST 比對"), name="site10"),
        "cancelling": i18n.tr("取消中: 本步驟結束後停止"),
        "cancelled": i18n.tr("已取消。輸出資料夾內是未完成的中間檔, 請勿使用。"),
    }
    modes = {"running": BarMode.RUNNING, "cancelling": BarMode.CANCELLING, "cancelled": BarMode.CANCELLED}
    for name, mode in modes.items():
        page.action.set_mode(mode, texts[name], "warning")
        if mode is BarMode.RUNNING:
            page.action.start_clock(252)
        QCoreApplication.processEvents()
        label = page.action.status_label
        extra = page.action.elapsed_label.sizeHint().height() if mode is not BarMode.CANCELLED else 0
        result["bar"][f"{lang}-{name}"] = [label.heightForWidth(label.width()), extra]
    page.close()
    tools = {"cutadapt": "C:/x/cutadapt.exe", "vsearch": "C:/x/vsearch.exe", "blastn": ""}
    dialog = SettingsDialog(default_values(), tools)
    dialog.show()
    QCoreApplication.processEvents()
    plain = [dialog.height(), dialog._scroll.verticalScrollBar().isVisible()]
    dialog.mode_combo.setCurrentIndex(1)
    dialog.forward_edit.setText("GTC!X"); dialog.reverse_edit.setText("AC#")
    dialog.quality_edit.setText("abc"); dialog.length_edit.setText("-")
    dialog.accept()
    QCoreApplication.processEvents()
    shown = all(not dialog.errors[k].isHidden() for k in ("forward", "reverse", "quality", "length"))
    result["dialog"][lang] = [plain, [dialog.height(), shown, dialog.ok_button.mapTo(dialog, dialog.ok_button.rect().bottomLeft()).y()]]
    dialog.close()
from PySide6.QtGui import QColor, QImage, QPainter
from PySide6.QtWidgets import QPushButton
from PySide6.QtCore import Qt
from src.ui import theme


def ink(image):
    return sum(255 - image.pixelColor(x, y).red() for x in range(image.width()) for y in range(image.height()))


result["ink"] = {}
for text in ("開啟", "選擇", "log", "Open"):
    button = QPushButton(text)
    button.setFixedSize(200, 30)
    button.setStyleSheet("QPushButton{border:none;background:white;color:black;font-size:13px;font-weight:600}")
    button.ensurePolished()
    qss = QImage(200, 30, QImage.Format.Format_RGB32)
    qss.fill(QColor("white"))
    button.render(qss)
    painted = QImage(200, 30, QImage.Format.Format_RGB32)
    painted.fill(QColor("white"))
    painter = QPainter(painted)
    painter.setFont(theme.font("button"))
    painter.setPen(QColor("black"))
    painter.drawText(painted.rect(), Qt.AlignmentFlag.AlignCenter, text)
    painter.end()
    result["ink"][text] = [ink(qss), ink(painted)]
print("RESULT=" + json.dumps(result))
"""


def test_real_font_layout_action_bar_dialog_and_text_weight(tmp_path: Path) -> None:
    """英文 900 寬: 動作列狀態文字最多兩行 (含第二行的經過時間放得進動作列); 設定對話框在可用高 545 的螢幕放得下;
    自繪按鈕字的粗細與 QSS 按鈕相同

    用真實視窗平台在子行程量 (見上方說明); 沒有桌面可用時略過。
    """
    import json
    import subprocess
    import sys

    from src.ui.tokens import SIZE, SPACE

    root = Path(__file__).resolve().parent.parent
    env = {k: v for k, v in os.environ.items() if k != "QT_QPA_PLATFORM"}
    run = subprocess.run(
        [sys.executable, "-X", "utf8", "-c", REAL_FONT_SCAN, str(root)],
        cwd=root,
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=120,
        check=False,
    )
    if run.returncode != 0:
        pytest.skip(f"真實視窗平台不可用: {run.stderr[-200:]}")
    line = next(ln for ln in run.stdout.splitlines() if ln.startswith("RESULT="))
    result = json.loads(line.removeprefix("RESULT="))
    status_max = SIZE["action_bar_h"] - 2 * SPACE["md"]
    assert result["bar"], "沒量到任何狀態: 檢查可能沒有真的在量"
    for name, (status_h, elapsed_h) in result["bar"].items():
        assert status_h <= status_max, (name, status_h)
        assert status_h + elapsed_h <= SIZE["action_bar_h"], (name, status_h, elapsed_h)
    # 自繪 (QPainter) 的 600 字重與 QSS 按鈕的筆畫墨量相同 (審查懷疑自繪會落回細體; 中英文實測都相同)
    assert result["ink"]
    for text, (qss_ink, painted_ink) in result["ink"].items():
        assert qss_ink > 0 and painted_ink == pytest.approx(qss_ink, rel=0.05), text
    for language, (plain, broken) in result["dialog"].items():
        assert plain[0] <= 545, (
            language,
            plain,
        )  # 超過螢幕可用高度時表單自己捲動, 按鈕不會被擠出去
        height, errors_shown, ok_bottom = broken
        assert errors_shown and height <= 545 and ok_bottom <= height, (language, broken)
