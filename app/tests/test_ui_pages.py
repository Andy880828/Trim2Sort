"""分析頁 (NGS / Sanger) 與設定對話框的測試

不需要人操作: 用 offscreen 平台建立 QApplication; prepare_*_run、run()、warm_database 一律換成假物件,
不會執行任何真的分析、不讀任何資料庫檔。結果分頁 (results_view) 由另一組測試負責, 這裡用同介面的替身。
依字寬的版面斷言 (英文 900x540 不截字、對話框高度) 在子行程用真實視窗平台量 (offscreen 沒有系統字型)。
"""

from collections.abc import Callable, Iterator
from dataclasses import dataclass, field
from itertools import pairwise
import json
import os
from pathlib import Path
import threading
import time
from typing import cast

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import (
    QCoreApplication,
    QMimeData,
    QPointF,
    Qt,
    QUrl,
    Signal,
    qInstallMessageHandler,
)
from PySide6.QtGui import QDropEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QDialog, QMessageBox, QWidget

from src.ngs import AnalysisReport, NGSRequest, Sample, SampleOutcome, SampleStatus
from src.primers import COI_F1R1, MIFISH_U, PrimerSet, save_custom_primers
from src.run_config import RecordedSample, RunSettings, write_run_file
from src.sanger import SangerConfig, SangerReport, SangerRequest
from src.ui import analysis, fish_lines, main_window, ngs_page, sanger_page
from src.ui.analysis import (
    ActionBar,
    BarMode,
    FeedbackKind,
    RefRow,
    StepRow,
    format_elapsed,
    step_index_for,
)
from src.ui.fish_lines import Mood, Say
from src.ui.ngs_page import NgsPage, WarmState
from src.ui.page_base import TAB_ANALYSIS, TAB_RESULTS, RefState, RefStatus
from src.ui.paint import BadgeState
from src.ui.sanger_page import SangerPage
from src.ui.settings_dialog import (
    SANGER_PROFILE,
    SettingsDialog,
    SettingsValues,
    default_values,
    sanger_default_values,
)
from src.ui.theme import apply_theme
from src.ui.tokens import SIZE
from src.ui.widgets import PathField
from src.ui.worker import TaskRunner
from src.utils import i18n, ui_state
from src.utils.background import PreflightError, ProgressReporter, TaskCancelled
from src.utils.tools import ToolStatus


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
    """流程中不可跳任何對話框 (錯誤就地顯示在頁面上): 一旦有人呼叫就讓測試失敗"""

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


# --- 替身 ---


class FakeShell:
    """頁面需要的外殼功能 (記錄被呼叫的次數)"""

    def __init__(self) -> None:
        self.ref_path = "ref_fake.xlsx"
        self.log_shown = 0
        self.diagnostics = 0
        self.supplements_opened = 0
        self.ref_changes = 0
        self.supplements: int | None = 1
        self.status: RefStatus | None = None
        self.status_text = "產生於 {date}"

    def show_log(self) -> None:
        self.log_shown += 1

    def copy_diagnostics(self) -> None:
        self.diagnostics += 1

    def current_ref_path(self) -> str:
        return self.ref_path

    def ref_status(self) -> RefStatus:
        if self.status is not None:
            return self.status
        text = i18n.tr(self.status_text, date="2026-12-09")
        return RefStatus(RefState.OK, text, None, None, "ref_20261212.xlsx")

    def change_ref(self) -> None:
        self.ref_changes += 1

    def use_ref(self, path: str) -> None:
        self.ref_path = path

    def open_supplement(self) -> None:
        self.supplements_opened += 1

    def supplement_count(self) -> int | None:
        return self.supplements

    def tool_statuses(self) -> list[ToolStatus]:
        return []

    def open_guide(self) -> None:
        return None

    def is_compact(self) -> bool:
        return False


class FakeResults(QWidget):
    """結果分頁的替身 (介面同 results_view.ResultsView): 記錄呼叫, 內容由測試設定"""

    open_log_requested = Signal()
    report_problem_requested = Signal()
    back_requested = Signal()
    say_changed = Signal()

    def __init__(self, kind: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.kind = kind
        self.content: tuple[object, ...] | None = None
        self.calls: list[tuple[object, ...]] = []
        self.compact: bool | None = None
        self.toasts: list[str] = []
        self.said: Say | None = None
        self._bar = QWidget()

    def show_ngs_report(self, report: object, elapsed_seconds: float | None = None) -> None:
        self.content = ("report", report)
        self.calls.append(("ngs", report, elapsed_seconds))

    def show_sanger_report(self, report: object, elapsed_seconds: float | None = None) -> None:
        self.content = ("report", report)
        self.calls.append(("sanger", report, elapsed_seconds))

    def show_error(
        self, message: str, stopped_at: str | None = None, elapsed_seconds: float | None = None
    ) -> None:
        self.content = ("error", message, stopped_at)
        self.calls.append(("error", message, stopped_at))

    def clear(self) -> None:
        self.content = None
        self.calls.append(("clear",))

    def has_content(self) -> bool:
        return self.content is not None

    def sample_count(self) -> int | None:
        return 10 if self.content and self.content[0] == "report" else None

    def header_fact(self) -> str:
        return "用時 18:32"

    def say(self) -> Say | None:
        return self.said

    def bottom_bar(self) -> QWidget:
        return self._bar

    def open_result_folder(self) -> None:
        self.calls.append(("open",))

    def set_compact(self, compact: bool) -> None:
        self.compact = compact

    def show_toast(self, text: str) -> None:
        self.toasts.append(text)


@pytest.fixture(autouse=True)
def _fake_results(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(analysis, "ResultsView", FakeResults)


class FakeWarm:
    """資料庫預讀的替身: 記錄呼叫; gate 沒被 set 前 warm_database 停住 (測試「預讀中」)"""

    def __init__(self) -> None:
        self.calls: list[tuple[str, str]] = []
        self.warmed: list[list[Path]] = []
        self.cancels: list[threading.Event] = []
        self.gate = threading.Event()
        self.gate.set()
        self.fail = False
        self.active = 0
        self.max_active = 0
        self.lock = threading.Lock()

    def database_files(self, database_dir: Path, selector: str) -> list[Path]:
        self.calls.append((str(database_dir), selector))
        return [database_dir / f"{selector}.ndb"]

    def warm_database(
        self, files: list[Path], cancel: threading.Event | None = None, report: object = None
    ) -> int:
        with self.lock:
            self.active += 1
            self.max_active = max(self.max_active, self.active)
        try:
            if cancel is not None:
                self.cancels.append(cancel)
            while not self.gate.wait(0.01):
                if cancel is not None and cancel.is_set():
                    break
            if self.fail:
                raise OSError("disk gone")
            self.warmed.append(list(files))
            return 0
        finally:
            with self.lock:
                self.active -= 1


@pytest.fixture(autouse=True)
def warm(monkeypatch: pytest.MonkeyPatch) -> FakeWarm:
    fake = FakeWarm()
    monkeypatch.setattr(ngs_page, "database_files", fake.database_files)
    monkeypatch.setattr(ngs_page, "warm_database", fake.warm_database)
    return fake


@dataclass
class FakeRun:
    """假的分析: 依 script 回報進度; gate 被 set 前停在中間 (測試取消與執行中畫面)"""

    samples: list[Sample] = field(default_factory=lambda: [Sample("a", Path("a1"), Path("a2"))])
    sample_count: int = 1
    gate: threading.Event = field(default_factory=threading.Event)
    result: object = None
    error: BaseException | None = None
    started: threading.Event = field(default_factory=threading.Event)
    positions: list[tuple[int, int, int]] = field(default_factory=lambda: [(3, 1, 4)])

    def run(self, report: ProgressReporter, cancel: threading.Event) -> object:
        report("步驟 1/9 修剪 Primers：a", 0.0)
        for step, done, total in self.positions:
            fraction = (step - 1 + done / total) / 9
            cast("Callable[..., None]", report)("步驟 x", fraction, (step, done, total))
        self.started.set()
        while not self.gate.wait(0.01):
            if cancel.is_set():
                raise TaskCancelled
        if cancel.is_set():
            raise TaskCancelled
        if self.error is not None:
            raise self.error
        report("步驟 9/9 整理結果：a", 0.99)
        return self.result


def fake_report(tmp_path: Path) -> AnalysisReport:
    outcome = SampleOutcome("a", SampleStatus.OK, otus=3, species=2, reads=10)
    return AnalysisReport((outcome,), (), tmp_path)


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


def make_samples(folder: Path, names: tuple[str, ...] = ("SXT-3aL-1", "ZB-3aU-1")) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    for name in names:
        for mate in ("R1", "R2"):
            (folder / f"{name}_{mate}.fastq").write_bytes(b"")
    return folder


def make_ab1(folder: Path, names: tuple[str, ...]) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    for name in names:
        (folder / f"{name}.ab1").write_bytes(b"")
    return folder


@pytest.fixture
def folders(tmp_path: Path) -> dict[str, str]:
    return {
        "database_dir": str(make_database(tmp_path / "db")),
        "database": "(Combined) 12S_fish_v3",
        "samples": str(make_samples(tmp_path / "samples")),
        "outputs": str(tmp_path / "out_1203"),
    }


@pytest.fixture
def shell() -> FakeShell:
    return FakeShell()


@pytest.fixture
def ngs(app: QApplication, state_file: Path, shell: FakeShell) -> Iterator[NgsPage]:
    page = NgsPage(shell)  # type: ignore[arg-type]
    page.show()
    yield page
    page.close()


@pytest.fixture
def sanger(app: QApplication, state_file: Path, shell: FakeShell) -> Iterator[SangerPage]:
    page = SangerPage(shell)  # type: ignore[arg-type]
    page.show()
    yield page
    page.close()


def ready_ngs(page: NgsPage, folders: dict[str, str]) -> None:
    Path(folders["outputs"]).mkdir(parents=True, exist_ok=True)
    page.fill(**folders)


def results_of(page: NgsPage | SangerPage) -> FakeResults:
    assert isinstance(page.results, FakeResults)
    return page.results


def start_fake(
    page: NgsPage, monkeypatch: pytest.MonkeyPatch, run: FakeRun, now: list[float] | None = None
) -> None:
    """用假的 prepare_ngs_run 開始分析 (now 給的話, 頁面用這個時鐘)"""
    monkeypatch.setattr(ngs_page, "prepare_ngs_run", lambda _request: run)
    if now is not None:
        page._now = lambda: now[0]
    page.start_analysis()
    assert page.is_running()
    wait_until(run.started.is_set)
    QCoreApplication.processEvents()


# --- 欄位驗證與動作列文字 ---


def test_empty_page_lists_everything_missing(ngs: NgsPage) -> None:
    assert ngs.action.mode is BarMode.BLOCKED
    assert ngs.action.status_text == "還缺：BLAST 資料庫、樣本資料夾、輸出資料夾"
    assert not ngs.action.start_button.isEnabled()
    assert not ngs.tabs()[1].enabled
    assert ngs.say().line_id == "blank-1"
    assert ngs.say().mood is Mood.IDLE
    # 第一個沒完成的步驟是黃色 (now), 其餘是未到
    assert [row.state for row in ngs.rows().values()] == [
        BadgeState.NOW,
        BadgeState.TODO,
        BadgeState.TODO,
    ]


def test_missing_text_and_say_follow_what_is_filled(ngs: NgsPage, folders: dict[str, str]) -> None:
    ngs.fill(database_dir=folders["database_dir"], database=folders["database"])
    assert ngs.action.status_text == "還缺：樣本資料夾、輸出資料夾"
    assert "half-4" in fish_lines.form_candidates(
        "ngs", ngs.missing_fields()
    )  # 缺輸出資料夾: 候選有提醒清舊結果
    assert ngs.say().line_id in ("half-1", "half-2", "half-4")
    ngs.fill(samples=folders["samples"])
    assert ngs.action.status_text == "還缺：輸出資料夾"
    assert not ngs.action.start_button.isEnabled()
    assert ngs.say().line_id in fish_lines.form_candidates("ngs", ngs.missing_fields())
    ngs.fill(database_dir="")
    assert ngs.say().line_id in ("half-1", "half-2", "half-3", "half-4")


def test_ready_state_enables_start_and_says_ready(ngs: NgsPage, folders: dict[str, str]) -> None:
    ready_ngs(ngs, folders)
    assert ngs.action.mode is BarMode.READY
    assert ngs.action.status_text == "可以開始 2 個樣本 → out_1203"
    assert ngs.action.status.parts[0] == ("strong", "可以開始")  # 粗體狀態詞 + 灰色事實
    assert ngs.action.start_button.isEnabled()
    assert ngs.say().line_id == "ready-1"
    assert all(row.state is BadgeState.DONE for row in ngs.rows().values())
    assert ngs.header_fact() == "MiFish-U · Q20 · ≥150 bp"
    assert ngs.params_row.value == "MiFish-U · Q20 · ≥150 bp"


def test_database_feedback(ngs: NgsPage, tmp_path: Path) -> None:
    # 沒有資料庫: 下拉停用, 錯誤回饋, 還缺資料庫
    empty = tmp_path / "empty_db"
    empty.mkdir()
    ngs.fill(database_dir=str(empty))
    assert not ngs.db_combo.isEnabled()
    assert ngs.database_row.feedback.kind is FeedbackKind.ERROR
    assert ngs.database_row.feedback_text == "這個資料夾裡沒有 .nal / .ndb"
    assert "資料庫" in ngs.action.status_text
    # 缺 taxdb: 警告但不擋; .NN.ndb 附屬檔不出現在下拉
    ngs.fill(database_dir=str(make_database(tmp_path / "db2", taxdb=False)))
    assert ngs.db_combo.isEnabled()
    assert [ngs.db_combo.itemText(i) for i in range(ngs.db_combo.count())] == [
        "(Combined) 12S_fish_v3",
        "12S_fish_v3",
    ]
    assert ngs.database_row.feedback.kind is FeedbackKind.WARNING
    assert "taxdb.btd / taxdb.bti" in ngs.database_row.feedback_text
    # 完整的資料庫: 回報找到幾個
    ngs.fill(database_dir=str(make_database(tmp_path / "db3")))
    assert ngs.database_row.feedback.kind is FeedbackKind.OK
    assert ngs.database_row.feedback_text == "找到 2 個 BLAST 資料庫"
    # 資料夾不存在
    ngs.fill(database_dir=str(tmp_path / "nope"))
    assert ngs.database_row.feedback_text == "資料夾不存在，請重新選擇"
    assert not ngs.db_combo.isEnabled()


def test_samples_ok_has_expandable_list(ngs: NgsPage, folders: dict[str, str]) -> None:
    ready_ngs(ngs, folders)
    row = ngs.samples_row
    assert row.feedback.kind is FeedbackKind.OK
    assert row.feedback_text == "找到 2 個樣本"
    assert row.toggle_button.text() == "查看清單"
    assert not row.expanded
    row.toggle_list()
    assert row.expanded
    assert row.list_row_count == 2
    assert row.toggle_button.text() == "收合"
    assert row.feedback.detail_rows[0] == (
        "SXT-3aL-1",
        "_R1.fastq",
        "_R2.fastq",
    )  # R1 / R2 只列樣本名之後的部分
    row.toggle_list()
    assert not row.expanded


def test_pairing_problems_block_start_and_expand(ngs: NgsPage, folders: dict[str, str]) -> None:
    samples = Path(folders["samples"])
    (samples / "ZB-3aU-1_R2.fastq").unlink()
    (samples / "notes.fastq").write_bytes(b"")
    ready_ngs(ngs, folders)
    row = ngs.samples_row
    assert row.feedback.kind is FeedbackKind.ERROR
    assert row.feedback_text.endswith("，另有 1 個問題")
    assert row.toggle_button.text() == "查看全部"
    row.toggle_list()
    assert row.list_row_count == 2
    assert ngs.action.status_text == "樣本檔案無法配對"
    assert ngs.action.mode is BarMode.BLOCKED
    assert not ngs.action.start_button.isEnabled()
    assert row.state is BadgeState.ERROR


def test_unreadable_samples_folder_blocks_start(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    def boom(_folder: Path) -> list[Path]:
        raise PermissionError("denied")

    monkeypatch.setattr(ngs_page, "list_sequence_files", boom)
    ready_ngs(ngs, folders)
    assert ngs.samples_row.feedback_text == "無法讀取樣本資料夾：denied"
    assert not ngs.action.start_button.isEnabled()
    assert ngs.action.status_text == "無法讀取樣本資料夾"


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
    assert ngs.outputs_row.feedback_text == "已有上次的結果，開始分析時會清除"
    assert ngs.action.start_button.isEnabled()  # 警告不擋開始
    (outputs / "C_quality").rmdir()
    (outputs / "x.txt").write_text("x")
    ngs.fill()
    assert ngs.outputs_row.feedback.kind is FeedbackKind.NONE


def test_outputs_equal_to_samples_is_an_error(ngs: NgsPage, folders: dict[str, str]) -> None:
    ready_ngs(ngs, folders)
    ngs.fill(outputs=folders["samples"])
    assert ngs.outputs_row.feedback_text == "輸出資料夾不可與樣本資料夾相同"
    assert not ngs.action.start_button.isEnabled()
    assert ngs.action.status_text == "輸出資料夾不可與樣本資料夾相同"


def fill_sanger_database(page: SangerPage, tmp_path: Path) -> None:
    """Sanger 用與 NGS 同一種 BLAST 資料庫資料夾 (同一個 make_database)"""
    page.fill(database_dir=str(make_database(tmp_path / "db")), database="12S_fish_v3")


def test_sanger_feedback_and_result_name_hint(sanger: SangerPage, tmp_path: Path) -> None:
    samples = make_ab1(tmp_path / "ab1", ("SXT-01", "SXT-02"))
    out = tmp_path / "out"
    out.mkdir()
    fill_sanger_database(sanger, tmp_path)
    sanger.fill(samples=str(samples), outputs=str(out))
    assert sanger.samples_row.feedback_text == "找到 2 個 ab1 檔"
    assert sanger.samples_row.feedback.detail_rows[0] == ("SXT-01", "SXT-01.ab1")
    assert sanger.outputs_row.feedback.kind is FeedbackKind.MUTED
    assert sanger.outputs_row.feedback_text.endswith("_N=2.xlsx")
    assert sanger.action.mode is BarMode.READY
    assert sanger.header_fact() == "Primer：MiFish-U · 品質修剪 Q30"
    assert sanger.params_row.clickable  # 與 NGS 一樣可以開設定
    assert sanger.db_combo.currentText() == "12S_fish_v3"
    assert sanger.database_row.feedback_text == "找到 2 個 BLAST 資料庫"


def test_sanger_database_rows_are_the_ngs_rows(
    sanger: SangerPage, ngs: NgsPage, tmp_path: Path
) -> None:
    """兩頁的 BLAST 資料庫列是同一套: 同一個資料夾得到同樣的下拉與回饋 (只差標題用字)"""
    folder = str(make_database(tmp_path / "db", taxdb=False))
    for page in (sanger, ngs):
        page.fill(database_dir=folder)
    assert [sanger.db_combo.itemText(i) for i in range(sanger.db_combo.count())] == [
        ngs.db_combo.itemText(i) for i in range(ngs.db_combo.count())
    ]
    assert sanger.database_row.feedback == ngs.database_row.feedback
    assert len(sanger.input_rows()) == len(ngs.input_rows()) == 4
    assert sanger.database_row.title == "BLAST 資料庫資料夾"
    assert sanger.choice_row.title == "使用的 BLAST 資料庫"


def test_sanger_database_path_blast_cannot_read_blocks_on_the_field(
    sanger: SangerPage, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Windows 上 BLAST 讀不到含中文的路徑: 欄位下方直接說明, 不必等按下開始"""
    monkeypatch.setattr("src.utils.path_utils.is_windows", lambda: True)
    samples = make_ab1(tmp_path / "ab1", ("SXT-01",))
    out = tmp_path / "out"
    out.mkdir()
    sanger.fill(
        database_dir=str(make_database(tmp_path / "資料庫")),
        samples=str(samples),
        outputs=str(out),
    )
    assert sanger.database_row.feedback.kind is FeedbackKind.ERROR
    assert sanger.database_row.feedback_text == (
        "BLAST 資料庫資料夾的路徑含中文或其他非英文字元，Windows 上的 BLAST 讀不到"
    )
    assert not sanger.db_combo.isEnabled()
    assert not sanger.action.start_button.isEnabled()
    assert (
        sanger.action.status_text
        == "BLAST 資料庫資料夾的路徑含中文或其他非英文字元，Windows 上的 BLAST 讀不到"
    )


def test_sanger_no_ab1_and_duplicate_ids(sanger: SangerPage, tmp_path: Path) -> None:
    empty = tmp_path / "empty"
    empty.mkdir()
    fill_sanger_database(sanger, tmp_path)
    sanger.fill(samples=str(empty))
    assert sanger.samples_row.feedback_text == "資料夾內沒有 .ab1 檔"
    assert not sanger.action.start_button.isEnabled()
    dup = make_ab1(tmp_path / "dup", ("A", "A_Primer-Added"))
    sanger.fill(samples=str(dup))
    assert sanger.samples_row.feedback_text == "1 個樣本編號重複"
    assert sanger.samples_row.toggle_button.text() == "查看全部"


# --- 開始前檢查 ---


def test_preflight_error_shows_under_its_field_without_dialog(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)

    def refuse(_request: NGSRequest) -> object:
        raise PreflightError("outputs", "輸出資料夾不可用", "第一行說明:\n第二行細節")

    monkeypatch.setattr(ngs_page, "prepare_ngs_run", refuse)
    ngs.start_analysis()
    assert not ngs.is_running()
    row = ngs.outputs_row
    assert row.feedback.kind is FeedbackKind.ERROR
    assert row.feedback_text == "第一行說明"
    assert row.toggle_button.text() == "詳細"
    assert row.state is BadgeState.ERROR
    assert ngs.action.status_text == "無法開始：輸出資料夾不可用"
    assert ngs.action.mode is BarMode.BLOCKED  # 欄位錯誤: 按了一定會失敗, 按鈕停用到使用者改欄位
    assert not ngs.action.start_button.isEnabled()
    assert not ngs.is_ready()
    assert row.browse_button is not None and ngs.focusWidget() is not row.browse_button  # 不搶焦點
    assert ngs.say().line_id == "form-error-1"  # 蝦虎不再說「都齊了」
    # 動任何欄位: 錯誤訊息清掉
    ngs.fill(outputs=folders["outputs"])
    assert row.feedback.kind is not FeedbackKind.ERROR


def test_tool_and_general_preflight_errors_go_to_action_bar(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    for field_name, title in (("tools", "工具檢查失敗"), ("general", "無法開始分析")):

        def refuse(_request: NGSRequest, f: str = field_name, t: str = title) -> object:
            raise PreflightError(f, t, "原因\n更多")

        monkeypatch.setattr(ngs_page, "prepare_ngs_run", refuse)
        ngs.start_analysis()
        assert ngs.action.status_text == f"無法開始：{title}"
        assert all(row.feedback.kind is not FeedbackKind.ERROR for row in ngs.rows().values())


def test_unexpected_error_while_preparing_is_shown_not_raised(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)

    def boom(_request: NGSRequest) -> object:
        raise RuntimeError("disk exploded")

    monkeypatch.setattr(ngs_page, "prepare_ngs_run", boom)
    ngs.start_analysis()
    assert not ngs.is_running()
    assert ngs.action.status_text == "無法開始：無法開始分析"


# --- 執行、取消、結束 ---


def test_run_to_completion_switches_to_results(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    ready_ngs(ngs, folders)
    run = FakeRun(result=fake_report(tmp_path))
    events: list[object] = []
    ngs.running_changed.connect(lambda r: events.append(("running", r)))
    ngs.finished.connect(lambda notify: events.append(("finished", notify)))
    start_fake(ngs, monkeypatch, run)
    # 分析中: 表單換成進度面板, 結果分頁停用, 動作列是取消
    assert ngs.run_view.isVisible() and not ngs.form_view.isVisible()
    assert ngs.action.mode is BarMode.RUNNING
    assert ngs.action.cancel_button.isEnabled() and ngs.action.cancel_button.isVisibleTo(ngs.action)
    assert not ngs.tabs()[1].enabled
    assert results_of(ngs).calls == [("clear",)]
    run.gate.set()
    wait_until(lambda: not ngs.is_running())
    assert events == [("running", True), ("running", False), ("finished", True)]
    assert results_of(ngs).calls[-1][0] == "ngs"
    assert ngs.current_tab() == TAB_RESULTS
    assert ngs.results.isVisible() and not ngs.form_view.isVisible()
    tabs = {t.key: t for t in ngs.tabs()}
    assert tabs[TAB_RESULTS].enabled and tabs[TAB_RESULTS].count == 10
    assert ngs.content_width() == SIZE["col_wide"]
    assert ngs.header_fact() == "用時 18:32"  # 結果分頁的事實取自結果元件


def test_elapsed_seconds_are_passed_to_the_report(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    ready_ngs(ngs, folders)
    now = [1000.0]
    run = FakeRun(result=fake_report(tmp_path))
    start_fake(ngs, monkeypatch, run, now)
    now[0] += 125.0
    run.gate.set()
    wait_until(lambda: not ngs.is_running())
    assert results_of(ngs).calls[-1] == ("ngs", run.result, 125.0)


def test_sanger_run_delivers_sanger_report(
    sanger: SangerPage, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    samples = make_ab1(tmp_path / "ab1", ("SXT-01",))
    out = tmp_path / "out"
    out.mkdir()
    fill_sanger_database(sanger, tmp_path)
    sanger.fill(samples=str(samples), outputs=str(out))
    report = SangerReport(1, 1, (), tmp_path / "x.xlsx", None, ())
    run = FakeRun(result=report, sample_count=1)
    requests: list[SangerRequest] = []
    monkeypatch.setattr(
        sanger_page, "prepare_sanger_run", lambda request: (requests.append(request), run)[1]
    )
    sanger.apply_settings(SettingsValues(COI_F1R1, 20, None, {"blastn": "C:/b.exe"}))
    sanger.start_analysis()
    wait_until(run.started.is_set)
    assert sanger.progress.per_sample is False  # Sanger 沒有每樣本進度
    (request,) = requests
    assert request.database_dir == tmp_path / "db"
    assert request.database_selector == "12S_fish_v3"
    assert request.config == SangerConfig(COI_F1R1, 20)
    assert request.tool_overrides == {"blastn": "C:/b.exe"}
    assert sanger.run_summary.items[0] == ("BLAST 資料庫", "12S_fish_v3")
    run.gate.set()
    wait_until(lambda: not sanger.is_running())
    assert results_of(sanger).calls[-1][0] == "sanger"


def test_cancel_flow(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    run = FakeRun()
    now = [1000.0]
    seen: list[object] = []
    ngs.finished.connect(lambda notify: seen.append(notify))
    start_fake(ngs, monkeypatch, run, now)
    now[0] += 65.0
    ngs.cancel_analysis()
    assert ngs.action.mode is BarMode.CANCELLING
    assert ngs.action.status_text == "取消中 這一步做完就停"
    assert ngs.action.cancel_button.text() == "取消中…"
    assert not ngs.action.cancel_button.isEnabled()
    assert ngs.progress.meta == "取消中，等這一步跑完"
    assert ngs.say().mood is Mood.CANCELLING and ngs.say().line_id == "cancelling-1"
    wait_until(lambda: not ngs.is_running())
    assert seen == [False]  # 取消不提醒使用者
    assert ngs.action.mode is BarMode.CANCELLED
    assert ngs.action.status_text == "已取消 停在 C · 品質控制 · 已執行 01:05"
    assert ngs.action.start_button.isEnabled()
    assert ngs.say().line_id == "cancelled-1"
    assert ngs.form_view.isVisible() and not ngs.run_view.isVisible()
    assert not ngs.tabs()[1].enabled
    # 動任何欄位: 取消訊息清掉
    ngs.fill()
    assert ngs.action.mode is BarMode.READY
    assert ngs.say().line_id == "ready-1"


def test_request_stop_cancels_a_running_page(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ngs.request_stop()  # 沒在跑: 不做事
    ready_ngs(ngs, folders)
    start_fake(ngs, monkeypatch, FakeRun())
    ngs.request_stop()
    wait_until(lambda: not ngs.is_running())
    assert ngs.action.mode is BarMode.CANCELLED


def test_pipeline_failure_goes_to_results_error(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    run = FakeRun(error=RuntimeError("blastn crashed"))
    notified: list[object] = []
    ngs.finished.connect(notified.append)
    start_fake(ngs, monkeypatch, run)
    run.gate.set()
    wait_until(lambda: not ngs.is_running())
    last = results_of(ngs).calls[-1]
    assert last[0] == "error" and "blastn crashed" in str(last[1])
    assert last[2] == "C · 品質控制"  # 停在哪一步
    assert ngs.current_tab() == TAB_RESULTS
    assert notified == [True]
    ngs.say_changed.emit()
    assert ngs.say().mood is Mood.FAIL  # 結果元件沒有句子時用流程錯誤那句


def test_results_say_comes_from_the_results_view(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    ready_ngs(ngs, folders)
    run = FakeRun(result=fake_report(tmp_path))
    start_fake(ngs, monkeypatch, run)
    run.gate.set()
    wait_until(lambda: not ngs.is_running())
    said = Say(Mood.DONE, "done-1", "好了")
    results_of(ngs).said = said
    assert ngs.say() == said
    ngs.set_current_tab(TAB_ANALYSIS)
    assert ngs.say().line_id == "ready-1"
    assert not ngs.results.isVisible() and ngs.form_view.isVisible()
    assert ngs.content_width() == SIZE["col_form"]


def test_results_signals_are_wired_to_the_shell(ngs: NgsPage, shell: FakeShell) -> None:
    results_of(ngs).open_log_requested.emit()
    results_of(ngs).report_problem_requested.emit()
    assert (shell.log_shown, shell.diagnostics) == (1, 1)
    results_of(ngs).content = ("error", "x", None)
    ngs.set_current_tab(TAB_RESULTS)
    assert ngs.current_tab() == TAB_RESULTS
    results_of(ngs).back_requested.emit()
    assert ngs.current_tab() == TAB_ANALYSIS


def test_results_tab_needs_content_and_a_finished_run(ngs: NgsPage) -> None:
    ngs.set_current_tab(TAB_RESULTS)  # 沒有結果: 不切
    assert ngs.current_tab() == TAB_ANALYSIS
    assert [(t.key, t.count, t.enabled) for t in ngs.tabs()] == [
        (TAB_ANALYSIS, None, True),
        (TAB_RESULTS, None, False),
    ]


def test_new_run_clears_and_disables_results_tab(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    ready_ngs(ngs, folders)
    first = FakeRun(result=fake_report(tmp_path))
    start_fake(ngs, monkeypatch, first)
    first.gate.set()
    wait_until(lambda: not ngs.is_running())
    assert ngs.tabs()[1].enabled
    ngs.set_current_tab(TAB_ANALYSIS)
    second = FakeRun(result=fake_report(tmp_path))
    start_fake(ngs, monkeypatch, second)
    assert not ngs.tabs()[1].enabled
    assert ngs.current_tab() == TAB_ANALYSIS
    assert not results_of(ngs).has_content()
    second.gate.set()
    wait_until(lambda: not ngs.is_running())


def test_other_mode_running_disables_start_with_reason(
    ngs: NgsPage, folders: dict[str, str]
) -> None:
    ready_ngs(ngs, folders)
    ngs.on_other_mode_running("Sanger 分析")
    assert ngs.action.status_text == "Sanger 分析 分析進行中"
    assert not ngs.action.start_button.isEnabled()
    ngs.on_other_mode_running(None)
    assert ngs.action.start_button.isEnabled()


def test_previous_analysis_still_stopping_recovers_by_itself(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    blocker = threading.Event()
    stuck = TaskRunner()
    stuck.start(lambda _report, _cancel: blocker.wait(5))
    ngs.fill()
    assert ngs.action.status_text == "上一個分析停止中"
    assert not ngs.action.start_button.isEnabled()
    blocker.set()
    wait_until(lambda: ngs.action.mode is BarMode.READY)


# --- 每樣本進度、蝦虎句子、標頭 ---


@pytest.mark.parametrize(
    ("fraction", "total", "expected"),
    [
        (None, 9, 0),
        (0.0, 9, 0),
        (7 / 9, 9, 7),
        (8 / 9, 9, 8),
        (0.99, 9, 8),
        (1.0, 9, 8),
        (0.5, 4, 2),
    ],
)
def test_step_index_from_fraction(fraction: float | None, total: int, expected: int) -> None:
    assert step_index_for(fraction, total) == expected


@pytest.mark.parametrize(
    ("seconds", "text"), [(0, "00:00"), (59.9, "00:59"), (768, "12:48"), (3725, "1:02:05")]
)
def test_format_elapsed(seconds: float, text: str) -> None:
    assert format_elapsed(seconds) == text


def test_per_sample_progress_follows_the_reported_position(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    run = FakeRun(positions=[(8, 6, 10)])  # 第 8 步, 已處理 6 個 → 正在做第 7 個 (共 10)
    start_fake(ngs, monkeypatch, run)
    assert ngs.progress.sample == (7, 10)
    assert ngs.progress.current == 7 and ngs.progress.title == "H · BLAST 比對"
    assert ngs.progress.meta == "第 8/9 步"
    assert ngs.action.status_text == "分析中 · 樣本 7/10"
    assert ngs.header_fact().startswith("已執行 ")
    run.gate.set()
    wait_until(lambda: not ngs.is_running())


def test_sanger_progress_has_steps_but_no_sample_numbers(
    sanger: SangerPage, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    samples = make_ab1(tmp_path / "ab1", ("SXT-01",))
    out = tmp_path / "out"
    out.mkdir()
    fill_sanger_database(sanger, tmp_path)
    sanger.fill(samples=str(samples), outputs=str(out))

    class StepRun(FakeRun):
        def run(self, report: ProgressReporter, cancel: threading.Event) -> object:
            report("步驟 2/4 修剪", 0.25)
            self.started.set()
            self.gate.wait(5)
            return self.result

    run = StepRun(sample_count=1)
    monkeypatch.setattr(sanger_page, "prepare_sanger_run", lambda _request: run)
    now = [1000.0]
    sanger._now = lambda: now[0]
    sanger.start_analysis()
    wait_until(run.started.is_set)
    wait_until(lambda: sanger.progress.current == 1)
    assert sanger.progress.sample is None
    assert sanger.progress.meta == "第 2/4 步"
    assert sanger.action.status_text == "分析中 · 第 2/4 步"
    now[0] += 9  # 開跑句只講 8 秒
    assert sanger.say().line_id == "S2-1"
    run.gate.set()
    run.result = SangerReport(1, 1, (), tmp_path / "x.xlsx", None, ())
    wait_until(lambda: not sanger.is_running())


def test_running_say_follows_step_and_time(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    now = [1000.0]
    run = FakeRun(positions=[(3, 1, 2)])
    start_fake(ngs, monkeypatch, run, now)
    assert (ngs.say().mood, ngs.say().line_id) == (Mood.WORK, "start-1")
    now[0] += 9
    ngs._publish()
    assert ngs.say().line_id == "C-1"
    now[0] += 20
    assert ngs.say().line_id == "C-2"  # 這一步滿 20 秒
    now[0] += 40  # 距上次進度 69 秒
    assert (ngs.say().mood, ngs.say().line_id) == (Mood.WAIT, "wait-1")
    ngs.cancel_analysis()
    assert ngs.say().line_id == "cancelling-1"
    wait_until(lambda: not ngs.is_running())


def test_say_changes_emit_say_changed_only_when_different(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    now = [1000.0]
    run = FakeRun(positions=[(3, 1, 2)])
    start_fake(ngs, monkeypatch, run, now)
    count: list[int] = []
    ngs.say_changed.connect(lambda: count.append(1))
    ngs._tick()
    ngs._tick()
    assert count == []  # 同一句: 不重複發訊號
    now[0] += 9
    ngs._tick()
    assert count == [1]
    run.gate.set()
    wait_until(lambda: not ngs.is_running())


def test_header_fact_is_elapsed_while_running(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    now = [1000.0]
    run = FakeRun()
    start_fake(ngs, monkeypatch, run, now)
    now[0] += 768
    assert ngs.header_fact() == "已執行 12:48"
    seen: list[int] = []
    ngs.header_changed.connect(lambda: seen.append(1))
    ngs._tick()
    assert seen == [1]
    run.gate.set()
    wait_until(lambda: not ngs.is_running())
    assert ngs.header_fact() == "用時 18:32"  # 結束後在結果分頁
    ngs.set_current_tab(TAB_ANALYSIS)
    assert ngs.header_fact() == "MiFish-U · Q20 · ≥150 bp"


# --- 資料庫預讀 ---


def test_warm_starts_when_database_is_chosen_and_changes_cancel_the_old_one(
    ngs: NgsPage, folders: dict[str, str], warm: FakeWarm
) -> None:
    warm.gate.clear()
    assert warm.calls == []  # 還沒選好: 不預讀
    ready_ngs(ngs, folders)
    wait_until(lambda: len(warm.cancels) == 1)
    assert warm.calls == [(folders["database_dir"], "(Combined) 12S_fish_v3")]
    assert ngs._warm_state is WarmState.WARMING
    first_cancel = warm.cancels[0]
    # 換資料庫: 前一個被取消, 新的在前一個結束後才開始 (同時只有一個)
    ngs.db_combo.setCurrentIndex(1)
    assert first_cancel.is_set()
    warm.gate.set()
    wait_until(lambda: ngs._warm_state is WarmState.DONE)
    assert warm.calls[-1][1] == "12S_fish_v3"
    assert warm.max_active == 1
    # 資料庫沒變: 重新驗證不會再預讀一次
    calls = len(warm.calls)
    ngs.fill()
    assert len(warm.calls) == calls


def test_warm_failure_is_logged_and_does_not_block_the_analysis(
    ngs: NgsPage,
    folders: dict[str, str],
    warm: FakeWarm,
    monkeypatch: pytest.MonkeyPatch,
    caplog: pytest.LogCaptureFixture,
    tmp_path: Path,
) -> None:
    warm.fail = True
    ready_ngs(ngs, folders)
    wait_until(lambda: ngs._warm_state is WarmState.DONE)
    assert any("預讀失敗" in record.getMessage() for record in caplog.records)
    run = FakeRun(result=fake_report(tmp_path))
    start_fake(ngs, monkeypatch, run)
    run.gate.set()
    wait_until(lambda: not ngs.is_running())


def test_analysis_does_not_wait_for_the_warm_up_and_blast_says_the_cache_line(
    ngs: NgsPage, folders: dict[str, str], warm: FakeWarm, monkeypatch: pytest.MonkeyPatch
) -> None:
    warm.gate.clear()
    ready_ngs(ngs, folders)
    wait_until(lambda: len(warm.cancels) == 1)
    assert ngs.is_ready()  # 預讀還沒完成也能開始
    now = [1000.0]
    run = FakeRun(positions=[(8, 0, 2)])
    start_fake(ngs, monkeypatch, run, now)
    now[0] += 9
    assert ngs.say().line_id == "H-2"  # BLAST 步驟且預讀未完成: 蝦虎先講第一次要讀資料庫
    assert ngs.say().mood is Mood.WORK
    warm.gate.set()
    wait_until(lambda: ngs._warm_state is WarmState.DONE)
    assert ngs.say().line_id == "H-1"
    run.gate.set()
    wait_until(lambda: not ngs.is_running())


def test_cache_line_only_applies_to_the_blast_step(
    ngs: NgsPage, folders: dict[str, str], warm: FakeWarm, monkeypatch: pytest.MonkeyPatch
) -> None:
    warm.gate.clear()
    ready_ngs(ngs, folders)
    wait_until(lambda: len(warm.cancels) == 1)
    now = [1000.0]
    run = FakeRun(positions=[(3, 0, 2)])
    start_fake(ngs, monkeypatch, run, now)
    now[0] += 9
    assert ngs.say().line_id == "C-1"
    ngs.cancel_analysis()
    assert ngs.say().line_id == "cancelling-1"
    warm.gate.set()
    wait_until(lambda: not ngs.is_running())


def test_closing_the_page_cancels_the_warm_up(
    ngs: NgsPage, folders: dict[str, str], warm: FakeWarm
) -> None:
    warm.gate.clear()
    ready_ngs(ngs, folders)
    wait_until(lambda: len(warm.cancels) == 1)
    ngs.close()
    assert warm.cancels[0].is_set()
    warm.gate.set()


# --- 記住的欄位 ---


def test_saved_fields_are_restored_and_validated(
    app: QApplication, state_file: Path, shell: FakeShell, folders: dict[str, str]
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
    page = NgsPage(shell)  # type: ignore[arg-type]
    try:
        assert page.db_combo.currentText() == "12S_fish_v3"
        assert page.samples_row.feedback_text == "找到 2 個樣本"
        assert page.action.mode is BarMode.READY
    finally:
        page.close()


def test_missing_saved_folder_is_not_restored(
    app: QApplication, state_file: Path, shell: FakeShell, folders: dict[str, str]
) -> None:
    ui_state.save_state("ngs", {"samples_path": folders["samples"] + "_gone"})
    page = NgsPage(shell)  # type: ignore[arg-type]
    try:
        assert page.samples_row.path_field is not None
        assert page.samples_row.path_field.path() == ""
    finally:
        page.close()


def test_choices_are_saved_when_chosen_and_when_started(
    ngs: NgsPage, folders: dict[str, str], state_file: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    ngs.samples_row.committed.emit(folders["samples"])
    saved = ui_state.load_state("ngs", ui_state.NGS_FOLDER_KEYS, ui_state.NGS_TEXT_KEYS)
    assert saved["samples_path"] == folders["samples"]
    run = FakeRun()
    start_fake(ngs, monkeypatch, run)
    saved = ui_state.load_state("ngs", ui_state.NGS_FOLDER_KEYS, ui_state.NGS_TEXT_KEYS)
    assert saved["database_selector"] == "(Combined) 12S_fish_v3"
    run.gate.set()
    wait_until(lambda: not ngs.is_running())


def test_sanger_fields_are_saved_and_restored(
    app: QApplication, state_file: Path, shell: FakeShell, tmp_path: Path
) -> None:
    samples = make_ab1(tmp_path / "ab1", ("SXT-01",))
    database = make_database(tmp_path / "db")
    ui_state.save_state(
        "sanger",
        {
            "samples_path": str(samples),
            "database_path": str(database),
            "database_selector": "12S_fish_v3",
        },
    )
    # NGS 記的是另一個資料夾: Sanger 有自己的記錄時不受影響
    ui_state.save_state("ngs", {"database_path": str(make_database(tmp_path / "ngs_db"))})
    page = SangerPage(shell)  # type: ignore[arg-type]
    try:
        assert page.database_row.path_field is not None
        assert page.database_row.path_field.path() == str(database)
        assert page.db_combo.currentText() == "12S_fish_v3"
        assert page.database_row.feedback_text == "找到 2 個 BLAST 資料庫"
        assert page.samples_row.feedback_text == "找到 1 個 ab1 檔"
    finally:
        page.close()


def test_sanger_first_open_does_not_guess_a_database_folder(
    app: QApplication, state_file: Path, shell: FakeShell, tmp_path: Path
) -> None:
    """Sanger 沒選過 BLAST 資料庫資料夾時欄位是空白: 不帶 NGS 頁記的資料夾 (使用者 2026-12-13 決定不預填)"""
    ui_state.save_state("ngs", {"database_path": str(make_database(tmp_path / "ngs_db"))})
    page = SangerPage(shell)  # type: ignore[arg-type]
    try:
        assert page.database_row.path_field is not None
        assert page.database_row.path_field.path() == ""
        assert page.action.status_text.startswith("還缺：BLAST 資料庫")
    finally:
        page.close()


def test_sanger_settings_are_its_own_and_only_the_primer_set_is_remembered(
    sanger: SangerPage, ngs: NgsPage, state_file: Path
) -> None:
    """Sanger 的 Primer 組合與 NGS 分開記; 門檻與工具不記 (與 NGS 相同的規則)"""
    assert not sanger.settings_modified()
    assert sanger.settings_values() == sanger_default_values()
    sanger.apply_settings(SettingsValues(COI_F1R1, 20, None, {}))
    assert sanger.config == SangerConfig(COI_F1R1, 20)
    assert sanger.params_row.value == "Primer：COI F1/R1 · 品質修剪 Q20 · 已修改"
    assert ui_state.load_state("sanger", (), ui_state.SANGER_TEXT_KEYS)["primer_set"] == (
        "COI F1/R1"
    )
    assert "primer_set" not in ui_state.load_state("ngs", (), ui_state.NGS_TEXT_KEYS)
    assert ngs.config.primer_set is MIFISH_U
    assert "20" not in state_file.read_text(encoding="utf-8")


def test_sanger_settings_dialog_has_no_length_threshold(sanger: SangerPage) -> None:
    dialog = sanger.make_settings_dialog()
    try:
        assert dialog.profile is SANGER_PROFILE
        assert dialog.title_label.text() == "Sanger 設定"
        assert dialog.length_edit is None and "length" not in dialog.rows
        assert list(dialog.tool_fields) == ["cutadapt", "blastn"]
        assert dialog.quality_edit.text() == "30"
        dialog.quality_edit.setText("-1")
        assert dialog.error_text("quality") == "品質修剪門檻 不可為負數：-1"
        assert not dialog.ok_button.isEnabled()
        dialog.quality_edit.setText("20")
        dialog.mode_combo.setCurrentIndex(dialog.mode_combo.findText("COI F1/R1"))
        assert dialog.values() == SettingsValues(COI_F1R1, 20, None, {})
        dialog.restore_defaults()
        assert dialog.values() == sanger_default_values()
    finally:
        dialog.close()


# --- 設定 ---


def make_dialog(
    app: QApplication, auto: dict[str, str] | None = None, values: SettingsValues | None = None
) -> SettingsDialog:
    tools = auto or {"cutadapt": "C:/x/cutadapt.exe", "vsearch": "C:/x/vsearch.exe", "blastn": ""}
    return SettingsDialog(values or default_values(), tools)


def select_new(dialog: SettingsDialog) -> None:
    """選「新增自訂…」(下拉的最後一項)"""
    dialog.mode_combo.setCurrentIndex(dialog.mode_combo.count() - 1)
    assert dialog.selected() is None


def select_named(dialog: SettingsDialog, name: str) -> None:
    index = dialog.mode_combo.findText(name)
    assert index >= 0, name
    dialog.mode_combo.setCurrentIndex(index)


def test_settings_validation_is_live_shows_errors_under_fields_and_disables_ok(
    app: QApplication,
) -> None:
    dialog = make_dialog(app)
    dialog.show()
    assert dialog.ok_button.isEnabled()
    select_new(dialog)
    dialog.forward_edit.setText("GTC!X")
    dialog.reverse_edit.setText("AC#")
    dialog.quality_edit.setText("abc")
    assert dialog.length_edit is not None
    dialog.length_edit.setText("-")
    assert not dialog.ok_button.isEnabled()
    for key in ("forward", "reverse", "quality", "length"):
        assert dialog.error_text(key), key
        assert not dialog.rows[key].error_holder.isHidden()
    assert dialog.error_text("forward") != dialog.error_text("quality")
    dialog.accept()  # Enter 鍵: 有錯不關閉
    assert dialog.isVisible()
    dialog.forward_edit.setText("GTCGGTAAAACTCGTGCCAGC")
    dialog.reverse_edit.setText("CATAGTGGGGTATCTAATCCCAGTTTG")
    dialog.quality_edit.setText("30")
    dialog.length_edit.setText("200")
    assert dialog.ok_button.isEnabled()
    assert all(
        dialog.rows[k].error_holder.isHidden() for k in ("forward", "reverse", "quality", "length")
    )
    values = dialog.values()
    assert (values.quality_threshold, values.length_threshold) == (30, 200)
    assert values.primer_set == PrimerSet("", MIFISH_U.forward, MIFISH_U.reverse)  # 未儲存
    dialog.accept()
    assert dialog.result() == QDialog.DialogCode.Accepted


def test_settings_builtin_locks_primers_and_new_keeps_the_draft(app: QApplication) -> None:
    dialog = make_dialog(app)
    dialog.show()
    assert dialog.selected() is MIFISH_U
    assert dialog.forward_edit.isReadOnly()
    assert dialog.forward_edit.property("plain") is True  # 固定的 Primer 畫成純文字
    assert dialog.forward_edit.toolTip() == ""
    assert dialog.rows["name"].isHidden() and dialog.delete_button.isHidden()
    assert dialog.rows["reverse"].note_holder.isHidden()  # 內建: 不顯示填法說明
    items = [dialog.mode_combo.itemText(i) for i in range(dialog.mode_combo.count())]
    assert items == ["MiFish-U", "COI F1/R1", "新增自訂…"]
    select_named(dialog, "COI F1/R1")
    assert dialog.reverse_edit.text() == COI_F1R1.reverse and dialog.forward_edit.isReadOnly()
    select_new(dialog)
    assert not dialog.forward_edit.isReadOnly()
    assert not dialog.rows["name"].isHidden() and dialog.delete_button.isHidden()
    assert "5'→3'" in dialog.rows["reverse"].note.text()
    assert dialog.name_edit.placeholderText() == "不填名稱就只用這一次，不儲存"
    dialog.forward_edit.setText("ACGT")
    dialog.mode_combo.setCurrentIndex(0)
    assert dialog.forward_edit.text() == MIFISH_U.forward
    select_new(dialog)
    assert dialog.forward_edit.text() == "ACGT"  # 切回新增: 使用者輸入還在


def test_settings_restore_defaults(app: QApplication, custom_primers_file: Path) -> None:
    """還原預設: 組合、門檻回到預設, 並捨棄還沒確定的組合變更; 已儲存的組合 (檔案) 不動"""
    save_custom_primers([PrimerSet(*MIFISH_E)], backup_first=False)
    before = custom_primers_file.read_bytes()
    dialog = make_dialog(app)
    select_named(dialog, "MiFish-E")
    dialog.name_edit.setText("改過的名稱")
    dialog.delete_button.click()
    select_new(dialog)
    dialog.quality_edit.setText("x")
    assert not dialog.ok_button.isEnabled()
    dialog.restore_defaults()
    assert dialog.values() == default_values()
    assert dialog.ok_button.isEnabled()
    assert dialog.selected() is MIFISH_U
    assert [s.name for s in dialog.custom_sets()] == ["MiFish-E"]  # 刪除與改名都捨棄
    assert dialog.undo_button.isHidden() and dialog.message_text() == ""
    dialog.accept()
    assert custom_primers_file.read_bytes() == before


def _file_sets(path: Path) -> list[dict[str, str]]:
    import json

    data = json.loads(path.read_text(encoding="utf-8"))
    assert data["version"] == 1
    return data["primer_sets"]


MIFISH_E = ("MiFish-E", "GTTGGTAAATCTCGTGCCAGC", "CATAGTGGGGTATCTAATCCTAGTTTG")


def fill_new(dialog: SettingsDialog, name: str, forward: str, reverse: str) -> None:
    select_new(dialog)
    dialog.name_edit.setText(name)
    dialog.forward_edit.setText(forward)
    dialog.reverse_edit.setText(reverse)


def test_settings_new_named_set_is_written_only_on_ok(
    app: QApplication, custom_primers_file: Path
) -> None:
    """新增有名稱: 對話框開著時不寫檔, 按「確定」才寫, 這次也用它 (有名稱)"""
    dialog = make_dialog(app)
    dialog.show()
    fill_new(dialog, "  MiFish-E ", MIFISH_E[1].lower(), MIFISH_E[2])
    assert not custom_primers_file.exists(), "確定前不可寫檔"
    assert [s.name for s in dialog.custom_sets()] == ["MiFish-E"]  # 按確定後會有的組合
    dialog.accept()
    assert dialog.result() == QDialog.DialogCode.Accepted
    assert _file_sets(custom_primers_file) == [
        {"name": "MiFish-E", "forward": MIFISH_E[1], "reverse": MIFISH_E[2]}
    ]
    assert dialog.values().primer_set == PrimerSet(*MIFISH_E)

    reopened = make_dialog(app)
    items = [reopened.mode_combo.itemText(i) for i in range(reopened.mode_combo.count())]
    assert items == ["MiFish-U", "COI F1/R1", "MiFish-E", "新增自訂…"]
    reopened.close()


def test_settings_new_unnamed_set_is_used_once_and_not_written(
    app: QApplication, custom_primers_file: Path
) -> None:
    dialog = make_dialog(app)
    fill_new(dialog, "", "ACGT", "TTGA")
    assert dialog.ok_button.isEnabled() and dialog.error_text("name") == ""
    dialog.accept()
    assert dialog.result() == QDialog.DialogCode.Accepted
    assert not custom_primers_file.exists()
    assert dialog.values().primer_set == PrimerSet("", "ACGT", "TTGA")  # 沒有名稱 = 只用這一次


def test_settings_edit_then_cancel_keeps_the_file_bytes(
    app: QApplication, custom_primers_file: Path
) -> None:
    """修改、改名、新增、刪除後按「取消」: 檔案逐位元組不變"""
    save_custom_primers([PrimerSet(*MIFISH_E), PrimerSet("B", "ACGT", "TTGA")], backup_first=False)
    before = custom_primers_file.read_bytes()
    dialog = make_dialog(app)
    dialog.show()
    select_named(dialog, "MiFish-E")
    dialog.name_edit.setText("E 組")
    dialog.forward_edit.setText("ACGTACGT")
    select_named(dialog, "B")
    dialog.delete_button.click()
    fill_new(dialog, "C", "ACGT", "TTGA")
    dialog.reject()
    assert dialog.result() == QDialog.DialogCode.Rejected
    assert custom_primers_file.read_bytes() == before


def test_settings_edit_rename_and_replace_are_written_on_ok(
    app: QApplication, custom_primers_file: Path
) -> None:
    save_custom_primers([PrimerSet(*MIFISH_E), PrimerSet("B", "ACGT", "TTGA")], backup_first=False)
    dialog = make_dialog(app)
    dialog.show()
    select_named(dialog, "MiFish-E")
    assert dialog.rows["reverse"].note_holder.isHidden()  # 已儲存的組合不顯示填法說明
    # 與內建同名: 錯誤, 「確定」停用; 名稱空白: 已儲存的組合不可沒有名稱
    dialog.name_edit.setText("mifish-u")
    assert dialog.error_text("name") == "不可與內建組合同名"
    assert not dialog.ok_button.isEnabled()
    dialog.name_edit.setText(" ")
    assert dialog.error_text("name") == "名稱不可空白" and not dialog.ok_button.isEnabled()
    # 改名成另一個組合的名稱 (不分大小寫): 先提醒「會取代」, 按確定才取代
    dialog.name_edit.setText("b")
    assert dialog.error_text("name") == "會取代既有的「B」"
    assert dialog.ok_button.isEnabled()
    dialog.forward_edit.setText("GGGG")
    dialog.accept()
    assert _file_sets(custom_primers_file) == [
        {"name": "b", "forward": "GGGG", "reverse": MIFISH_E[2]}
    ]
    assert dialog.values().primer_set == PrimerSet("b", "GGGG", MIFISH_E[2])


def test_settings_invalid_edit_on_another_set_stops_ok_and_is_shown(
    app: QApplication, custom_primers_file: Path
) -> None:
    """改壞了一組再切到別組按「確定」: 不寫也不關, 選回改壞的那一組並顯示錯誤"""
    save_custom_primers([PrimerSet(*MIFISH_E)], backup_first=False)
    before = custom_primers_file.read_bytes()
    dialog = make_dialog(app)
    dialog.show()
    select_named(dialog, "MiFish-E")
    dialog.forward_edit.setText("GT!!")
    dialog.mode_combo.setCurrentIndex(0)
    assert dialog.ok_button.isEnabled()
    dialog.accept()
    assert dialog.isVisible() and custom_primers_file.read_bytes() == before
    assert dialog.selected() == PrimerSet(*MIFISH_E) and dialog.error_text("forward")
    dialog.close()


def test_settings_delete_is_marked_until_ok_and_can_be_undone(
    app: QApplication, custom_primers_file: Path
) -> None:
    save_custom_primers([PrimerSet(*MIFISH_E), PrimerSet("B", "ACGT", "TTGA")], backup_first=False)
    before = custom_primers_file.read_bytes()
    # 刪除 → 取消: 還在
    dialog = make_dialog(app)
    dialog.show()
    select_named(dialog, "MiFish-E")
    dialog.delete_button.click()
    assert dialog.mode_combo.findText("MiFish-E") < 0  # 清單裡立刻不見
    assert dialog.selected() is MIFISH_U  # 開啟時選的組合 (預設) 還在: 選它
    assert dialog.message_text() == "已刪除「MiFish-E」，按「確定」後生效"
    assert not dialog.undo_button.isHidden()
    assert custom_primers_file.read_bytes() == before
    dialog.reject()
    assert custom_primers_file.read_bytes() == before
    # 刪除 → 復原: 回到清單並選到它
    dialog = make_dialog(app)
    dialog.show()
    select_named(dialog, "MiFish-E")
    dialog.delete_button.click()
    dialog.undo_button.click()
    assert dialog.selected() == PrimerSet(*MIFISH_E)
    assert dialog.undo_button.isHidden() and dialog.message_text() == ""
    dialog.accept()
    assert custom_primers_file.read_bytes() == before  # 沒有變更: 不改寫
    # 刪除 → 確定: 不在了
    dialog = make_dialog(app, values=SettingsValues(PrimerSet(*MIFISH_E), 20, 150, {}))
    dialog.show()
    assert dialog.selected() == PrimerSet(*MIFISH_E)
    dialog.delete_button.click()
    assert dialog.selected() is MIFISH_U  # 開啟時選的就是被刪的: 改選預設
    dialog.accept()
    assert [s["name"] for s in _file_sets(custom_primers_file)] == ["B"]
    assert dialog.values().primer_set is MIFISH_U


@pytest.mark.parametrize(
    ("content", "loaded", "problem"),
    [
        ("{not json", [], "不是有效的 JSON"),
        (
            '{"version": 1, "primer_sets": [{"name": "A", "forward": "ACGT", "reverse": "ACZZ"},'
            ' {"name": "B", "forward": "ACGT", "reverse": "TTGA"}]}',
            ["B"],
            "「A」：反向 Primer 含有非 IUPAC 鹼基代碼：Z",
        ),
        (
            '{"version": 1, "primer_sets": [{"name": "MiFish-U", "forward": "ACGT", "reverse": "T"},'
            ' {"name": "B", "forward": "ACGT", "reverse": "TTGA"}]}',
            ["B"],
            "「MiFish-U」：與內建組合同名",
        ),
    ],
    ids=["not-json", "bad-base", "builtin-name"],
)
def test_settings_broken_file_is_shown_kept_and_backed_up_before_rewrite(
    app: QApplication, custom_primers_file: Path, content: str, loaded: list[str], problem: str
) -> None:
    custom_primers_file.parent.mkdir(parents=True)
    custom_primers_file.write_text(content, encoding="utf-8")
    dialog = make_dialog(app)
    dialog.show()
    assert [s.name for s in dialog.custom_sets()] == loaded  # 能用的照常載入
    assert problem in dialog.message_text()
    assert not dialog.rows["mode"].note_holder.isHidden()
    select_named(dialog, "COI F1/R1")  # 換組合: 檔案的問題仍然顯示
    assert problem in dialog.message_text()
    assert "備份" not in dialog.message_text()  # 沒有變更: 不會寫, 也不提備份
    dialog.accept()  # 沒有變更就按確定: 不改寫
    assert custom_primers_file.read_text(encoding="utf-8") == content
    assert not custom_primers_file.with_name("custom_primers.json.bak").exists()

    dialog = make_dialog(app)
    fill_new(dialog, "New", "ACGT", "TTGA")
    assert "原檔先備份為 custom_primers.json.bak" in dialog.message_text()  # 寫之前先說
    assert custom_primers_file.read_text(encoding="utf-8") == content
    dialog.accept()
    backup = custom_primers_file.with_name("custom_primers.json.bak")
    assert backup.read_text(encoding="utf-8") == content  # 原檔先備份
    assert [s["name"] for s in _file_sets(custom_primers_file)] == [*loaded, "New"]


def test_settings_save_failure_is_shown_and_dialog_stays_open(
    app: QApplication, custom_primers_file: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def fail(*_a: object, **_k: object) -> None:
        raise PermissionError("denied")

    monkeypatch.setattr("src.ui.settings_dialog.save_custom_primers", fail)
    dialog = make_dialog(app)
    dialog.show()
    fill_new(dialog, "X", "ACGT", "TTGA")
    dialog.accept()
    assert dialog.isVisible() and dialog.result() != QDialog.DialogCode.Accepted
    assert dialog.message_text().startswith("無法儲存自訂 Primer：denied")
    assert not custom_primers_file.exists()
    dialog.close()


def test_tool_rows_show_auto_manual_or_missing(app: QApplication, tmp_path: Path) -> None:
    real = tmp_path / "mytool.exe"
    real.write_bytes(b"")
    dialog = make_dialog(app)
    assert dialog.tool_status_text("cutadapt") == "自動偵測"
    assert dialog.tool_status_text("blastn") == "找不到"
    assert dialog.tool_fields["blastn"].placeholderText() == "找不到"
    dialog.tool_fields["blastn"].set_path(str(real))
    assert dialog.tool_status_text("blastn") == "手動指定"
    assert dialog.tool_overrides() == {"blastn": str(real)}
    dialog.tool_fields["blastn"].set_path(str(tmp_path / "gone.exe"))
    assert dialog.tool_status_text("blastn") == "找不到"
    assert all(not field.acceptDrops() for field in dialog.tool_fields.values())


def test_settings_dialog_tool_path_tooltip_only_when_elided(app: QApplication) -> None:
    dialog = make_dialog(app, {"cutadapt": "C:/" + "very_long_folder/" * 12 + "cutadapt.exe"})
    dialog.show()
    QCoreApplication.processEvents()
    field = dialog.tool_fields["cutadapt"]
    assert field.is_elided() and field.toolTip() == field.text()
    assert dialog.tool_fields["vsearch"].toolTip() == ""
    assert dialog.close_button.toolTip() == ""


def test_applying_settings_marks_summary_modified(ngs: NgsPage) -> None:
    assert not ngs.settings_modified()
    ngs.apply_settings(SettingsValues(PrimerSet("", "ACGT", "TTGA"), 25, 120, {}))
    assert ngs.config.quality_threshold == 25
    assert ngs.header_fact() == "自訂（未儲存） · Q25 · ≥120 bp · 已修改"
    assert ngs.params_row.value == "自訂（未儲存） · Q25 · ≥120 bp · 已修改"
    assert ngs.settings_modified()


def test_thresholds_and_unsaved_primers_are_not_remembered(
    ngs: NgsPage, state_file: Path, folders: dict[str, str]
) -> None:
    ready_ngs(ngs, folders)
    ngs.apply_settings(SettingsValues(PrimerSet("", "ACGT", "TTGA"), 25, 120, {}))
    saved = json.loads(state_file.read_text(encoding="utf-8")) if state_file.exists() else {}

    def walk(node: object) -> list[tuple[str, object]]:
        if isinstance(node, dict):
            return [pair for key, value in node.items() for pair in [(key, value), *walk(value)]]
        return []

    # 逐欄看, 不可在整份文字裡找 "25": 路徑裡的 pytest 暫存資料夾編號 (pytest-1251) 會讓它偶發失敗
    pairs = walk(saved)
    assert pairs, "空跑防護: 欄位路徑應該已經存下"
    for key, value in pairs:
        assert key not in ("primer_set", "quality_threshold", "length_threshold"), key
        assert value not in (25, "25", 120, "120", "ACGT", "TTGA"), (key, value)


def test_primer_set_name_is_remembered_and_restored(
    app: QApplication, state_file: Path, shell: FakeShell, custom_primers_file: Path
) -> None:
    save_custom_primers([PrimerSet(*MIFISH_E)], backup_first=False)
    page = NgsPage(shell)  # type: ignore[arg-type]
    try:
        page.apply_settings(SettingsValues(PrimerSet(*MIFISH_E), 20, 150, {}))
        assert ui_state.load_state("ngs", (), ui_state.NGS_TEXT_KEYS)["primer_set"] == "MiFish-E"
        assert page.params_row.value.startswith("MiFish-E · Q20")
    finally:
        page.close()
    page = NgsPage(shell)  # type: ignore[arg-type]
    try:
        assert page.config.primer_set == PrimerSet(*MIFISH_E)
        assert not page.summary_warning()
    finally:
        page.close()


def test_missing_remembered_primer_set_falls_back_loudly(
    app: QApplication, state_file: Path, shell: FakeShell, monkeypatch: pytest.MonkeyPatch
) -> None:
    """上次的組合已不在檔案裡: 用 MiFish-U, 參數列 (警告色) 與對話框都明講, 名稱保留到使用者按「確定」"""
    ui_state.save_state("ngs", {"primer_set": "已刪掉的組合"})
    page = NgsPage(shell)  # type: ignore[arg-type]
    try:
        assert page.config.primer_set is MIFISH_U
        assert page.params_row.value == "找不到上次的組合，改用 MiFish-U · Q20 · ≥150 bp"
        assert page.params_row.warning
        page._save_state()  # 改其他欄位時: 名稱不可被悄悄換掉
        assert (
            ui_state.load_state("ngs", (), ui_state.NGS_TEXT_KEYS)["primer_set"] == "已刪掉的組合"
        )
        dialog = page.make_settings_dialog()
        assert dialog.message_text() == "上次用的「已刪掉的組合」找不到，已改用 MiFish-U"
        page.apply_settings(dialog.values())
        dialog.close()
        assert not page.params_row.warning
        assert page.params_row.value == "MiFish-U · Q20 · ≥150 bp"
        assert ui_state.load_state("ngs", (), ui_state.NGS_TEXT_KEYS)["primer_set"] == "MiFish-U"
    finally:
        page.close()


def test_params_row_and_ctrl_comma_open_the_dialog_and_apply(
    ngs: NgsPage, monkeypatch: pytest.MonkeyPatch
) -> None:
    opened: list[SettingsDialog] = []

    def fake_exec(self: SettingsDialog) -> int:
        opened.append(self)
        self.quality_edit.setText("33")
        return QDialog.DialogCode.Accepted

    monkeypatch.setattr(SettingsDialog, "exec", fake_exec)
    ngs.params_row.click()
    assert len(opened) == 1 and ngs.config.quality_threshold == 33
    assert ngs._settings_shortcut_obj.key().toString() == "Ctrl+,"
    ngs._settings_shortcut()
    assert len(opened) == 2


def test_settings_do_not_open_while_running(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    run = FakeRun()
    start_fake(ngs, monkeypatch, run)
    opened: list[int] = []
    monkeypatch.setattr(SettingsDialog, "exec", lambda _self: (opened.append(1), 0)[1])
    ngs.open_settings()
    ngs._settings_shortcut()
    assert opened == []
    run.gate.set()
    wait_until(lambda: not ngs.is_running())


def test_settings_dialog_height_fits_the_old_screen_with_and_without_errors(
    app: QApplication,
) -> None:
    dialog = make_dialog(app)
    dialog.show()
    QCoreApplication.processEvents()
    assert dialog.height() <= SIZE["dialog_max_h"]
    assert dialog.length_edit is not None
    dialog.length_edit.setText("x")
    dialog.quality_edit.setText("y")
    QCoreApplication.processEvents()
    assert dialog.height() <= SIZE["dialog_max_h"]
    assert (
        dialog.ok_button.mapTo(dialog, dialog.ok_button.rect().bottomLeft()).y() <= dialog.height()
    )


# --- 對照表列 ---


def test_ref_row_shows_shell_status_supplement_count_and_actions(
    ngs: NgsPage, shell: FakeShell
) -> None:
    row = ngs.ref_row
    assert row.status_text == "ref_20261212.xlsx · 產生於 2026-12-09"
    assert row.supplement_button.text() == "補充表 1"
    shell.supplements = None  # 查不到不是 0 筆
    shell.status = RefStatus(RefState.MISSING, "找不到對照表", "結果不會有中文名", None)
    ngs.on_ref_changed()
    assert row.supplement_button.text() == "補充表"
    assert row.status_text == "找不到對照表 · 結果不會有中文名"
    shell.supplements = 0
    ngs.on_ref_changed()
    assert row.supplement_button.text() == "補充表 0"
    row.supplement_button.click()
    row.replace_button.click()
    assert (shell.supplements_opened, shell.ref_changes) == (1, 1)


# --- 緊湊模式與版面 ---


def top_margin(widget: QWidget) -> int:
    layout = widget.layout()
    assert layout is not None
    return layout.contentsMargins().top()


def test_compact_mode_shrinks_rows_and_gaps(ngs: NgsPage, folders: dict[str, str]) -> None:
    ready_ngs(ngs, folders)
    ngs.set_compact(True)
    assert all(r.face.height() == SIZE["row_h_compact"] for r in ngs.input_rows())
    assert ngs.params_row.height() == SIZE["set_row_h_compact"]
    assert ngs.ref_row.height() == SIZE["set_row_h_compact"]
    assert top_margin(ngs.form_view) == SIZE["block_gap_compact"]
    assert results_of(ngs).compact is True
    ngs.set_compact(False)
    assert all(r.face.height() == SIZE["row_h"] for r in ngs.input_rows())
    assert top_margin(ngs.form_view) == SIZE["block_gap"]


def test_run_summary_collapses_to_one_row_in_compact_mode(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    run = FakeRun()
    ngs.set_compact(True)
    start_fake(ngs, monkeypatch, run)
    summary = ngs.run_summary
    assert summary.row_count() == 1 and summary.height() == SIZE["ro_row_h_compact"] + 2
    assert "out_1203" in summary.short
    summary.expanded = True  # 點一下展開 (mouseReleaseEvent 的效果)
    summary._apply_height()
    assert summary.row_count() == 4
    run.gate.set()
    wait_until(lambda: not ngs.is_running())


def test_run_summary_lists_four_rows_normally(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    run = FakeRun()
    start_fake(ngs, monkeypatch, run)
    items = dict(ngs.run_summary.items)
    assert items["BLAST 資料庫"] == "(Combined) 12S_fish_v3"
    assert items["樣本"] == "samples · 1 個"
    assert items["輸出"] == "out_1203"
    assert items["參數"] == "MiFish-U · Q20 · ≥150 bp"
    assert ngs.run_summary.row_count() == 4
    run.gate.set()
    wait_until(lambda: not ngs.is_running())


def map_x(widget: QWidget, page: QWidget, right: bool = False) -> int:
    point = widget.rect().topRight() if right else widget.rect().topLeft()
    return widget.mapTo(page, point).x() + (1 if right else 0)


def test_layout_alignment_of_the_form(ngs: NgsPage, folders: dict[str, str]) -> None:
    """「選擇」右緣、設定列的「更換」右緣、面板右緣內距、標題左緣都對齊同一條線"""
    ready_ngs(ngs, folders)
    ngs.resize(SIZE["col_form"], 700)
    QCoreApplication.processEvents()
    pad = SIZE["row_pad"]
    card_right = ngs.inputs_card.mapTo(ngs, ngs.inputs_card.rect().topRight()).x() + 1
    rights = {
        map_x(row.browse_button, ngs, right=True)
        for row in ngs.input_rows()
        if row.browse_button is not None
    }
    assert rights == {card_right - pad}
    assert map_x(ngs.ref_row.replace_button, ngs, right=True) == card_right - pad
    # 區段標題、面板的左緣就是頁面左緣
    assert ngs.inputs_card.mapTo(ngs, ngs.inputs_card.rect().topLeft()).x() == 0
    assert ngs.settings_card.mapTo(ngs, ngs.settings_card.rect().topLeft()).x() == 0
    # 步驟列的高度一致 (有回饋與沒回饋的列一樣高)
    assert {row.face.height() for row in ngs.input_rows()} == {SIZE["row_h"]}
    # 面板內分隔線的間距一致
    ys = ngs.inputs_card.separator_ys()
    assert [b - a for a, b in pairwise(ys)] == [SIZE["row_h"]] * (len(ys) - 1)


def test_dropped_folder_fills_the_row_and_validates(
    ngs: NgsPage, folders: dict[str, str], tmp_path: Path
) -> None:
    ready_ngs(ngs, folders)
    other = make_samples(tmp_path / "other", ("S1", "S2", "S3"))
    mime = QMimeData()
    mime.setUrls([QUrl.fromLocalFile(str(other))])
    event = QDropEvent(
        QPointF(10, 10),
        Qt.DropAction.CopyAction,
        mime,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
    )
    ngs.samples_row.dropEvent(event)  # 拖到列上任何地方 (不只路徑欄)
    assert ngs.samples_row.feedback_text == "找到 3 個樣本"
    # 不是資料夾 (檔案): 不接受
    file_mime = QMimeData()
    file_mime.setUrls([QUrl.fromLocalFile(str(other / "S1_R1.fastq"))])
    reject = QDropEvent(
        QPointF(10, 10),
        Qt.DropAction.CopyAction,
        file_mime,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
    )
    ngs.samples_row.dropEvent(reject)
    assert not reject.isAccepted()
    assert ngs.samples_row.feedback_text == "找到 3 個樣本"
    assert all(row.acceptDrops() for row in ngs.rows().values())


# --- 蝦虎的句子與底部列同步 (任何方式改欄位都一樣) ---


def assert_say_matches_bar(page: NgsPage, said: list[Say]) -> None:
    """底部列是「可以開始」時蝦虎說 ready-1; 發過的 say_changed 最後一次要等於現在的句子"""
    assert page.action.mode is BarMode.READY
    assert page.say().line_id == "ready-1"
    assert said and said[-1] == page.say(), "欄位改了但 say_changed 沒有把新句子發出去"


def watch_say(page: NgsPage) -> list[Say]:
    said: list[Say] = []
    page.say_changed.connect(lambda: said.append(page.say()))
    return said


def drop_folder(row: StepRow, folder: Path) -> None:
    mime = QMimeData()
    mime.setUrls([QUrl.fromLocalFile(str(folder))])
    row.dropEvent(
        QDropEvent(
            QPointF(10, 10),
            Qt.DropAction.CopyAction,
            mime,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
    )


def test_say_follows_state_restored_from_ui_state(
    app: QApplication, state_file: Path, shell: FakeShell, folders: dict[str, str]
) -> None:
    Path(folders["outputs"]).mkdir(parents=True)
    ui_state.save_state(
        "ngs",
        {
            "database_path": folders["database_dir"],
            "database_selector": folders["database"],
            "samples_path": folders["samples"],
            "outputs_path": folders["outputs"],
        },
    )
    page = NgsPage(shell)  # type: ignore[arg-type]
    page.show()
    try:
        assert page.action.mode is BarMode.READY
        assert page.say().line_id == "ready-1"
    finally:
        page.close()


def test_say_follows_committed_path_field(ngs: NgsPage, folders: dict[str, str]) -> None:
    ngs.fill(
        samples=folders["samples"],
        database_dir=folders["database_dir"],
        database=folders["database"],
    )
    Path(folders["outputs"]).mkdir(parents=True)
    assert ngs.say().line_id in fish_lines.form_candidates("ngs", ngs.missing_fields())
    said = watch_say(ngs)
    field_ = ngs.outputs_row.path_field
    assert field_ is not None
    field_.setText(folders["outputs"])
    QTest.keyClick(field_, Qt.Key.Key_Return)  # Enter: 發 committed
    assert_say_matches_bar(ngs, said)
    # 改成不存在的資料夾: 不再是「可以開始」, 句子要跟著離開 ready-1
    field_.setText(str(Path(folders["outputs"]).parent / "nope" / "x"))
    QTest.keyClick(field_, Qt.Key.Key_Return)
    assert ngs.action.mode is not BarMode.READY
    assert ngs.say().line_id != "ready-1" and said[-1] == ngs.say()


def test_say_follows_browse_button(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ngs.fill(
        samples=folders["samples"],
        database_dir=folders["database_dir"],
        database=folders["database"],
    )
    Path(folders["outputs"]).mkdir(parents=True)
    said = watch_say(ngs)
    monkeypatch.setattr(StepRow, "browse_folder", lambda _self, _title: folders["outputs"])
    button = ngs.outputs_row.browse_button
    assert button is not None
    button.click()
    assert_say_matches_bar(ngs, said)


def test_say_follows_dropped_folder(ngs: NgsPage, folders: dict[str, str]) -> None:
    ngs.fill(
        samples=folders["samples"],
        database_dir=folders["database_dir"],
        database=folders["database"],
    )
    Path(folders["outputs"]).mkdir(parents=True)
    said = watch_say(ngs)
    drop_folder(ngs.outputs_row, Path(folders["outputs"]))
    assert_say_matches_bar(ngs, said)


def test_rail_say_matches_page_after_startup_restore(
    app: QApplication,
    state_file: Path,
    folders: dict[str, str],
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    """主視窗在頁面還原欄位之後才接上訊號: 側邊欄的句子仍要是 ready-1, 不停在空白狀態的句子"""
    Path(folders["outputs"]).mkdir(parents=True)
    ui_state.save_state(
        "ngs",
        {
            "database_path": folders["database_dir"],
            "database_selector": folders["database"],
            "samples_path": folders["samples"],
            "outputs_path": folders["outputs"],
        },
    )
    monkeypatch.setattr(main_window, "find_latest_ref_file", lambda: "")
    window = main_window.MainWindow()
    window.setGeometry(20, 20, 1040, 660)
    window.show()
    try:
        page = window.pages["ngs"]
        assert isinstance(page, NgsPage) and page.action.mode is BarMode.READY
        say = window.rail.companion.say
        assert say is not None and say.text == page.say().text
        assert page.say().line_id == "ready-1"
    finally:
        window._rebuilding = True
        window.close()


# --- 內容欄: 頁面、標頭、底部列同一組左右緣 ---


def column_edges(window: main_window.MainWindow) -> dict[str, tuple[int, int]]:
    """頁面、標頭、底部列在主視窗座標的 (左緣, 寬)"""
    page = window.page
    origin = window.work.mapTo(window, window.work.rect().topLeft()).x()
    margins = window.bottom._layout.contentsMargins()
    return {
        "page": (page.mapTo(window, page.rect().topLeft()).x(), page.width()),
        "header": (origin + window.header._x0, window.header._width),
        "bottom": (
            origin + margins.left(),
            window.bottom.width() - margins.left() - margins.right(),
        ),
    }


@pytest.fixture
def real_window(
    app: QApplication, state_file: Path, monkeypatch: pytest.MonkeyPatch
) -> Iterator[main_window.MainWindow]:
    monkeypatch.setattr(main_window, "find_latest_ref_file", lambda: "")
    window = main_window.MainWindow()
    window.setGeometry(20, 20, 1040, 660)
    window.show()
    yield window
    window._rebuilding = True
    window.close()


def test_column_is_the_same_for_page_header_and_bar_in_every_state(
    real_window: main_window.MainWindow, folders: dict[str, str], tmp_path: Path
) -> None:
    """欄位填好、路徑很長、換頁、結果分頁: 內容欄都是 min(欄寬, 工作區 - 48) 且三者左右緣相同

    不處理事件就直接量 (和直接截圖一樣): 欄寬要在排版時現算, 不能靠還沒送達的 resize 事件。
    """
    window = real_window
    work = window.work.width()
    reserve = window.scrolls["ngs"].scrollbar_reserve()  # 還沒出現的捲軸先留好, 欄位不會因捲軸而跳
    usable = work - reserve - 2 * SIZE["col_margin"]
    expect = {"analysis": min(SIZE["col_form"], usable), "results": min(SIZE["col_wide"], usable)}

    def check(tab: str) -> None:
        edges = column_edges(window)
        assert len({*edges.values()}) == 1, edges
        assert edges["page"][1] == expect[tab], (tab, edges)

    ngs = window.pages["ngs"]
    assert isinstance(ngs, NgsPage)
    check("analysis")  # 空白
    long_dir = tmp_path / ("a_very_long_folder_name_" * 8) / "out"
    long_dir.mkdir(parents=True)
    ngs.fill(**{**folders, "outputs": str(long_dir)})
    window.grab()
    check("analysis")  # 填好、輸出路徑很長 (只能被中段省略, 不可撐開欄)
    assert ngs.outputs_row.path_field is not None and ngs.outputs_row.path_field.is_elided()
    ngs.results.show_ngs_report(fake_report(tmp_path), 5.0)
    ngs.set_current_tab(TAB_RESULTS)
    window.grab()
    check("results")
    ngs.set_current_tab(TAB_ANALYSIS)
    window.select_mode("sanger")
    window.grab()
    check("analysis")
    sanger = window.pages["sanger"]
    assert isinstance(sanger, SangerPage)
    sanger.results.show_sanger_report(SangerReport(2, 2, (), tmp_path / "a.xlsx", None, ()), 3.0)
    sanger.set_current_tab(TAB_RESULTS)
    window.grab()
    check("results")


ALLOWED_TOOLTIP_OWNERS = (PathField, RefRow)


def tooltips(page: QWidget) -> list[tuple[QWidget, str]]:
    return [(w, w.toolTip()) for w in page.findChildren(QWidget) if w.toolTip()]


def test_tooltips_only_appear_on_elided_text(
    ngs: NgsPage, folders: dict[str, str], shell: FakeShell
) -> None:
    shell.status = RefStatus(RefState.OK, "ok", None, None, "r.xlsx")  # 短到任何字型都放得下
    ready_ngs(ngs, folders)
    ngs.resize(SIZE["col_form"], 700)
    ngs.on_ref_changed()
    QCoreApplication.processEvents()
    assert ngs.ref_row.toolTip() == ""  # 狀態沒被省略: 沒有 tooltip
    for widget, tip in tooltips(ngs):
        assert isinstance(widget, ALLOWED_TOOLTIP_OWNERS), (type(widget), tip)
    # 路徑被省略時 tooltip 是完整路徑; 沒被省略時沒有
    field = ngs.samples_row.path_field
    assert field is not None
    field.set_path(folders["samples"] + "_" * 200)
    field.resize(120, field.height())
    QCoreApplication.processEvents()
    assert field.is_elided() and field.toolTip() == field.text()
    field.set_path("C:/x")
    field.resize(600, field.height())
    assert field.toolTip() == ""
    # 對照表狀態被省略時 tooltip 是完整文字
    shell.status = RefStatus(
        RefState.OK, "產生於 2026-12-09 " + "很長" * 60, None, None, "ref.xlsx"
    )
    ngs.on_ref_changed()
    QCoreApplication.processEvents()
    assert ngs.ref_row.toolTip() == ngs.ref_row.status_text
    for widget, tip in tooltips(ngs):
        assert isinstance(widget, ALLOWED_TOOLTIP_OWNERS), (type(widget), tip)
    # 按鈕、列、進度面板都沒有 tooltip (停用原因寫在底部列)
    for button in (ngs.action.start_button, ngs.action.cancel_button, ngs.action.log_button):
        assert button.toolTip() == ""
    ngs.set_current_tab(TAB_ANALYSIS)


def test_disabled_start_has_no_tooltip_and_the_reason_is_in_the_bar(ngs: NgsPage) -> None:
    assert not ngs.action.start_button.isEnabled()
    assert ngs.action.start_button.toolTip() == ""
    assert ngs.action.status_text.startswith("還缺")


# --- 快捷鍵 ---


def test_ctrl_enter_only_starts_when_ready(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    calls: list[int] = []
    monkeypatch.setattr(ngs, "start_analysis", lambda: calls.append(1))
    ngs._start_if_ready()
    assert calls == []
    ready_ngs(ngs, folders)
    ngs._start_if_ready()
    assert calls == [1]


def test_ctrl_o_opens_the_result_folder_only_on_the_results_tab(ngs: NgsPage) -> None:
    results_of(ngs).content = ("report", None)
    ngs._open_results_if_shown()
    assert ("open",) not in results_of(ngs).calls
    ngs.set_current_tab(TAB_RESULTS)
    ngs._open_results_if_shown()
    assert ("open",) in results_of(ngs).calls


def test_enter_in_path_field_validates(ngs: NgsPage, folders: dict[str, str]) -> None:
    ready_ngs(ngs, folders)
    field = ngs.samples_row.path_field
    assert field is not None
    field.setText(folders["samples"] + "_nope")
    QTest.keyClick(field, Qt.Key.Key_Return)
    assert ngs.samples_row.feedback.kind is FeedbackKind.ERROR


def test_path_fields_use_native_separators(ngs: NgsPage, folders: dict[str, str]) -> None:
    ready_ngs(ngs, folders)
    field = ngs.samples_row.path_field
    assert field is not None
    field.setText(folders["samples"].replace("\\", "/"))
    QTest.keyClick(field, Qt.Key.Key_Return)
    assert "/" not in field.text() or os.sep == "/"


def test_tab_order_covers_the_form_then_the_bar(ngs: NgsPage) -> None:
    chain = ngs.tab_chain
    assert chain[0] is ngs.database_row.path_field
    assert chain[1] is ngs.database_row.browse_button
    assert ngs.db_combo in chain
    assert ngs.params_row in chain
    assert chain[-3:] == [ngs.action.start_button, ngs.action.cancel_button, ngs.action.log_button]


def test_shell_joins_each_form_to_its_bar_without_qt_warnings(
    app: QApplication, state_file: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """表單與動作列分開掛進外殼: 掛好後 Tab 要能從表單走到動作列, 建視窗時 Qt 不可印 setTabOrder 的警告

    原本頁面建構時就串, 兩者還不在同一個視窗, Qt 拒絕並印警告 (每頁一次), 這一段順序沒有設成。
    """
    messages: list[str] = []
    previous = qInstallMessageHandler(lambda _kind, _context, text: messages.append(text))
    monkeypatch.setattr(main_window, "find_latest_ref_file", lambda: "")
    try:
        window = main_window.MainWindow()
    finally:
        qInstallMessageHandler(previous)
    try:
        assert [text for text in messages if "setTabOrder" in text] == []
        assert len(window.pages) == 3  # NGS、Sanger、資料庫
        for page in window.pages.values():
            chain: list[QWidget] = getattr(page, "tab_chain")  # noqa: B009 (基底類別沒有宣告這個屬性)
            bar_first: QWidget = getattr(page, "action").focus_chain()[0]  # noqa: B009
            hop = chain.index(bar_first)
            assert hop > 0 and chain[hop - 1].window() is bar_first.window() is window
            assert chain[hop - 1].nextInFocusChain() is bar_first
    finally:
        window._rebuilding = True
        window.close()


def test_toast_goes_to_the_bar_or_the_results(ngs: NgsPage) -> None:
    ngs.show_toast("已複製診斷資訊")
    assert ngs.action.toast.isVisibleTo(ngs.action)
    assert not ngs.action.status.isVisibleTo(ngs.action)
    results_of(ngs).content = ("error", "x", None)
    ngs.set_current_tab(TAB_RESULTS)
    ngs.show_toast("再一次")
    assert results_of(ngs).toasts == ["再一次"]


def test_english_pages_have_no_chinese_in_texts(
    app: QApplication, state_file: Path, shell: FakeShell, folders: dict[str, str]
) -> None:
    import re

    i18n.set_language("en")
    page = NgsPage(shell)  # type: ignore[arg-type]
    try:
        page.show()
        ready_ngs(page, folders)
        cjk = re.compile(r"[\u3400-\u9fff]")
        texts = [
            page.action.status_text,
            page.params_row.value,
            page.ref_row.status_text,
            page.action.start_button.text(),
            page.action.cancel_button.text(),
            page.mode_title(),
            *(t.label for t in page.tabs()),
            *(row.title for row in page.input_rows()),
            *(row.feedback_text for row in page.input_rows()),
            *(step.short for step in page._steps),
            *(step.title for step in page._steps),
            page.say().text,
        ]
        assert all(not cjk.search(text) for text in texts), [t for t in texts if cjk.search(t)]
        assert page.say().text.startswith("All set")
    finally:
        page.close()
        i18n.set_language("zh")


def test_bar_is_exactly_the_height_the_shell_gives(ngs: NgsPage) -> None:
    bar = ngs.bottom_bar()
    assert isinstance(bar, analysis.PageBar)
    bar.resize(SIZE["col_form"], SIZE["bar_h"] - SIZE["border"])
    bar.show()
    QCoreApplication.processEvents()
    action: ActionBar = ngs.action
    top = action.start_button.mapTo(action, action.start_button.rect().topLeft()).y()
    bottom = action.height() - (top + action.start_button.height())
    assert (top, bottom) == (10, 11)  # 52 高含上緣 1px 線: 按鈕上下各 11 (含線)
    bar.hide()
    assert (
        action.start_button.mapTo(action, action.start_button.rect().topRight()).x() + 1
        == action.width()
    )
    assert StepRow is analysis.StepRow


# 版面和字寬有關, offscreen 平台沒有任何系統字型 (量出來的字寬不是真的), 所以這組檢查在子行程用真實視窗平台量
REAL_FONT_SCAN = r"""
import json, sys, tempfile
from pathlib import Path
sys.path.insert(0, sys.argv[1])
sys.path.insert(0, str(Path(sys.argv[1]) / "scripts"))
from PySide6.QtCore import QCoreApplication, QRect
from PySide6.QtWidgets import QApplication
from src.ui.settings_dialog import SettingsDialog, default_values
from src.ui.theme import apply_theme
from src.utils import i18n, ui_state
import ui_preview

ui_state.STATE_FILE = Path(tempfile.mkdtemp()) / "s.json"
app = QApplication([])
apply_theme(app)


class Screen545:
    def availableGeometry(self):
        return QRect(0, 0, 1092, 545)


result = {"pages": {}, "dialog": {}}
for lang in ("en", "zh"):
    i18n.set_language(lang)
    for state in ("ngs-ready", "ngs-pairing-error", "sanger-ready", "ngs-running", "ngs-cancelled", "ngs-info-ok", "ngs-info-warning", "ngs-info-error"):
        window, target = ui_preview.open_state(state, "900x540")
        ui_preview.settle(200)
        page = window.page
        cut = []
        for row in page.input_rows():
            face = row.face
            if row.feedback.text and face._fb_shown != row.feedback.text and state != "ngs-pairing-error":
                cut.append(["feedback", row.title, row.feedback.text, face._fb_shown])
            if row.path_field is not None and row.path_field.is_elided():
                cut.append(["path", row.title, row.path_field.text()])
        ref = page.ref_row
        if ref._shown_text != ref.status_text:
            cut.append(["ref", ref.status_text, ref._shown_text])
        info_row = getattr(page, "sample_info_row", None)
        if info_row is not None and info_row.face._shown_text != info_row.status_text:
            cut.append(["info", info_row.status_text, info_row.face._shown_text])
        bar = page.action.status
        width = sum(
            len(t) for _s, t in bar.parts
        )
        bar_w = bar.width()
        from src.ui.paint import text_width
        need = sum(text_width(t, 13, 700 if s == "strong" else 400) + 8 for s, t in bar.parts) + (24 if bar.icon_name else 0)
        if need > bar_w:
            cut.append(["bar", bar.text, need, bar_w])
        scroll = window.scrolls[page.mode_key].verticalScrollBar()
        result["pages"][f"{lang}-{state}"] = {"cut": cut, "scroll": scroll.isVisible() and scroll.maximum() > 0}
        for top in QApplication.topLevelWidgets():
            if top is window:
                window._rebuilding = True
            top.close()
        QCoreApplication.processEvents()
    SettingsDialog.screen = lambda self: Screen545()
    tools = {"cutadapt": "C:/x/cutadapt.exe", "vsearch": "C:/x/vsearch.exe", "blastn": ""}
    from PySide6.QtWidgets import QWidget as _W

    owner = _W()
    owner.resize(900, 540)  # 最小的主視窗: 對話框要跟著它的高度上限走
    owner.show()
    dialog = SettingsDialog(default_values(), tools, owner)
    dialog.show()
    QCoreApplication.processEvents()
    plain = [dialog.height(), dialog._scroll.verticalScrollBar().isVisible()]
    dialog.length_edit.setText("15o")
    QCoreApplication.processEvents()
    ok_bottom = dialog.ok_button.mapTo(dialog, dialog.ok_button.rect().bottomLeft()).y()
    one = [dialog.height(), dialog._scroll.verticalScrollBar().isVisible(), ok_bottom]
    dialog.mode_combo.setCurrentIndex(dialog.mode_combo.count() - 1)  # 新增自訂
    dialog.forward_edit.setText("GTC!X"); dialog.reverse_edit.setText("AC#")
    dialog.quality_edit.setText("abc"); dialog.length_edit.setText("-")
    QCoreApplication.processEvents()
    ok_bottom = dialog.ok_button.mapTo(dialog, dialog.ok_button.rect().bottomLeft()).y()
    result["dialog"][lang] = [plain, one, [dialog.height(), dialog._scroll.verticalScrollBar().isVisible(), ok_bottom]]
    dialog.close()
print("RESULT=" + json.dumps(result))
"""


def test_real_font_layout_pages_and_dialog(tmp_path: Path) -> None:
    """英文與中文 900x540: 回饋行、對照表狀態與動作列文字不被省略 (路徑可以省略), 設定對話框在可用高 545 的螢幕放得下

    用真實視窗平台在子行程量 (見上方說明); 沒有桌面可用時略過。
    """
    import json
    import subprocess
    import sys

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
        timeout=300,
        check=False,
    )
    if run.returncode != 0:
        pytest.skip(f"真實視窗平台不可用: {run.stderr[-300:]}")
    line = next(ln for ln in run.stdout.splitlines() if ln.startswith("RESULT="))
    result = json.loads(line.removeprefix("RESULT="))
    assert len(result["pages"]) == 16, "沒量到所有畫面：檢查可能沒有真的在量"
    for name, info in result["pages"].items():
        # 路徑被省略是允許的 (中段省略); 其餘文字不可被截
        cut = [c for c in info["cut"] if c[0] != "path"]
        assert cut == [], (name, cut)
    for language, (plain, one, many) in result["dialog"].items():
        # 選內建組合時 900x540 也一次看完 (列高 36 之後放得下): 不頂到視窗邊, 內容區不用捲動
        assert plain[0] <= 540 - 2 * SIZE["dialog_window_gap"] and not plain[1], (language, plain)
        height, _scrolls, ok_bottom = one
        assert height <= SIZE["dialog_max_h"] and ok_bottom <= height, (language, one)
        # 900x540: 對話框上下各留 dialog_window_gap, 放不下時只有內容區捲動 (標題與按鈕固定)
        assert height <= 540 - 2 * SIZE["dialog_window_gap"], (language, one)
        # 四個欄位同時有錯: 內容區可以捲動, 但對話框不超過上限、按鈕不被擠出去
        assert many[0] <= SIZE["dialog_max_h"] and many[2] <= many[0], (language, many)


# --- 每樣本進度的資料來源 (流程回報時多附的位置) ---


def test_progress_position_is_only_sent_to_reporters_that_accept_it() -> None:
    from src.ngs import _report_progress

    plain: list[tuple[object, ...]] = []
    _report_progress(
        lambda text, fraction=None: plain.append((text, fraction)), "t", 0.5, (3, 1, 4)
    )  # type: ignore[arg-type]
    assert plain == [("t", 0.5)]  # 一般的回報函式 (測試的假函式) 仍只收到文字與比例

    class Positional:
        accepts_position = True

        def __init__(self) -> None:
            self.calls: list[tuple[object, ...]] = []

        def __call__(
            self, text: str, fraction: float | None = None, position: object = None
        ) -> None:
            self.calls.append((text, fraction, position))

    reporter = Positional()
    _report_progress(reporter, "t", 0.5, (3, 1, 4))
    assert reporter.calls == [("t", 0.5, (3, 1, 4))]


def test_task_runner_delivers_position_before_its_progress(app: QApplication) -> None:
    runner = TaskRunner()
    order: list[object] = []
    runner.step_position.connect(lambda p: order.append(("pos", p)))
    runner.progress.connect(lambda text, fraction: order.append(("progress", text, fraction)))

    def work(report: ProgressReporter, _cancel: threading.Event) -> None:
        cast("Callable[..., None]", report)("a", 0.1, (2, 0, 3))
        report("b", 0.2)  # 沒附位置的回報: 只有 progress

    runner.start(work)
    wait_until(lambda: len(order) >= 3)
    assert order == [("pos", (2, 0, 3)), ("progress", "a", 0.1), ("progress", "b", 0.2)]
    wait_until(lambda: not TaskRunner.any_running())


# --- 點蝦虎換一句 (使用者明確要求的互動) ---


def test_clicking_the_goby_changes_the_line_within_the_same_moment(ngs: NgsPage) -> None:
    from src.ui import fish_lines

    ngs._publish()
    seen: list[str] = []
    ngs.say_changed.connect(lambda: seen.append(ngs.say().line_id))
    candidates = fish_lines.form_candidates("ngs", ngs.missing_fields())
    for _ in range(8):
        previous = ngs.say().line_id
        ngs.on_companion_clicked()
        current = ngs.say()
        assert current.line_id != previous and current.line_id in candidates
        assert ngs.say().line_id == current.line_id  # 換了之後維持, 不會每次重畫又換
    assert len(seen) == 8


def test_clicking_with_one_candidate_keeps_the_line(ngs: NgsPage, folders: dict[str, str]) -> None:
    ready_ngs(ngs, folders)
    field = ngs.samples_row.path_field
    assert field is not None
    field.set_path(str(Path(folders["samples"]) / "nope"))
    ngs._eval_samples()
    ngs._after_eval()
    assert ngs.say().line_id == "form-error-1"
    ngs.on_companion_clicked()
    assert ngs.say().line_id == "form-error-1"


def test_clicking_while_running_or_cancelling_never_changes_the_line(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    run = FakeRun()
    now = [1000.0]
    start_fake(ngs, monkeypatch, run, now)
    now[0] += 3.0
    seen: list[int] = []
    ngs.say_changed.connect(lambda: seen.append(1))
    line = ngs.say().line_id
    for _ in range(5):
        ngs.on_companion_clicked()
    assert ngs.say().line_id == line and not seen
    ngs.cancel_analysis()
    seen.clear()
    cancelling = ngs.say().line_id
    for _ in range(5):
        ngs.on_companion_clicked()
    assert ngs.say().line_id == cancelling and not seen
    wait_until(lambda: not ngs.is_running())


def test_clicking_after_cancel_changes_to_another_cancelled_line(
    ngs: NgsPage, folders: dict[str, str], monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    start_fake(ngs, monkeypatch, FakeRun(), [1000.0])
    ngs.cancel_analysis()
    wait_until(lambda: not ngs.is_running())
    first = ngs.say().line_id
    assert first.startswith("cancelled-")
    ngs.on_companion_clicked()
    assert ngs.say().line_id != first and ngs.say().line_id.startswith("cancelled-")


# --- 每個預覽狀態: 底部列、蝦虎、按鈕可用狀態互相一致; 回饋行不截字; 泡泡文字在泡泡內; 頁尾狀態點與工具狀態一致 ---

STATE_SCAN = r"""
import json, os, sys
from pathlib import Path

root = sys.argv[1]
sys.path.insert(0, root)
sys.path.insert(0, str(Path(root) / "scripts"))
import ui_preview
from PySide6.QtWidgets import QApplication
from src.ui import paint, tokens
from src.ui.analysis import AnalysisPage, BarMode, StepRow
from src.ui.theme import apply_theme
from src.utils import i18n, ui_state

ui_state.STATE_FILE = Path(sys.argv[2]) / "ui_state.json"
language, size = sys.argv[3], sys.argv[4]
i18n.set_language(language)
app = QApplication([])
apply_theme(app)
problems, checked = [], 0
for name in sorted(ui_preview.STATES):
    window, _target = ui_preview.open_state(name, size)
    ui_preview.settle(80)
    page = window.page
    if isinstance(page, AnalysisPage):
        checked += 1
        said = page.say()
        shown = window.rail.companion.say
        if shown is None or shown.line_id != said.line_id:
            problems.append(f"{name}: 側邊欄的蝦虎 {shown and shown.line_id} 與頁面 {said.line_id} 不同")
        bar = page.action
        startable = bar.start_button.isEnabled() and bar.start_button.isVisible()
        if page.current_tab() == "analysis" and not page.is_running():
            if said.line_id.startswith("ready") and bar.mode not in (BarMode.READY, BarMode.CANCELLED):
                problems.append(f"{name}: 蝦虎說可以開始, 但動作列是 {bar.mode}")
            if bar.mode is BarMode.READY and not said.line_id.startswith(("ready", "cancelled")) and not page._sticky:
                problems.append(f"{name}: 動作列可以開始, 但蝦虎說 {said.line_id}")
            if bar.mode is BarMode.BLOCKED and startable:
                problems.append(f"{name}: 動作列停用, 開始鈕卻可按")
            if bar.mode is BarMode.READY and not startable:
                problems.append(f"{name}: 動作列可以開始, 開始鈕卻停用")
            if said.line_id.startswith(("blank", "half", "form-error")) and bar.mode is BarMode.READY:
                problems.append(f"{name}: 蝦虎說還沒填好, 動作列卻可以開始")
            if said.line_id == "form-error-1" and not page._say_errors():
                problems.append(f"{name}: 蝦虎說有欄位標紅, 但沒有任何欄位有錯")
        for key, row in page.rows().items():
            fb = row.feedback
            if fb.text and row.isVisible() and row.face._fb_shown != fb.text:
                problems.append(f"{name}: {key} 的回饋行被截: {fb.text!r} -> {row.face._fb_shown!r}")
    # 泡泡: 每行文字都在泡泡內 (行尾標點不可被裁掉)
    zone = window.rail.companion
    if zone.say is not None:
        pad = tokens.SIZE["bubble_pad_x"]
        max_w = zone.width() - 2 * tokens.SIZE["sidebar_pad"]
        bw, _bh = paint.bubble_size(zone.say.text, max_w)
        for line in paint.bubble_lines(zone.say.text, max_w):
            if paint.text_width(line, 13, 400) > bw - 2 * pad + 0.5:
                problems.append(f"{name}: 泡泡文字超出泡泡: {line!r}")
    # 頁尾狀態點與工具狀態
    info = window._startup
    expected = tokens.TEXT_FAINT if info is None else (
        tokens.SUCCESS if all(s.ok for s in info.tool_statuses) else tokens.ERROR
    )
    if window.rail.footer.version_button._dot != expected:
        problems.append(f"{name}: 頁尾狀態點 {window.rail.footer.version_button._dot} 與工具狀態 {expected} 不一致")
    for top in QApplication.topLevelWidgets():
        if top is window:
            window._rebuilding = True
        top.close()
print("CHECKED=" + str(checked))
print("STATES=" + str(len(ui_preview.STATES)))
print("PROBLEMS=" + json.dumps(problems, ensure_ascii=False))
"""


@pytest.mark.parametrize(("language", "size"), [("en", "900x540"), ("zh", "1040x660")])
def test_every_preview_state_is_consistent_and_untruncated(
    tmp_path: Path, language: str, size: str
) -> None:
    """用真實視窗平台擺出全部預覽狀態: 蝦虎、動作列、開始鈕互相一致; 回饋行不截字; 泡泡文字在泡泡內; 頁尾點與工具一致"""
    import json
    import subprocess
    import sys

    root = Path(__file__).resolve().parent.parent
    env = {k: v for k, v in os.environ.items() if k != "QT_QPA_PLATFORM"}
    run = subprocess.run(
        [sys.executable, "-X", "utf8", "-c", STATE_SCAN, str(root), str(tmp_path), language, size],
        cwd=root,
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=400,
        check=False,
    )
    if run.returncode != 0:
        pytest.skip(f"真實視窗平台不可用: {run.stderr[-300:]}")
    lines = dict(ln.split("=", 1) for ln in run.stdout.splitlines() if "=" in ln)
    assert int(lines["STATES"]) >= 30 and int(lines["CHECKED"]) >= 15, (
        "沒掃到足夠的畫面：檢查可能沒有真的在量"
    )
    assert json.loads(lines["PROBLEMS"]) == []


def test_chinese_database_folder_is_refused_when_it_is_entered(
    ngs: NgsPage, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Windows 上 BLAST 讀不到中文路徑的資料庫: 選好資料夾就說明, 不必等其他欄位或開始; 改成英文路徑後消失"""
    monkeypatch.setattr("src.utils.path_utils.is_windows", lambda: True)
    chinese = make_database(tmp_path / "資料庫")
    ngs.fill(database_dir=str(chinese))  # 只填這一欄
    row = ngs.database_row
    assert row.feedback.kind is FeedbackKind.ERROR
    assert "中文" in row.feedback_text
    assert not ngs.is_ready()
    assert ngs.block_reasons()  # 開始鈕的理由
    ngs.fill(database_dir=str(make_database(tmp_path / "db_ascii")))
    assert row.feedback.kind is FeedbackKind.OK
    assert not ngs.block_reasons()


# --- 載入 run.json ---


def _saved_run(folders: dict[str, str], **changes: object) -> RunSettings:
    """用 folders 的路徑寫一份 run.json 到輸出資料夾, 回傳寫入的設定"""
    values: dict[str, object] = {
        "database_dir": folders["database_dir"],
        "database_selector": folders["database"],
        "samples_dir": folders["samples"],
        "outputs_dir": folders["outputs"],
        "primer_set": MIFISH_U,
        "quality_threshold": 20,
        "length_threshold": 150,
        "tools": {},
        "ref_path": None,
        "samples": (
            RecordedSample("SXT-3aL-1", "SXT-3aL-1_R1.fastq", "SXT-3aL-1_R2.fastq"),
            RecordedSample("ZB-3aU-1", "ZB-3aU-1_R1.fastq", "ZB-3aU-1_R2.fastq"),
        ),
    }
    values.update(changes)
    Path(folders["outputs"]).mkdir(parents=True, exist_ok=True)
    settings = RunSettings(**values)  # type: ignore[arg-type]  # ty: ignore[invalid-argument-type]
    write_run_file(settings)
    return settings


def _load_into_fresh_page(page: NgsPage, folders: dict[str, str]) -> None:
    """乾淨的頁面: 只選輸出資料夾, 再按連結"""
    page.fill(outputs=folders["outputs"])
    page.outputs_row.action_button.click()


def _load_lines(page: NgsPage) -> list[str]:
    """載入結果清單 (詳細) 的每一句: 沒問題的是「項目：內容」, 有問題的是自帶項目的完整句子"""
    return [text for (text,) in page.outputs_row.feedback.detail_rows]


def _has_line(page: NgsPage, *parts: str) -> bool:
    return any(all(part in line for part in parts) for line in _load_lines(page))


def test_run_json_link_shows_next_to_the_old_results_warning(
    ngs: NgsPage, shell: FakeShell, folders: dict[str, str]
) -> None:
    shell.ref_path = ""
    _saved_run(folders)
    ngs.fill(outputs=folders["outputs"])
    row = ngs.outputs_row
    assert row.feedback.action_text == "載入"
    assert row.feedback.text == "有 run.json（上次的設定紀錄）"
    assert not row.action_button.isHidden()
    (Path(folders["outputs"]) / "A_primer_trimming").mkdir()
    ngs.fill(outputs=folders["outputs"])
    assert row.feedback.kind is FeedbackKind.WARNING
    assert row.feedback.text == "已有上次的結果，開始分析時會清除"
    assert row.feedback.action_text and not row.action_button.isHidden()
    # 沒有 run.json 的資料夾沒有連結
    empty = Path(folders["outputs"]).parent / "other"
    empty.mkdir()
    ngs.fill(outputs=str(empty))
    assert not ngs.outputs_row.feedback.action_text and ngs.outputs_row.action_button.isHidden()


@pytest.mark.parametrize("custom", ["saved", "unsaved", "none"])
def test_load_fills_the_page_the_same_as_before(
    ngs: NgsPage,
    shell: FakeShell,
    folders: dict[str, str],
    state_file: Path,
    custom: str,
) -> None:
    shell.ref_path = ""
    primer = {
        "saved": PrimerSet("實驗室A", "ACGTACGT", "TTGGCCAA"),
        "unsaved": PrimerSet("", "ACGTACGT", "TTGGCCAA"),
        "none": COI_F1R1,
    }[custom]
    if custom == "saved":
        save_custom_primers([primer], backup_first=False)
    tool = Path(folders["outputs"]).parent / "cutadapt.exe"
    tool.write_bytes(b"")
    _saved_run(
        folders,
        primer_set=primer,
        quality_threshold=27,
        length_threshold=99,
        tools={"cutadapt": str(tool)},
    )
    ngs.fill(outputs=folders["outputs"])
    ngs.outputs_row.action_button.click()
    assert ngs.samples_row.path_field is not None and ngs.database_row.path_field is not None
    assert ngs.samples_row.path_field.path() == folders["samples"]
    assert ngs.database_row.path_field.path() == folders["database_dir"]
    assert ngs.db_combo.currentText() == folders["database"]
    assert ngs.config.primer_set == primer
    assert (ngs.config.quality_threshold, ngs.config.length_threshold) == (27, 99)
    assert ngs.tool_overrides == {"cutadapt": str(tool)}
    assert ngs.outputs_row.path_field is not None
    assert ngs.outputs_row.path_field.path() == folders["outputs"]
    # 全部對得上: 沒有任何一項沒套用, 動作列可以開始, 沒有自動開始
    assert ngs.outputs_row.feedback.kind is FeedbackKind.OK
    assert (
        ngs.outputs_row.feedback.text.startswith("已載入 ")
        and "沒有套用" not in ngs.outputs_row.feedback.text
    )
    assert ngs.action.mode is BarMode.READY and "已載入" in ngs.action.status_text
    assert not ngs.outputs_row.expanded  # 全部對得上時不自動展開清單
    assert not ngs.is_running()
    # 未儲存的自訂組合不寫進 ref/custom_primers.json
    from src import primers

    saved_names = [s.name for s in primers.load_custom_primers().sets]
    assert saved_names == (["實驗室A"] if custom == "saved" else [])
    # 載入後不再提供連結 (已載入); 改輸出資料夾後才回來
    assert ngs.outputs_row.action_button.isHidden()


def test_load_reports_a_missing_sample_folder_and_database(
    ngs: NgsPage, shell: FakeShell, folders: dict[str, str]
) -> None:
    shell.ref_path = ""
    _saved_run(folders, samples_dir=folders["samples"] + "_gone", database_selector="no_such_db")
    _load_into_fresh_page(ngs, folders)
    lines = _load_lines(ngs)
    assert f"樣本資料夾不存在：{folders['samples']}_gone" in lines
    assert "找不到資料庫 no_such_db，請重新選擇" in lines
    assert ngs.outputs_row.feedback.kind is FeedbackKind.WARNING
    assert "2 項沒有套用" in ngs.outputs_row.feedback.text
    assert ngs.db_combo.currentIndex() == -1, "找不到的資料庫不可無聲換成清單裡第一個"
    assert ngs.action.mode is BarMode.BLOCKED
    # 動作列這時寫的是還缺什麼, 看不到「幾項沒有套用」: 清單要自動展開, 而且對不上的排在最前面
    assert "沒有套用" not in ngs.action.status_text
    assert ngs.outputs_row.expanded
    assert set(lines[:2]) == {
        f"樣本資料夾不存在：{folders['samples']}_gone",
        "找不到資料庫 no_such_db，請重新選擇",
    }
    # 其他欄位照常套用
    assert "品質門檻：20" in lines


def test_load_reports_a_missing_database_folder(
    ngs: NgsPage, shell: FakeShell, folders: dict[str, str]
) -> None:
    shell.ref_path = ""
    _saved_run(folders, database_dir=folders["database_dir"] + "_gone")
    _load_into_fresh_page(ngs, folders)
    assert _has_line(ngs, "資料庫資料夾不存在：")


def test_load_reports_changed_samples(
    ngs: NgsPage, shell: FakeShell, folders: dict[str, str]
) -> None:
    shell.ref_path = ""
    _saved_run(
        folders,
        samples=(RecordedSample("OLD", "OLD_R1.fastq", "OLD_R2.fastq"),),
    )
    _load_into_fresh_page(ngs, folders)
    assert _has_line(ngs, "樣本與當時不同：", "少了 1 個（OLD）", "多了 2 個")


def test_load_primer_name_collisions_become_unsaved_custom_sets(
    ngs: NgsPage, shell: FakeShell, folders: dict[str, str]
) -> None:
    shell.ref_path = ""
    same_name_other_sequence = PrimerSet("MiFish-U", "ACGTACGT", "TTGGCCAA")
    _saved_run(folders, primer_set=same_name_other_sequence)
    _load_into_fresh_page(ngs, folders)
    assert ngs.config.primer_set == PrimerSet("", "ACGTACGT", "TTGGCCAA")
    assert _has_line(ngs, "Primer 組合「MiFish-U」", "名稱相同但序列不同")
    assert ngs.params_row  # 參數列仍在, 摘要寫「自訂（未儲存）」
    assert "自訂（未儲存）" in ngs.summary_text()
    _saved_run(folders, primer_set=PrimerSet("不存在的組合", "ACGTACGT", "TTGGCCAA"))
    ngs.fill(outputs=folders["outputs"])
    ngs._on_outputs_changed()
    ngs.outputs_row.action_button.click()
    assert _has_line(ngs, "Primer 組合「不存在的組合」", "不在清單裡")
    assert ngs.config.primer_set.name == ""


def test_load_reports_tools_and_reference_that_do_not_exist(
    ngs: NgsPage, shell: FakeShell, folders: dict[str, str]
) -> None:
    shell.ref_path = "ref_now.xlsx"
    _saved_run(
        folders,
        tools={"blastn": "Z:/nowhere/blastn.exe", "weird": "x"},
        ref_path="Z:/nowhere/ref.xlsx",
    )
    _load_into_fresh_page(ngs, folders)
    assert _has_line(ngs, "工具 blastn 的路徑不存在")
    assert _has_line(ngs, "不認得的工具 weird")
    assert ngs.tool_overrides == {}
    assert _has_line(ngs, "對照表不存在：", "仍使用 ref_now.xlsx")


def test_load_switches_to_an_existing_reference_table(
    ngs: NgsPage, shell: FakeShell, folders: dict[str, str], tmp_path: Path
) -> None:
    shell.ref_path = "ref_now.xlsx"
    ref = tmp_path / "ref_old.xlsx"
    ref.write_bytes(b"")
    _saved_run(folders, ref_path=str(ref))
    _load_into_fresh_page(ngs, folders)
    assert shell.ref_path == str(ref)
    assert "中文名對照表：改用 ref_old.xlsx" in _load_lines(ngs)


def _refuses(ngs: NgsPage, folders: dict[str, str], expect: str) -> None:
    before = (ngs.config.quality_threshold, ngs.config.primer_set)
    _load_into_fresh_page(ngs, folders)
    feedback = ngs.outputs_row.feedback
    assert feedback.kind is FeedbackKind.WARNING and expect in feedback.text
    # 不可載入一半: 欄位與設定都沒變
    assert ngs.samples_row.path_field is not None and ngs.samples_row.path_field.path() == ""
    assert (ngs.config.quality_threshold, ngs.config.primer_set) == before
    assert not ngs.outputs_row.action_button.isHidden(), "修好檔案後可以再按一次"


def test_load_refuses_broken_newer_and_foreign_files(
    ngs: NgsPage, shell: FakeShell, folders: dict[str, str]
) -> None:
    shell.ref_path = ""
    run_file = Path(folders["outputs"]) / "run.json"
    _saved_run(folders)
    good = json.loads(run_file.read_text(encoding="utf-8"))
    run_file.write_text('{"format_version": 1,', encoding="utf-8")
    _refuses(ngs, folders, "不是有效的 JSON")
    run_file.write_text(json.dumps({**good, "format_version": 99}), encoding="utf-8")
    _refuses(ngs, folders, "比這個程式認得的 1 新")
    run_file.write_text(json.dumps({**good, "analysis": "sanger"}), encoding="utf-8")
    _refuses(ngs, folders, "不是 NGS")
    del good["parameters"]["quality_threshold"]
    run_file.write_text(json.dumps(good), encoding="utf-8")
    _refuses(ngs, folders, "parameters.quality_threshold")


def test_english_load_texts(ngs: NgsPage, shell: FakeShell, folders: dict[str, str]) -> None:
    shell.ref_path = ""
    i18n.set_language("en")
    _saved_run(folders, samples_dir=folders["samples"] + "_gone")
    ngs.fill(outputs=folders["outputs"])
    assert ngs.outputs_row.feedback.action_text == "Load"
    ngs.outputs_row.action_button.click()
    assert ngs.outputs_row.feedback.text.endswith("1 not applied")
    assert _has_line(ngs, "Sample folder does not exist: ")


# --- 樣本資訊表列 (只有 NGS) ---


def _info_file(tmp_path: Path, rows: list[list[object]], name: str = "info.xlsx") -> str:
    from openpyxl import Workbook

    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    for row in rows:
        sheet.append(row)
    path = tmp_path / name
    workbook.save(path)
    return str(path)


def _fake_dialog(
    monkeypatch: pytest.MonkeyPatch, method: str, result: str
) -> list[tuple[object, ...]]:
    from PySide6.QtWidgets import QFileDialog

    calls: list[tuple[object, ...]] = []

    def fake(*args: object, **_kwargs: object) -> tuple[str, str]:
        calls.append(args)
        return result, ""

    monkeypatch.setattr(QFileDialog, method, staticmethod(fake))
    return calls


def test_sample_info_row_is_ngs_only_and_follows_compact_mode(
    ngs: NgsPage, sanger: SangerPage
) -> None:
    assert sanger.extra_rows == [] and not hasattr(sanger, "sample_info_row")
    assert ngs.settings_card.separator_ys() and ngs.extra_rows == [ngs.sample_info_row]
    assert ngs.sample_info_row.face.height() == SIZE["set_row_h"]
    ngs.set_compact(True)
    assert ngs.sample_info_row.face.height() == SIZE["set_row_h_compact"]
    assert ngs.sample_info_row.focus_chain()[0] in ngs.tab_chain


def test_unused_state_and_template_button_needs_a_sample_folder(
    ngs: NgsPage, folders: dict[str, str]
) -> None:
    row = ngs.sample_info_row
    assert row.status_text == "未使用"
    assert not row.template_button.isEnabled() and row.template_button.toolTip()
    assert row.choose_button.isVisibleTo(ngs) and not row.remove_button.isVisibleTo(ngs)
    ready_ngs(ngs, folders)
    assert row.template_button.isEnabled() and row.template_button.toolTip() == ""


def test_template_is_saved_then_used_and_remembered(
    ngs: NgsPage, folders: dict[str, str], tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    target = tmp_path / "mine.xlsx"
    calls = _fake_dialog(monkeypatch, "getSaveFileName", str(target))
    ngs.sample_info_row.template_clicked.emit()
    assert target.is_file()
    assert str(calls[0][2]).endswith("sample_info.xlsx")  # 預設檔名
    assert Path(str(calls[0][2])).parent == Path(folders["samples"])  # 預設位置
    row = ngs.sample_info_row
    assert row.status_text == "mine.xlsx · 2 個樣本對上"
    assert row.remove_button.isVisibleTo(ngs) and row.change_button.isVisibleTo(ngs)
    assert ngs.is_ready()
    saved = ui_state.load_state("ngs", (), ui_state.NGS_TEXT_KEYS)
    assert saved["sample_info_path"].endswith("mine.xlsx")


def test_errors_block_start_until_fixed_or_removed(
    ngs: NgsPage, folders: dict[str, str], tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    assert ngs.is_ready()
    bad = _info_file(tmp_path, [["sample", "latitude"], ["SXT-3aL-1", 95], ["ZB-3aU-1", "x"]])
    _fake_dialog(monkeypatch, "getOpenFileName", bad)
    ngs.sample_info_row.choose_clicked.emit()
    row = ngs.sample_info_row
    assert not ngs.is_ready() and not ngs.action.start_button.isEnabled()
    assert row.status_text == "info.xlsx · 有 2 個問題，不能開始"
    assert row.expanded and row.list_row_count == 2  # 錯誤逐筆列出並自動展開
    assert "樣本資訊表有 2 個問題" in ngs.action.status_text
    assert ngs.say().line_id == "form-error-1"  # 蝦虎不可說「可以開始」
    row.remove_clicked.emit()
    assert ngs.is_ready() and row.status_text == "未使用"
    assert ui_state.load_state("ngs", (), ui_state.NGS_TEXT_KEYS).get("sample_info_path") is None


def test_unmatched_names_are_warnings_that_do_not_block(
    ngs: NgsPage, folders: dict[str, str], tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    path = _info_file(tmp_path, [["sample", "station"], ["SXT-3aL-1", "a"], ["ghost", "b"]])
    _fake_dialog(monkeypatch, "getOpenFileName", path)
    ngs.sample_info_row.choose_clicked.emit()
    row = ngs.sample_info_row
    assert ngs.is_ready()
    assert row.status_text == "info.xlsx · 1 個樣本對上，2 個提醒"
    row.toggle_list()
    assert row.list_row_count == 2


def test_sample_info_is_checked_again_when_the_file_or_the_folder_changes(
    ngs: NgsPage, folders: dict[str, str], tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    path = _info_file(tmp_path, [["sample"], ["SXT-3aL-1"], ["ZB-3aU-1"]])
    _fake_dialog(monkeypatch, "getOpenFileName", path)
    ngs.sample_info_row.choose_clicked.emit()
    assert ngs.sample_info_row.status_text == "info.xlsx · 2 個樣本對上"
    _info_file(tmp_path, [["name"], ["SXT-3aL-1"]])  # 回到程式前, 檔案被改壞
    ngs.recheck_sample_info()
    assert not ngs.is_ready() and "不能開始" in ngs.sample_info_row.status_text
    _info_file(tmp_path, [["sample"], ["SXT-3aL-1"], ["ZB-3aU-1"]])
    ngs.recheck_sample_info()
    assert ngs.is_ready()
    make_samples(Path(folders["samples"]), ("NEW-1",))  # 樣本資料夾多一個樣本
    ngs.recheck_sample_info()
    assert ngs.sample_info_row.status_text == "info.xlsx · 2 個樣本對上，1 個提醒"


def test_deleted_table_returns_to_unused_with_a_note_once(
    app: QApplication, state_file: Path, shell: FakeShell, tmp_path: Path
) -> None:
    gone = tmp_path / "gone.xlsx"
    ui_state.save_state("ngs", {"sample_info_path": str(gone)})
    page = NgsPage(shell)  # type: ignore[arg-type]
    page.show()
    try:
        assert page.config.sample_info_path == ""
        assert page.sample_info_row.status_text == "未使用 · 上次用的 gone.xlsx 找不到"
        page._save_state()
        assert "sample_info_path" not in ui_state.load_state("ngs", (), ui_state.NGS_TEXT_KEYS)
    finally:
        page.close()


def test_request_carries_the_sample_info_path(
    ngs: NgsPage, folders: dict[str, str], tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    ready_ngs(ngs, folders)
    path = _info_file(tmp_path, [["sample"], ["SXT-3aL-1"]])
    _fake_dialog(monkeypatch, "getOpenFileName", path)
    ngs.sample_info_row.choose_clicked.emit()
    seen: list[NGSRequest] = []
    run = FakeRun()
    monkeypatch.setattr(ngs_page, "prepare_ngs_run", lambda request: (seen.append(request), run)[1])
    ngs.start_analysis()
    wait_until(run.started.is_set)
    run.gate.set()
    wait_until(lambda: not ngs.is_running())
    assert seen[0].config.sample_info_path == path


def test_loading_run_json_restores_the_table_or_lists_it_as_not_applied(
    ngs: NgsPage, folders: dict[str, str], tmp_path: Path
) -> None:
    path = _info_file(tmp_path, [["sample"], ["SXT-3aL-1"]])
    _saved_run(folders, sample_info_path=path)
    _load_into_fresh_page(ngs, folders)
    assert ngs.config.sample_info_path == path
    assert ngs.sample_info_row.status_text.startswith("info.xlsx")
    Path(path).unlink()
    ngs.config.sample_info_path = ""
    _saved_run(folders, sample_info_path=path)
    ngs.outputs_row.action_button.click()
    assert ngs.config.sample_info_path == ""
    assert any("樣本資訊表不存在" in row[0] for row in ngs.outputs_row.feedback.detail_rows)


def test_old_run_json_without_the_field_loads_as_not_used(
    ngs: NgsPage, folders: dict[str, str]
) -> None:
    settings = _saved_run(folders)
    run_file = Path(folders["outputs"]) / "run.json"
    data = json.loads(run_file.read_text(encoding="utf-8"))
    del data["parameters"]["sample_info"]
    run_file.write_text(json.dumps(data), encoding="utf-8")
    assert settings.sample_info_path is None
    _load_into_fresh_page(ngs, folders)
    assert ngs.config.sample_info_path == "" and ngs.sample_info_row.status_text == "未使用"
