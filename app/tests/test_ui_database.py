"""資料庫頁 (src/ui/database_page.py) 的測試

後端 (prepare_build / prepare_merge / run) 一律換成假物件: 這裡測的是介面怎麼接後端 ——
欄位變動後的檢查流程、檢查結果寫在哪一列、開始前的確認、執行與取消、結果畫面、介面不傳 allow_unmapped。
後端本身由 test_blastdb.py 測; 真實資料的端到端實跑在回報裡。
"""

from collections.abc import Callable, Iterator
import os
from pathlib import Path
import threading
import time
from typing import TYPE_CHECKING, cast

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QCoreApplication
from PySide6.QtWidgets import QApplication

from src.blastdb import (
    BuildRequest,
    BuildResult,
    BuildSummary,
    DatabaseJobError,
    DatabasePreflightError,
    FieldProblem,
    MergeRequest,
    MergeResult,
    MergeSummary,
    SourceInfo,
    TableEntry,
)
from src.ui import database_page, fish_lines
from src.ui.analysis import BarMode, FeedbackKind
from src.ui.database_page import (
    BUILD_STEP_STARTS,
    HINTS,
    MERGE_STEP_STARTS,
    DatabasePage,
    format_size,
    parse_source,
    step_for_fraction,
)
from src.ui.fish_lines import DB_BUILD, DB_MERGE
from src.ui.theme import apply_theme
from src.ui.worker import TaskRunner
from src.utils import i18n
from src.utils.background import ProgressReporter, TaskCancelled

if TYPE_CHECKING:
    from src.ui.page_base import Shell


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


@pytest.fixture(autouse=True)
def _drain_threads() -> Iterator[None]:
    yield
    deadline = time.monotonic() + 5
    while TaskRunner.any_running() and time.monotonic() < deadline:
        QCoreApplication.processEvents()
        time.sleep(0.005)


def wait_until(condition: Callable[[], bool], timeout: float = 5.0) -> None:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        QCoreApplication.processEvents()
        if condition():
            return
        time.sleep(0.005)
    raise AssertionError("condition not met before timeout")


class FakeShell:
    def __init__(self) -> None:
        self.log_shown = 0

    def show_log(self) -> None:
        self.log_shown += 1


# --- 假後端 ---


def build_summary(**overrides: object) -> BuildSummary:
    values: dict[str, object] = {
        "fasta_sequences": 32,
        "from_table": 7,
        "from_accession": 25,
        "multi_header_sequences": 0,
        "table_entries": (TableEntry("LiaoLab1", "1916782", "Rhinogobius nantaiensis"),),
        "table_header": ("seq_id", "taxid"),
        "accession2taxid_path": Path("nucl_gb.accession2taxid.gz"),
        "accession2taxid_bytes": 2_300_000_000,
        "planned_files": ("db.ndb", "db.nin"),
        "estimated_bytes": 100,
        "free_bytes": 10**12,
        "will_overwrite": (),
    }
    values.update(overrides)
    return BuildSummary(**values)  # type: ignore[arg-type]


def build_result(**overrides: object) -> BuildResult:
    values: dict[str, object] = {
        "database_name": "db",
        "output_dir": Path("out"),
        "sequences": 32,
        "from_table": 7,
        "from_accession": 25,
        "unmapped": 0,
        "taxid_count": 29,
        "taxid_without_name": 0,
        "multi_taxid_count": 0,
        "multi_taxid_report": None,
        "no_taxid_report": None,
        "record_file": Path("out/db_build_record.txt"),
        "files": (),
    }
    values.update(overrides)
    return BuildResult(**values)  # type: ignore[arg-type]


class FakeBuildRun:
    """prepare_build 的假結果: run() 回報進度後回傳 result, 或丟出 raises; discarded 記錄 discard() 次數"""

    def __init__(
        self,
        summary: BuildSummary,
        result: BuildResult | None = None,
        raises: BaseException | None = None,
        gate: threading.Event | None = None,
    ) -> None:
        self.summary = summary
        self.result = result or build_result()
        self.raises = raises
        self.gate = gate
        self.discarded = 0
        self.ran = 0

    def run(self, report: ProgressReporter | None = None, cancel: threading.Event | None = None):
        self.ran += 1
        if report is not None:
            report("查詢 accession2taxid", 0.3)
        if self.gate is not None:
            while not self.gate.wait(0.005):
                if cancel is not None and cancel.is_set():
                    raise TaskCancelled
        if self.raises is not None:
            raise self.raises
        return self.result

    def discard(self) -> None:
        self.discarded += 1


class Backend:
    """換掉 database_page 裡的 prepare_build / prepare_merge, 記錄收到的 request"""

    def __init__(self, monkeypatch: pytest.MonkeyPatch) -> None:
        self.build_requests: list[BuildRequest] = []
        self.merge_requests: list[MergeRequest] = []
        self.build_factory: Callable[[BuildRequest], FakeBuildRun] = lambda _r: FakeBuildRun(
            build_summary()
        )
        self.merge_factory: Callable[[MergeRequest], FakeBuildRun] | None = None
        self.runs: list[FakeBuildRun] = []
        monkeypatch.setattr(database_page, "prepare_build", self._build)
        monkeypatch.setattr(database_page, "prepare_merge", self._merge)

    def _build(self, request: BuildRequest, report=None, cancel=None):
        self.build_requests.append(request)
        run = self.build_factory(request)
        self.runs.append(run)
        return run

    def _merge(self, request: MergeRequest):
        self.merge_requests.append(request)
        assert self.merge_factory is not None
        run = self.merge_factory(request)
        self.runs.append(run)
        return run


@pytest.fixture
def backend(monkeypatch: pytest.MonkeyPatch) -> Backend:
    return Backend(monkeypatch)


@pytest.fixture
def page(app: QApplication, backend: Backend) -> Iterator[DatabasePage]:
    shell = FakeShell()
    widget = DatabasePage(cast("Shell", shell))
    widget.resize(700, 900)
    widget.show()
    yield widget
    widget._cancel_prepare()
    widget.close()


BUILD_VALUES = {
    "fasta": "seqs.fasta",
    "accession2taxid": "a2t.gz",
    "taxdb": "taxdb.tar.gz",
    "title": "db",
    "output": "out",
}


def fill_build(page: DatabasePage, **overrides: str) -> None:
    values = {**BUILD_VALUES, **overrides}
    page.fill(DB_BUILD, **{k: v for k, v in values.items() if v})


def ready(page: DatabasePage) -> None:
    wait_until(lambda: page.is_ready())


# --- 說明與缺欄位 ---


def test_every_input_row_has_a_one_line_hint_in_both_operations(page: DatabasePage) -> None:
    """每一項輸入都有一行說明 (空白時顯示在欄位下方); 沒有說明的欄位會讓使用者不知道要放什麼"""
    for op in (DB_BUILD, DB_MERGE):
        page.set_op(op)
        for key, row in page._rows().items():
            assert row.feedback.kind is FeedbackKind.MUTED, (op, key)
            assert row.feedback.text, (op, key)
            assert "\n" not in row.feedback.text
    assert set(HINTS) >= {"fasta", "accession2taxid", "seq_table", "taxdb", "title", "output"}


def test_empty_page_blocks_start_and_lists_what_is_missing(page: DatabasePage) -> None:
    assert not page.is_ready()
    assert page.action.mode is BarMode.BLOCKED
    assert "序列 FASTA" in page.action.status_text and "taxdb" in page.action.status_text
    assert not page.action.start_button.isEnabled()
    assert page.action.start_button.text() == "開始建庫"
    page.set_op(DB_MERGE)
    assert page.action.start_button.text() == "開始合併"
    assert "來源資料庫" in page.action.status_text


def test_partial_page_does_not_call_backend(page: DatabasePage, backend: Backend) -> None:
    page.fill(DB_BUILD, fasta="seqs.fasta", taxdb="taxdb.tar.gz")
    time.sleep(0.5)
    QCoreApplication.processEvents()
    assert backend.build_requests == []


# --- 檢查流程 ---


def test_passing_check_shows_plan_and_enables_start(page: DatabasePage, backend: Backend) -> None:
    fill_build(page)
    assert page.action.status_text == "檢查中…"
    ready(page)
    request = backend.build_requests[-1]
    assert request.fasta == Path("seqs.fasta") and request.title == "db"
    assert request.allow_overwrite is False
    assert request.allow_unmapped is False, "介面不可傳 allow_unmapped=True (只給命令列)"
    assert not page.plan.isHidden() and page.plan.items
    assert page.plan.items[0] == ("序列", "32 條")
    rows = page.build_rows
    assert rows["fasta"].feedback.text == "32 條序列"
    assert rows["seq_table"].feedback.kind is FeedbackKind.OK
    assert rows["output"].feedback.detail_rows == (("db.ndb",), ("db.nin",))
    assert page.action.start_button.isEnabled() and page.action.mode is BarMode.READY


def test_table_entries_are_listed_with_taxdb_names_for_confirmation(
    page: DatabasePage, backend: Backend
) -> None:
    fill_build(page, seq_table="table.tsv")
    ready(page)
    feedback = page.build_rows["seq_table"].feedback
    assert feedback.detail_rows == (("LiaoLab1", "1916782", "Rhinogobius nantaiensis"),)
    assert "seq_id" in feedback.detail_note, "被當標題列略過的第一列要說出來"


def test_problems_are_written_under_their_own_field_and_block_start(
    page: DatabasePage, backend: Backend
) -> None:
    def fail(request: BuildRequest) -> FakeBuildRun:
        raise DatabasePreflightError(
            (
                FieldProblem("fasta", "invalid", "FASTA 有問題", "編號重複：\nA\nB", ("A", "B")),
                FieldProblem("taxdb", "invalid", "taxdb 不完整", "缺 taxdb.bti"),
                FieldProblem("tools", "invalid", "工具檢查失敗", "makeblastdb 不可用"),
            )
        )

    backend.build_factory = fail
    fill_build(page)
    wait_until(lambda: len(backend.build_requests) == 1 and not page._preparing)
    assert page.build_rows["fasta"].feedback.kind is FeedbackKind.ERROR
    assert page.build_rows["fasta"].feedback.detail_rows == (("A",), ("B",))
    assert page.build_rows["taxdb"].feedback.text == "缺 taxdb.bti"
    assert page.build_rows["title"].feedback.kind is FeedbackKind.MUTED, "沒問題的欄位不標錯"
    assert not page.is_ready() and not page.action.start_button.isEnabled()
    assert "makeblastdb" in page.action.status_text or page.action.mode is BarMode.BLOCKED
    # 改欄位就清掉舊的錯誤並重新檢查
    backend.build_factory = lambda _r: FakeBuildRun(build_summary())
    fill_build(page, taxdb="taxdb2.tar.gz")
    ready(page)
    assert page.build_rows["fasta"].feedback.kind is FeedbackKind.OK


def test_stale_check_result_is_discarded(page: DatabasePage, backend: Backend) -> None:
    """檢查期間欄位又改了: 舊的結果丟掉並 discard (建庫的 taxdb 暫存要清)"""
    gate = threading.Event()

    made: dict[str, FakeBuildRun] = {}

    def slow(request: BuildRequest) -> FakeBuildRun:
        if request.title == "slow":
            gate.wait(2)
        made[request.title] = FakeBuildRun(build_summary())
        return made[request.title]

    backend.build_factory = slow
    fill_build(page, title="slow")
    wait_until(lambda: len(backend.build_requests) == 1)
    fill_build(page, title="fresh")
    ready(page)
    gate.set()
    wait_until(lambda: "slow" in made and made["slow"].discarded == 1)
    assert page._prepared is made["fresh"]
    assert made["fresh"].discarded == 0


# --- 覆蓋確認 ---


def exists_problem() -> DatabasePreflightError:
    return DatabasePreflightError(
        (
            FieldProblem(
                "output",
                "exists",
                "已有同名資料庫",
                "輸出資料夾已有同名資料庫：",
                ("db.ndb", "db.nin"),
            ),
        )
    )


def test_existing_database_asks_before_overwriting(
    page: DatabasePage, backend: Backend, monkeypatch: pytest.MonkeyPatch
) -> None:
    def factory(request: BuildRequest) -> FakeBuildRun:
        if not request.allow_overwrite:
            raise exists_problem()
        return FakeBuildRun(build_summary(will_overwrite=("db.ndb",)))

    backend.build_factory = factory
    fill_build(page)
    wait_until(lambda: page.is_ready())
    assert page.build_rows["output"].feedback.kind is FeedbackKind.WARNING
    asked: list[list[str]] = []
    monkeypatch.setattr(
        page, "ask_overwrite", lambda: (asked.append(page.overwrite_names()), False)[1]
    )
    page.action.start_button.click()
    assert asked == [["db.ndb", "db.nin"]]
    assert all(not r.allow_overwrite for r in backend.build_requests), (
        "不同意就不能帶 allow_overwrite"
    )
    assert not page.is_running()
    monkeypatch.setattr(page, "ask_overwrite", lambda: True)
    page.action.start_button.click()
    wait_until(lambda: page._view == "result")
    assert backend.build_requests[-1].allow_overwrite is True
    assert backend.runs[-1].ran == 1


# --- 執行、結果、取消 ---


def test_run_shows_progress_then_result_with_open_buttons(
    page: DatabasePage, backend: Backend
) -> None:
    gate = threading.Event()
    result = build_result(multi_taxid_count=2, multi_taxid_report=Path("out/db_multi_taxid.tsv"))
    backend.build_factory = lambda _r: FakeBuildRun(build_summary(), result, gate=gate)
    fill_build(page)
    ready(page)
    page.action.start_button.click()
    assert page.is_running() and page._view == "run"
    wait_until(lambda: page._text == "查詢 accession2taxid")
    assert page._step == 0 and page.progress.current == 0
    assert page.action.mode is BarMode.RUNNING
    assert page.say().line_id == "db-1-1"
    gate.set()
    wait_until(lambda: page._view == "result")
    assert not page.is_running()
    assert page.result_card.items[0] == ("序列數", "32")
    assert any(
        "2" in value and "db_multi_taxid.tsv" in value for _l, value in page.result_card.items
    )
    assert page.open_report_button.isVisibleTo(page.result_view)
    assert page.say().line_id == "db-done-1"
    assert page.action.start_button.text() == "回到設定"
    page.action.start_button.click()
    assert page._view == "form"


def test_unmapped_sequences_return_to_the_form_with_the_full_list(
    page: DatabasePage, backend: Backend
) -> None:
    items = tuple(f"LiaoLab{i}" for i in range(1, 8))
    error = DatabasePreflightError(
        (FieldProblem("fasta", "unmapped", "有序列對不到 taxid", "7 條對不到", items),)
    )
    backend.build_factory = lambda _r: FakeBuildRun(build_summary(), raises=error)
    fill_build(page)
    ready(page)
    page.action.start_button.click()
    wait_until(lambda: not page.is_running())
    assert page._view == "form"
    feedback = page.build_rows["fasta"].feedback
    assert feedback.kind is FeedbackKind.ERROR and len(feedback.detail_rows) == 7
    assert not page.is_ready()
    assert page.say().line_id == "db-unmapped-1"
    assert all(not r.allow_unmapped for r in backend.build_requests)


def test_job_failure_shows_full_reason_in_banner(page: DatabasePage, backend: Backend) -> None:
    backend.build_factory = lambda _r: FakeBuildRun(
        build_summary(), raises=DatabaseJobError("建庫失敗（步驟：X）\n輸入：A\n原因：B")
    )
    fill_build(page)
    ready(page)
    page.action.start_button.click()
    wait_until(lambda: page._view == "result")
    assert page.result_card.isHidden()
    banner = page.failure_banner
    assert banner.isVisibleTo(page.result_view) and banner.detail_edit is not None
    assert "原因：B" in banner.detail_edit.toPlainText()
    assert page.say().mood is fish_lines.Mood.FAIL
    assert page.action.start_button.text() == "回到設定"


def test_cancel_returns_to_the_form_and_checks_again(page: DatabasePage, backend: Backend) -> None:
    gate = threading.Event()
    backend.build_factory = lambda _r: FakeBuildRun(build_summary(), gate=gate)
    fill_build(page)
    ready(page)
    page.action.start_button.click()
    wait_until(lambda: page._text != "")
    page.action.cancel_button.click()
    assert page.action.mode is BarMode.CANCELLING
    wait_until(lambda: not page.is_running())
    assert page._view == "form"
    assert page.say().line_id == "db-cancelled-1"
    count = len(backend.build_requests)
    wait_until(lambda: len(backend.build_requests) > count and page._prepared is not None)
    wait_until(lambda: page.action.mode is BarMode.CANCELLED)
    assert page.action.start_button.isEnabled(), "取消後可以再開始 (已重新檢查)"


# --- 合併 ---


def make_database(folder: Path, name: str) -> None:
    folder.mkdir(parents=True, exist_ok=True)
    for ext in ("nin", "nsq", "ndb"):
        (folder / f"{name}.{ext}").write_bytes(b"x")


def test_parse_source_accepts_database_files_and_single_database_folders(tmp_path: Path) -> None:
    make_database(tmp_path / "a", "main_db")
    (tmp_path / "a" / "main_db.00.ndb").write_bytes(b"x")
    source = parse_source(str(tmp_path / "a" / "main_db.ndb"))
    assert not isinstance(source, str) and source.name == "main_db"
    volume = parse_source(str(tmp_path / "a" / "main_db.00.ndb"))
    assert not isinstance(volume, str) and volume.name == "main_db", "分卷檔去掉 .NN 才是資料庫名稱"
    folder = parse_source(str(tmp_path / "a"))
    assert not isinstance(folder, str) and folder.name == "main_db"
    make_database(tmp_path / "b", "one")
    make_database(tmp_path / "b", "two")
    many = parse_source(str(tmp_path / "b"))
    assert isinstance(many, str) and "2" in many, "資料夾裡有多個資料庫: 不替使用者猜"
    assert isinstance(parse_source(str(tmp_path / "none")), str)
    (tmp_path / "x.txt").write_text("x")
    assert isinstance(parse_source(str(tmp_path / "x.txt")), str)
    (tmp_path / "empty").mkdir()
    assert isinstance(parse_source(str(tmp_path / "empty")), str)


def merge_summary(**overrides: object) -> MergeSummary:
    sources = (
        SourceInfo("main_db", Path("a"), "database", (Path("main_db.nin"),), 4_500_000_000, True),
        SourceInfo("add_on", Path("b"), "database", (Path("add_on.nin"),), 1_000_000, True),
    )
    values: dict[str, object] = {
        "sources": sources,
        "copy_files": 5,
        "copy_bytes": 4_501_000_000,
        "taxdb_copied_from": None,
        "free_bytes": None,
        "planned_files": ("Mix.nal", "Mix_merge_record.txt"),
        "will_overwrite": (),
    }
    values.update(overrides)
    return MergeSummary(**values)  # type: ignore[arg-type]


class FakeMergeRun(FakeBuildRun):
    def __init__(self, summary: MergeSummary, result: MergeResult) -> None:
        super().__init__(build_summary(), None)
        self.summary = summary  # type: ignore[assignment]
        self.result = result  # type: ignore[assignment]


def test_merge_flow_shows_copy_size_and_ngs_hint(
    page: DatabasePage, backend: Backend, tmp_path: Path
) -> None:
    make_database(tmp_path / "a", "main_db")
    make_database(tmp_path / "b", "add_on")
    out = tmp_path / "out"
    result = MergeResult(
        name="Mix",
        selector="(Combined) Mix",
        output_dir=out,
        alias_file=out / "Mix.nal",
        members=("main_db", "add_on"),
        copied_files=(),
        copied_bytes=0,
        record_file=out / "Mix_merge_record.txt",
        sequences=100,
    )
    backend.merge_factory = lambda _r: FakeMergeRun(merge_summary(), result)
    page.fill(
        DB_MERGE,
        source1=str(tmp_path / "a" / "main_db.ndb"),
        source2=str(tmp_path / "b"),
        name="Mix",
        output=str(out),
    )
    ready(page)
    request = backend.merge_requests[-1]
    assert [s.name for s in request.sources] == ["main_db", "add_on"]
    assert request.name == "Mix" and request.allow_overwrite is False
    assert ("要複製到輸出資料夾", "5 個檔案，4.2 GB") in page.plan.items
    assert "複製 4.2 GB" in page.action.status_text
    page.action.start_button.click()
    wait_until(lambda: page._view == "result")
    assert "(Combined) Mix" in page.result_note.text() and "NGS" in page.result_note.text()
    assert not page.open_report_button.isVisibleTo(page.result_view)
    assert page.say().line_id == "dbm-done-1"


def test_merge_source_that_cannot_be_used_is_reported_on_its_row_without_calling_backend(
    page: DatabasePage, backend: Backend, tmp_path: Path
) -> None:
    make_database(tmp_path / "a", "main_db")
    page.fill(
        DB_MERGE,
        source1=str(tmp_path / "a" / "main_db.ndb"),
        source2=str(tmp_path / "missing.ndb"),
        name="Mix",
        output=str(tmp_path),
    )
    page._start_prepare()
    assert page.merge_rows["source2"].feedback.kind is FeedbackKind.ERROR
    assert page.merge_rows["source1"].feedback.kind is FeedbackKind.MUTED
    assert backend.merge_requests == []
    assert not page.is_ready()


def test_extra_source_rows_are_added_up_to_the_limit(page: DatabasePage) -> None:
    page.set_op(DB_MERGE)
    for _ in range(database_page.MAX_SOURCES):
        page.add_source_button.click()
    keys = [k for k in page.merge_rows if k.startswith("source")]
    assert len(keys) == database_page.MAX_SOURCES
    assert not page.add_source_button.isVisibleTo(page.merge_view)


# --- 純函式與蝦虎的句子 ---


def test_step_for_fraction_follows_the_backend_checkpoints() -> None:
    """分界要和 blastdb.py 的 _say 比例一致: 查 taxid → 0.75 整理標頭 → 0.8 建庫 → 0.95 安裝"""
    steps = [
        step_for_fraction(f, BUILD_STEP_STARTS) for f in (None, 0.02, 0.74, 0.75, 0.8, 0.95, 1.0)
    ]
    assert steps == [0, 0, 0, 1, 2, 3, 3]
    assert [step_for_fraction(f, MERGE_STEP_STARTS) for f in (0.0, 0.9, 0.95, 1.0)] == [0, 0, 1, 1]


def test_backend_fractions_still_match_the_step_boundaries() -> None:
    """守門: blastdb.py 回報的比例改了, 里程碑的分界也要跟著改"""
    source = (Path(__file__).parent.parent / "src" / "blastdb.py").read_text(encoding="utf-8")
    for fraction in ("0.75", "0.8", "0.95"):
        assert f"), {fraction})" in source or f", {fraction})" in source, fraction


def test_format_size() -> None:
    assert format_size(4_700_000_000) == "4.4 GB"
    assert format_size(5 * 1024**2) == "5.0 MB"


def test_database_lines_are_all_reachable_translated_and_marked_unreviewed() -> None:
    """17 句新對白都要: 在 LINES 裡、標為未審、有英文、而且真的有某個情境會說到 (沒有死句)"""
    from src.utils.translations import EN

    said: set[str] = set()
    for op in (DB_BUILD, DB_MERGE):
        for missing in ([], ["a"], ["a", "b", "c", "d"]):
            for errors, unmapped in ((False, 0), (True, 0), (True, 3)):
                said.update(fish_lines.db_form_candidates(op, missing, 4, errors, unmapped))
        for step in range(4 if op == DB_BUILD else 2):
            said.add(fish_lines.pick_db_running(op, step, 0.0).line_id)
        said.add(fish_lines.pick_db_done(op, 3).line_id)
    said.add(fish_lines.pick_db_cancelled().line_id)
    new_ids = set(fish_lines.UNREVIEWED_LINES)
    assert new_ids <= said, f"沒有情境會說到: {sorted(new_ids - said)}"
    assert new_ids <= fish_lines.UNREVIEWED_IDS and "form-error-1" in fish_lines.UNREVIEWED_IDS
    for line_id in new_ids:
        assert fish_lines.LINES[line_id] in EN, line_id
    reviewed = set(fish_lines.LINES) - fish_lines.UNREVIEWED_IDS
    assert reviewed.isdisjoint(new_ids), "未審的句子不可混進已審的"


def test_problem_feedback_keeps_the_instruction_visible() -> None:
    """第一行放不下會被省略號吃掉, 所以「怎麼處理」那一句要放到展開清單上方的說明"""
    problem = FieldProblem("fasta", "unmapped", "標題", "有 2 條對不到。請補進對照表", ("A", "B"))
    feedback = database_page.problem_feedback(problem)
    assert feedback.text == "有 2 條對不到"
    assert feedback.detail_note == "請補進對照表"
    assert feedback.detail_rows == (("A",), ("B",))
    single = database_page.problem_feedback(FieldProblem("taxdb", "invalid", "t", "缺檔。請重抓"))
    assert single.text == "缺檔。請重抓" and single.detail_note == "", "沒有清單時不拆句"


def test_changing_the_op_clears_old_results(page: DatabasePage, backend: Backend) -> None:
    fill_build(page)
    ready(page)
    page.set_op(DB_MERGE)
    assert page.plan.isHidden() and page._prepared is None
    assert backend.runs[0].discarded == 1
    page.set_op(DB_BUILD)
    assert page.build_rows["fasta"].feedback.kind in (FeedbackKind.MUTED, FeedbackKind.OK)


def test_request_without_title_still_blocks(page: DatabasePage) -> None:
    fill_build(page, title="")
    assert page._build_request() is None
