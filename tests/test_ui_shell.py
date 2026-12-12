"""新介面外殼 (src/ui) 的測試: tokens 對比度、背景工作、log handler、ui_state、語言切換、左欄對照表區、錯誤框版本標示

不需要人操作: 用 offscreen 平台建立 QApplication。
"""

import ast
from collections.abc import Callable, Iterator
from datetime import datetime, timedelta
import json
import logging
import os
from pathlib import Path
import threading
import time
from unittest import mock

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QCoreApplication, QRect
from PySide6.QtGui import QColor
from PySide6.QtWidgets import QApplication, QMessageBox, QPlainTextEdit

from src.ui import main_window, tokens
from src.ui.log_panel import MAX_LINES, LogPanel, QtLogHandler, color_for_level
from src.ui.main_window import (
    MainWindow,
    StartupInfo,
    build_banner_specs,
    resolve_window_rect,
)
from src.ui.rail import RefState, RefTableCard, classify_ref
from src.ui.theme import apply_theme
from src.ui.worker import TaskRunner
from src.utils import i18n, ui_state
from src.utils.background import TaskCancelled
from src.utils.excel_utils import REF_STALE_AFTER_DAYS
from src.utils.path_utils import get_project_root
from src.utils.tools import AppVersion, ToolStatus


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


def wait_until(condition: Callable[[], bool], timeout: float = 5.0) -> None:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        QCoreApplication.processEvents()
        if condition():
            return
        time.sleep(0.005)
    raise AssertionError("condition not met before timeout")


# --- tokens 對比度 ---


def luminance(color: str) -> float:
    def channel(value: int) -> float:
        c = value / 255
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    q = QColor(color)
    return 0.2126 * channel(q.red()) + 0.7152 * channel(q.green()) + 0.0722 * channel(q.blue())


def contrast(a: str, b: str) -> float:
    la, lb = sorted((luminance(a), luminance(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


TEXT_PAIRS = [
    (tokens.INK, tokens.SURFACE, 17.9),
    (tokens.INK, tokens.BG, 16.7),
    (tokens.TEXT_MUTED, tokens.BG, 5.7),
    (tokens.TEXT_MUTED, tokens.SURFACE, 6.1),
    (tokens.INK, tokens.SURFACE_HOVER, 16.0),
    (tokens.INK, tokens.SURFACE_PRESS, 14.5),
    (tokens.INK, tokens.BRAND_YELLOW, 12.7),
    (tokens.INK, tokens.YELLOW_HOVER, 14.1),
    (tokens.INK, tokens.YELLOW_PRESS, 10.7),
    (tokens.RAIL_TEXT, tokens.RAIL_BG, 15.0),
    (tokens.RAIL_MUTED, tokens.RAIL_BG, 6.1),
    (tokens.RAIL_MUTED, tokens.RAIL_HOVER, 5.2),
    (tokens.SUCCESS, tokens.SUCCESS_BG, 5.7),
    (tokens.SUCCESS, tokens.SURFACE, 6.5),
    (tokens.WARNING, tokens.WARNING_BG, 5.4),
    (tokens.ERROR, tokens.ERROR_BG, 5.8),
    (tokens.STEP_DONE_TEXT, tokens.STEP_DONE_BG, 17.9),
    (tokens.INK, tokens.SELECTION_BG, 16.6),  # 規格沒寫數字, 此值為實測
]


@pytest.mark.parametrize(("fg", "bg", "spec_value"), TEXT_PAIRS)
def test_text_contrast_meets_wcag_and_matches_spec(fg: str, bg: str, spec_value: float) -> None:
    ratio = contrast(fg, bg)
    assert ratio >= 4.5, f"{fg} on {bg}: {ratio:.2f}"
    assert abs(ratio - spec_value) < 0.15, f"規格寫 {spec_value}, 實測 {ratio:.2f}"


def test_non_text_border_contrast() -> None:
    assert contrast(tokens.BORDER_INPUT, tokens.SURFACE) >= 3.0


def test_rail_dots_visible_on_dark_rail() -> None:
    for color in (tokens.RAIL_DOT_OK, tokens.RAIL_DOT_WARN, tokens.RAIL_DOT_ERROR):
        assert contrast(color, tokens.RAIL_BG) >= 3.0


# --- TaskRunner ---


def test_task_runner_progress_then_done(app: QApplication) -> None:
    runner = TaskRunner()
    progress: list[tuple[str, object]] = []
    done: list[object] = []
    main_thread = threading.get_ident()
    delivered_in: list[int] = []
    runner.progress.connect(
        lambda t, f: (progress.append((t, f)), delivered_in.append(threading.get_ident()))
    )
    runner.done.connect(done.append)

    def work(report, cancel):
        report("a", 0.5)
        report("b")
        return 42

    runner.start(work)
    assert runner.running
    wait_until(lambda: bool(done))
    assert progress == [("a", 0.5), ("b", None)]
    assert done == [42]
    assert not runner.running
    assert set(delivered_in) == {main_thread}


def test_task_runner_failed_carries_exception(
    app: QApplication, caplog: pytest.LogCaptureFixture
) -> None:
    runner = TaskRunner()
    failures: list[object] = []
    runner.failed.connect(failures.append)
    error = ValueError("boom")

    def work(report, cancel):
        raise error

    with caplog.at_level(logging.ERROR):
        runner.start(work)
        wait_until(lambda: bool(failures))
    assert failures == [error]
    assert any(r.exc_info and r.exc_info[1] is error for r in caplog.records), "log 要有完整 stack"


def test_task_runner_cancel_and_any_running(app: QApplication) -> None:
    runner = TaskRunner()
    cancelled: list[bool] = []
    runner.cancelled.connect(lambda: cancelled.append(True))
    release = threading.Event()
    started = threading.Event()

    def work(report, cancel):
        started.set()
        cancel.wait(5)
        release.wait(5)  # 模擬「已要求取消但外部指令還沒跑完」
        raise TaskCancelled

    runner.start(work)
    assert started.wait(5)
    assert TaskRunner.any_running()
    assert not runner.cancelling
    runner.cancel()
    assert runner.cancelling
    assert TaskRunner.any_running(), "已要求取消但工作還沒結束, any_running 仍要是 True"
    release.set()
    wait_until(lambda: bool(cancelled))
    wait_until(lambda: not TaskRunner.any_running())
    assert not runner.running


def test_task_runner_survives_destroyed_receiver(app: QApplication) -> None:
    """runner 的 C++ 物件被銷毀後, 背景執行緒再回報不可丟例外殺掉自己"""
    from shiboken6 import delete

    runner = TaskRunner()
    gate = threading.Event()
    finished = threading.Event()

    def work(report, cancel):
        gate.wait(5)
        report("late", 0.1)
        finished.set()
        return 1

    runner.start(work)
    delete(runner)
    gate.set()
    assert finished.wait(5)
    wait_until(lambda: not TaskRunner.any_running())


# --- QtLogHandler / LogPanel ---


def make_panel() -> tuple[logging.Logger, QtLogHandler, LogPanel]:
    handler = QtLogHandler()
    logger = logging.getLogger(f"test_ui_shell.{id(handler)}")
    logger.setLevel(logging.INFO)
    logger.propagate = False
    logger.addHandler(handler)
    return logger, handler, LogPanel(handler)


def test_log_handler_delivers_from_other_thread_with_colors(app: QApplication) -> None:
    logger, _handler, panel = make_panel()
    thread = threading.Thread(
        target=lambda: (
            logger.info("info-line"),
            logger.warning("warn-line"),
            logger.error("err-line"),
        )
    )
    thread.start()
    thread.join()
    wait_until(lambda: "err-line" in panel.plain_text())
    lines = panel.plain_text().splitlines()
    assert [("info-line" in x, "warn-line" in x, "err-line" in x) for x in lines] == [
        (True, False, False),
        (False, True, False),
        (False, False, True),
    ]
    assert color_for_level(logging.INFO) == tokens.INK
    assert color_for_level(logging.WARNING) == tokens.WARNING
    assert color_for_level(logging.ERROR) == tokens.ERROR
    assert color_for_level(logging.CRITICAL) == tokens.ERROR
    block = panel.edit.document().findBlockByNumber(2)
    color = block.begin().fragment().charFormat().foreground().color().name().upper()
    assert color == tokens.ERROR


def test_log_panel_caps_lines_and_notes_truncation(app: QApplication) -> None:
    logger, handler, panel = make_panel()
    for i in range(MAX_LINES + 20):
        logger.info("line %d", i)
    wait_until(lambda: f"line {MAX_LINES + 19}" in panel.plain_text())
    assert panel.edit.document().blockCount() == MAX_LINES
    assert str(MAX_LINES) in panel.note_label.text()
    # 新面板用歷史補齊, 同樣只留 MAX_LINES 行
    again = LogPanel(handler)
    assert again.edit.document().blockCount() == MAX_LINES
    assert "line 20" in again.plain_text().splitlines()[0]


# --- ui_state: 記住上次選擇 ---

SECTION = "ngs"
FOLDER_KEYS = ("samples_path",)
TEXT_KEYS = ("database_selector",)


def test_state_round_trip(state_file: Path, tmp_path: Path) -> None:
    samples = tmp_path / "samples"
    samples.mkdir()
    ui_state.save_state(SECTION, {"samples_path": str(samples), "database_selector": "db"})

    loaded = ui_state.load_state(SECTION, FOLDER_KEYS, TEXT_KEYS)

    assert loaded == {"samples_path": str(samples), "database_selector": "db"}


def test_missing_file_means_empty_state(state_file: Path) -> None:
    assert ui_state.load_state(SECTION, FOLDER_KEYS, TEXT_KEYS) == {}


@pytest.mark.parametrize("content", ["{not json", "[1, 2]", '"text"', ""])
def test_corrupt_file_means_empty_state_and_is_logged(
    state_file: Path, content: str, caplog: pytest.LogCaptureFixture
) -> None:
    state_file.parent.mkdir(parents=True, exist_ok=True)
    state_file.write_text(content, encoding="utf-8")

    with caplog.at_level("WARNING"):
        assert ui_state.load_state(SECTION, FOLDER_KEYS, TEXT_KEYS) == {}

    assert "以空白開始" in caplog.text


def test_wrong_field_types_are_skipped_individually(
    state_file: Path, tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    good = tmp_path / "good"
    good.mkdir()
    state_file.parent.mkdir(parents=True, exist_ok=True)
    state_file.write_text(
        json.dumps({SECTION: {"samples_path": 123, "database_selector": str(good)}}),
        encoding="utf-8",
    )

    with caplog.at_level("WARNING"):
        loaded = ui_state.load_state(SECTION, FOLDER_KEYS, TEXT_KEYS)

    assert loaded == {"database_selector": str(good)}  # 文字欄位不檢查是不是資料夾
    assert "samples_path" in caplog.text


def test_section_that_is_not_an_object_is_ignored(state_file: Path) -> None:
    state_file.parent.mkdir(parents=True, exist_ok=True)
    state_file.write_text(json.dumps({SECTION: ["x"]}), encoding="utf-8")

    assert ui_state.load_state(SECTION, FOLDER_KEYS, TEXT_KEYS) == {}


def test_folder_that_no_longer_exists_is_not_restored(state_file: Path, tmp_path: Path) -> None:
    ui_state.save_state(
        SECTION, {"samples_path": str(tmp_path / "gone"), "database_selector": "db"}
    )

    assert ui_state.load_state(SECTION, FOLDER_KEYS, TEXT_KEYS) == {"database_selector": "db"}


def test_saving_one_section_keeps_the_others(state_file: Path) -> None:
    ui_state.save_state("sanger", {"database": "Teleostei-12S"})
    ui_state.save_state(SECTION, {"database_selector": "db"})

    assert ui_state.load_state("sanger", (), ("database",)) == {"database": "Teleostei-12S"}


def test_save_over_corrupt_file_replaces_it(state_file: Path) -> None:
    state_file.parent.mkdir(parents=True, exist_ok=True)
    state_file.write_text("{broken", encoding="utf-8")

    ui_state.save_state(SECTION, {"database_selector": "db"})

    assert ui_state.load_state(SECTION, (), TEXT_KEYS) == {"database_selector": "db"}


def test_save_failure_is_logged_not_raised(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    blocker = tmp_path / "logs"
    blocker.write_text("我是檔案, 不是資料夾", encoding="utf-8")
    monkeypatch.setattr(ui_state, "STATE_FILE", blocker / "ui_state.json")

    with caplog.at_level("WARNING"):
        ui_state.save_state(SECTION, {"database_selector": "db"})

    assert "無法儲存介面記錄" in caplog.text


# --- ui_state: 類型與視窗位置 ---


def test_ui_state_mode_roundtrip_and_validation(state_file: Path) -> None:
    assert ui_state.load_mode() is None
    ui_state.save_language("en")
    ui_state.save_mode("sanger")
    assert ui_state.load_mode() == "sanger"
    assert ui_state.load_language() == "en", "寫入新鍵不可蓋掉既有的鍵"
    state_file.write_text('{"mode": "other"}', encoding="utf-8")
    assert ui_state.load_mode() is None
    with pytest.raises(ValueError):
        ui_state.save_mode("other")


def test_ui_state_window_roundtrip_and_validation(state_file: Path) -> None:
    assert ui_state.load_window() is None
    ui_state.save_window(10, 20, 1000, 600)
    assert ui_state.load_window() == {"x": 10, "y": 20, "width": 1000, "height": 600}
    state_file.write_text(
        '{"window": {"x": 1, "y": "2", "width": 3, "height": 4}}', encoding="utf-8"
    )
    assert ui_state.load_window() is None
    state_file.write_text(
        '{"window": {"x": true, "y": 2, "width": 3, "height": 4}}', encoding="utf-8"
    )
    assert ui_state.load_window() is None


SCREEN = QRect(0, 0, 1920, 1040)


def test_window_rect_centers_when_saved_position_is_offscreen() -> None:
    saved = {"x": 5000, "y": 3000, "width": 1000, "height": 600}
    rect = resolve_window_rect(saved, [SCREEN])
    assert rect == QRect((1920 - 1000) // 2, (1040 - 600) // 2, 1000, 600)


def test_window_rect_keeps_saved_position_and_clamps_size() -> None:
    saved = {"x": 100, "y": 50, "width": 100, "height": 100}
    rect = resolve_window_rect(saved, [SCREEN])
    assert (rect.x(), rect.y()) == (100, 50)
    assert (rect.width(), rect.height()) == (
        tokens.SIZE["window_min_w"],
        tokens.SIZE["window_min_h"],
    )


def test_window_rect_default_shrinks_to_small_screen() -> None:
    small = QRect(0, 0, 1093, 545)
    rect = resolve_window_rect(None, [small])
    assert rect.width() == 1040  # 1093 的 96% 是 1049, 大於預設, 取預設
    assert rect.height() == tokens.SIZE["window_min_h"]  # 545 的 96% 是 523, 低於最小高, 取最小高
    tiny = resolve_window_rect(None, [QRect(0, 0, 1000, 700)])
    assert tiny.width() == 960 and tiny.height() == 660
    assert resolve_window_rect(None, [SCREEN]).size().toTuple() == (1040, 660)


def test_window_rect_second_screen_position_is_valid() -> None:
    second = QRect(1920, 0, 1920, 1040)
    saved = {"x": 2000, "y": 20, "width": 1000, "height": 600}
    assert resolve_window_rect(saved, [SCREEN, second]).x() == 2000
    assert resolve_window_rect(saved, [SCREEN]).x() != 2000


# --- 左欄對照表區 ---


def test_classify_ref_four_states(tmp_path: Path) -> None:
    ref = tmp_path / "ref_x.xlsx"
    ref.write_bytes(b"")
    now = datetime(2026, 12, 12)
    ok = classify_ref(str(ref), now - timedelta(days=3), now)
    assert (ok.state, ok.text) == (RefState.OK, "產生於 2026-12-09")
    stale = classify_ref(str(ref), now - timedelta(days=REF_STALE_AFTER_DAYS + 1), now)
    assert stale.state == RefState.STALE
    assert stale.text == f"已 {REF_STALE_AFTER_DAYS + 1} 天未更新"
    assert stale.tooltip and "使用說明" in stale.tooltip
    edge = classify_ref(str(ref), now - timedelta(days=REF_STALE_AFTER_DAYS), now)
    assert edge.state == RefState.OK, "剛好 365 天還不算過期"
    undated = classify_ref(str(ref), None, now)
    assert (undated.state, undated.text) == (RefState.UNDATED, "沒有產生日期")
    for missing_path in ("", str(tmp_path / "nope.xlsx")):
        missing = classify_ref(missing_path, now, now)
        assert (missing.state, missing.text) == (RefState.MISSING, "找不到對照表")


def test_ref_card_shows_state_and_manual_suffix(app: QApplication, tmp_path: Path) -> None:
    ref = tmp_path / "ref_x.xlsx"
    ref.write_bytes(b"")
    card = RefTableCard()
    status = card.set_ref(str(ref), datetime.now() - timedelta(days=800), manual=True)
    assert status.state == RefState.STALE
    assert card.name_label.text() == "ref_x.xlsx"
    assert not card.manual_label.isHidden()
    assert not card.date_label.isHidden()
    assert card.dot.color() == tokens.RAIL_DOT_WARN.upper()
    card.set_ref("", None, manual=False)
    assert card.name_label.isHidden() and card.manual_label.isHidden()
    assert card.dot.color() == tokens.RAIL_DOT_ERROR.upper()


# --- 橫幅 ---


def fake_info(
    problem: str | None = None, behind: int = 0, errors: list[str] | None = None
) -> StartupInfo:
    version = AppVersion("abc1234", "main", behind, (), "4.5.0")
    statuses = [
        ToolStatus(name, Path(name), None, "1", problem if name == "vsearch" else None)
        for name in ("cutadapt", "vsearch", "blastn")
    ]
    return StartupInfo(version, statuses, errors or [])


def test_banner_specs_follow_startup_result() -> None:
    assert build_banner_specs(fake_info()) == []
    outdated = build_banner_specs(fake_info(behind=2))
    assert [(s.key, s.kind) for s in outdated] == [("outdated", "warning")]
    failed = build_banner_specs(fake_info("not found", errors=["dl failed"]))
    assert [(s.key, s.kind) for s in failed] == [("tools", "error")]
    assert failed[0].title == "工具檢查失敗: vsearch"
    assert "dl failed" in failed[0].detail, "下載失敗原因要附在工具失敗的詳細內容"
    download = build_banner_specs(fake_info(errors=["dl failed"]))
    assert [(s.key, s.kind) for s in download] == [("download", "warning")]


# --- 主視窗 ---


@pytest.fixture
def patched_ref(tmp_path: Path) -> Iterator[Path]:
    ref = tmp_path / "ref_20261212.xlsx"
    ref.write_bytes(b"")
    with (
        mock.patch.object(main_window, "find_latest_ref_file", lambda: str(ref)),
        mock.patch.object(main_window, "read_reference_date", lambda _p: datetime.now()),
    ):
        yield ref


def close_all() -> None:
    for window in list(MainWindow._alive):
        window._rebuilding = True  # 測試收尾: 不跳確認框
        window.close()
    QCoreApplication.processEvents()


def test_language_switch_rebuilds_window_in_english(
    app: QApplication, state_file: Path, patched_ref: Path
) -> None:
    window = MainWindow(fake_info())
    window.show()
    assert window.rail.guide_button.text() == "使用說明"
    assert window.rail.ref_card.supplement_button.text() == "補充表"
    window._on_language_selected("en")
    try:
        assert len(MainWindow._alive) == 1
        new = MainWindow._alive[0]
        assert new is not window
        assert new.rail.guide_button.text() == "Guide"
        assert new.rail.ref_card.supplement_button.text() == "Supplement"
        assert new.rail.report_button.text() == "Report a problem"
        assert new.rail.items["ngs"]._subtitle == "eDNA · paired-end FASTQ"
        assert new.rail.language_switch.current() == "en"
        assert ui_state.load_language() == "en"
    finally:
        close_all()


def test_mode_and_window_are_saved_and_restored(
    app: QApplication, state_file: Path, patched_ref: Path
) -> None:
    window = MainWindow(fake_info())
    window.show()
    window.select_mode("sanger")
    window.close()
    assert ui_state.load_mode() == "sanger"
    assert ui_state.load_window() is not None
    again = MainWindow(fake_info())
    try:
        assert again.current_mode == "sanger"
        assert again.stack.currentWidget() is again.pages["sanger"]
    finally:
        close_all()


def test_running_page_updates_title_rail_and_language_switch(
    app: QApplication, state_file: Path, patched_ref: Path
) -> None:
    window = MainWindow(fake_info())
    try:
        page = window.pages["ngs"]
        other = window.pages["sanger"]
        seen: list[str | None] = []
        with (
            mock.patch.object(other, "on_other_mode_running", side_effect=seen.append),
            mock.patch.object(page, "is_running", return_value=True),
        ):
            page.running_changed.emit(True)
            page.progress_changed.emit(0.42)
            assert window.windowTitle().startswith("42% · NGS - Trim2Sort")
            assert seen == ["NGS"]
            assert not window.rail.language_switch.isEnabled()
            assert window.rail.language_switch.toolTip() == "分析進行中不能切換語言"
            assert window.rail.items["ngs"].running
        with (
            mock.patch.object(other, "on_other_mode_running", side_effect=seen.append),
            mock.patch.object(page, "is_running", return_value=False),
        ):
            page.running_changed.emit(False)
            assert window.windowTitle() == main_window.get_window_title("Trim2Sort")
            assert seen == ["NGS", None]
            assert window.rail.language_switch.isEnabled()
    finally:
        close_all()


# --- 錯誤框附版本標示 ---


def test_error_box_appends_version_label(
    app: QApplication, state_file: Path, patched_ref: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    shown: list[tuple[str, str]] = []
    monkeypatch.setattr(
        QMessageBox, "critical", staticmethod(lambda _p, title, text: shown.append((title, text)))
    )
    monkeypatch.setattr(main_window, "append_version", lambda message: f"{message}\nversion: X")
    window = MainWindow(fake_info())
    try:
        window._error_box("標題", "內容")
    finally:
        close_all()
    assert shown == [("標題", "內容\nversion: X")]


# 直接呼叫 QMessageBox.critical / warning 的位置 → 例外理由。其餘位置的訊息參數都必須是 append_version(...)
DIRECT_BOX_EXEMPT: dict[tuple[str, str], str] = {}


def _direct_box_calls(source: str) -> list[tuple[int, str]]:
    """找出 QMessageBox.critical / warning 呼叫中, 訊息參數不是 append_version(...) 的 (行號, 所在函式)"""
    found: list[tuple[int, str]] = []

    def visit(node: ast.AST, scope: str) -> None:
        if isinstance(node, ast.FunctionDef | ast.AsyncFunctionDef):
            scope = node.name
        if (
            isinstance(node, ast.Call)
            and isinstance(node.func, ast.Attribute)
            and node.func.attr in {"critical", "warning"}
            and isinstance(node.func.value, ast.Name)
            and node.func.value.id == "QMessageBox"
        ):
            message = node.args[2] if len(node.args) > 2 else None
            wrapped = (
                isinstance(message, ast.Call)
                and isinstance(message.func, ast.Name)
                and message.func.id == "append_version"
            )
            if not wrapped:
                found.append((node.lineno, scope))
        for child in ast.iter_child_nodes(node):
            visit(child, scope)

    visit(ast.parse(source), "<module>")
    return found


def test_error_boxes_go_through_version_label() -> None:
    """錯誤 / 警告對話框的訊息都要附版本標示, 使用者截圖回報時才帶得出版本"""
    root = get_project_root()
    files = [root / "src" / "main.py", *sorted((root / "src" / "ui").glob("*.py"))]
    assert len(files) > 10, "掃不到原始碼: 稽核會變成永遠通過"
    offenders = []
    for path in files:
        relative = path.relative_to(root).as_posix()
        for line, scope in _direct_box_calls(path.read_text(encoding="utf-8")):
            if (relative, scope) not in DIRECT_BOX_EXEMPT:
                offenders.append(f"{relative}:{line} ({scope})")
    assert offenders == [], f"錯誤框沒有附版本標示: {offenders}"
    for (relative, scope), reason in DIRECT_BOX_EXEMPT.items():
        assert reason
        calls = _direct_box_calls((root / relative).read_text(encoding="utf-8"))
        assert any(s == scope for _line, s in calls), f"豁免清單的死條目: {relative} {scope}"


def test_direct_box_detector_finds_probes() -> None:
    """偵測器自身的正反例"""
    bad = "def f():\n    QMessageBox.critical(None, 't', 'm')"
    assert _direct_box_calls(bad) == [(2, "f")]
    assert _direct_box_calls("def f():\n    QMessageBox.warning(self, 't', x)") == [(2, "f")]
    good = "def f():\n    QMessageBox.critical(None, 't', append_version(m))"
    assert _direct_box_calls(good) == []
    assert _direct_box_calls("def f():\n    QMessageBox.information(None, 't', 'm')") == []


def test_log_panel_wraps_long_lines(app: QApplication) -> None:
    _logger, _handler, panel = make_panel()
    assert panel.edit.lineWrapMode() == QPlainTextEdit.LineWrapMode.WidgetWidth


def test_missing_ref_is_two_short_lines_not_one_long_sentence(app: QApplication) -> None:
    """窄欄裡一整句會斷在「中文名」中間: 拆成狀態行與說明行"""
    status = classify_ref("", None)
    assert (status.text, status.second_line) == ("找不到對照表", "結果不會有中文名")
    card = RefTableCard()
    card.set_ref("", None, manual=False)
    assert card.status_label.text() == "找不到對照表"
    assert card.date_label.text() == "結果不會有中文名" and not card.date_label.isHidden()
