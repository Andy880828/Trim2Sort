"""新介面外殼 (src/ui) 的測試: 深色 tokens、側邊欄、工作區骨架、蝦虎陪伴區、選單、背景工作、log handler、ui_state

不需要人操作: 用 offscreen 平台建立 QApplication (沒有系統字型, 版面數值照樣有效)。
外殼的頁面用 placeholder_page.PlaceholderPage (測試替身), 所以這裡測的是外殼與頁面之間的介面, 不是分析流程。
"""

import ast
from collections.abc import Callable, Iterator
from datetime import datetime, timedelta
import json
import logging
import os
from pathlib import Path
import re
import threading
import time
from unittest import mock

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from placeholder_page import PlaceholderPage
from PySide6.QtCore import QCoreApplication, QPoint, QRect, Qt, QVariantAnimation
from PySide6.QtGui import QCloseEvent, QColor
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QMessageBox, QPlainTextEdit, QWidget

from src.ui import fish_lines, main_window, paint, theme, tokens
from src.ui.fish_lines import Mood
from src.ui.log_panel import MAX_LINES, LogPanel, QtLogHandler, color_for_level
from src.ui.main_window import (
    MainWindow,
    StartupInfo,
    build_banner_specs,
    count_supplement_rows,
    resolve_window_rect,
)
from src.ui.page_base import (
    TAB_ANALYSIS,
    TAB_RESULTS,
    AnalysisPageBase,
    RefState,
    Shell,
    classify_ref,
)
from src.ui.paint import BitmapFishArt
from src.ui.theme import apply_theme
from src.ui.widgets import IconButton
from src.ui.worker import TaskRunner
from src.utils import i18n, ui_state
from src.utils.background import TaskCancelled
from src.utils.excel_utils import REF_STALE_AFTER_DAYS
from src.utils.path_utils import get_app_root
from src.utils.tools import AppVersion, ToolStatus, read_project_version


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


# --- 深色 tokens ---


def luminance(color: str) -> float:
    def channel(value: int) -> float:
        c = value / 255
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    q = QColor(color)
    return 0.2126 * channel(q.red()) + 0.7152 * channel(q.green()) + 0.0722 * channel(q.blue())


def contrast(a: str, b: str) -> float:
    la, lb = sorted((luminance(a), luminance(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


SURFACES = (tokens.SIDEBAR, tokens.BG, tokens.PANEL, tokens.RAISED)  # 四階表面
# token 名稱 → 在 (SIDEBAR, BG, PANEL, RAISED) 上的對比 (記錄值)
RECORDED_CONTRAST: dict[str, tuple[float, float, float, float]] = {
    "INK": (15.4, 14.8, 14.0, 12.5),
    "TEXT_MUTED": (9.0, 8.6, 8.2, 7.3),
    "TEXT_FAINT": (6.1, 5.8, 5.5, 4.9),
    "TEXT_DISABLED": (3.0, 2.9, 2.7, 2.4),
    "BRAND_YELLOW": (13.3, 12.7, 12.1, 10.7),
    "SUCCESS": (10.0, 9.6, 9.1, 8.1),
    "WARNING": (9.3, 8.9, 8.5, 7.5),
    "ERROR": (8.2, 7.9, 7.5, 6.6),
}
# (前景, 背景, 記錄的對比)
RECORDED_PAIRS = [
    (tokens.ON_YELLOW, tokens.BRAND_YELLOW, 12.7),
    (tokens.WARNING, tokens.WARNING_BG, 7.7),
    (tokens.ERROR, tokens.ERROR_BG, 7.0),
    (tokens.BUBBLE_TEXT, tokens.BUBBLE, 11.6),
    (tokens.DONE_TRACK, tokens.PANEL, 3.6),
    (tokens.INPUT_EDGE, tokens.PANEL, 3.6),
]


@pytest.mark.parametrize("name", sorted(RECORDED_CONTRAST))
def test_dark_token_contrast_matches_spec_on_all_surfaces(name: str) -> None:
    color = getattr(tokens, name)
    for surface, expected in zip(SURFACES, RECORDED_CONTRAST[name], strict=True):
        ratio = contrast(color, surface)
        assert abs(ratio - expected) < 0.15, (
            f"{name} on {surface}: 記錄 {expected}, 實測 {ratio:.2f}"
        )


@pytest.mark.parametrize(("fg", "bg", "expected"), RECORDED_PAIRS)
def test_dark_token_pairs_match_spec(fg: str, bg: str, expected: float) -> None:
    assert abs(contrast(fg, bg) - expected) < 0.15


def test_text_tokens_meet_wcag_everywhere_except_disabled() -> None:
    for name in ("INK", "TEXT_MUTED", "TEXT_FAINT", "SUCCESS", "WARNING", "ERROR"):
        for surface in SURFACES:
            assert contrast(getattr(tokens, name), surface) >= 4.5, (name, surface)
    assert contrast(tokens.ON_YELLOW, tokens.BRAND_YELLOW) >= 4.5
    assert contrast(tokens.INPUT_EDGE, tokens.PANEL) >= 3.0, "欄位 hover 框是非文字元素，要 3:1"


def test_surfaces_get_lighter_going_up() -> None:
    lums = [luminance(c) for c in SURFACES]
    assert lums == sorted(lums) and len(set(lums)) == 4


def test_no_light_theme_tokens_remain() -> None:
    """舊的淺色與 RAIL_* token 已移除: 全程式只有一套深色"""
    leftovers = [
        name
        for name in vars(tokens)
        if name.startswith(("RAIL_", "FISH_", "STEP_", "SEG_", "BORDER_", "SURFACE"))
        or name in {"SELECTION_BG", "CARD_BG", "YELLOW_EDGE", "FOCUS"}
    ]
    assert leftovers == []


def test_font_weights_are_only_regular_and_bold() -> None:
    assert {style.weight for style in tokens.TYPE.values()} <= {400, 700}
    assert min(style.px for style in tokens.TYPE.values()) >= 11
    with pytest.raises(ValueError):
        theme.font_px(13, 600)


HEX_COLOR = re.compile(r"#[0-9A-Fa-f]{6}\b")


def test_ui_sources_have_no_hex_color_literals_outside_tokens() -> None:
    """顏色只能出自 tokens.py"""
    files = sorted((get_app_root() / "src" / "ui").glob("*.py"))
    assert len(files) > 10, "掃不到原始碼：稽核會變成永遠通過"
    offenders = [
        f"{path.name}: {match}"
        for path in files
        if path.name != "tokens.py"
        for match in HEX_COLOR.findall(path.read_text(encoding="utf-8"))
    ]
    assert offenders == []
    assert HEX_COLOR.findall('x = "#112233"'), "偵測規則自身：要抓得到色碼"


def test_qss_is_dark_and_covers_common_widgets(app: QApplication) -> None:
    qss = theme.build_qss()
    for selector in (
        "QToolTip",
        "QScrollBar",
        "QComboBox QAbstractItemView",
        "QTableView",
        "QTextBrowser",
        "QPlainTextEdit",
        "QDialog",
        "QMessageBox",
    ):
        assert selector in qss, selector
    backgrounds = re.findall(r"background(?:-color)?:\s*(#[0-9A-Fa-f]{6})", qss)
    assert len(backgrounds) > 10, "沒有掃到底色：這個測試沒有在量"
    yellows = {tokens.BRAND_YELLOW, tokens.YELLOW_HOVER, tokens.YELLOW_PRESS}
    light = [c for c in backgrounds if luminance(c) > 0.1 and c not in yellows]
    assert set(light) <= {tokens.TEXT_FAINT}, f"QSS 裡有淺色底: {light}"  # 捲軸把手 hover
    assert QApplication.palette().window().color().name().upper() == tokens.BG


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
    assert TaskRunner.any_running(), "已要求取消但工作還沒結束，any_running 仍要是 True"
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
    assert color_for_level(logging.INFO) == tokens.TEXT_MUTED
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
    blocker.write_text("我是檔案，不是資料夾", encoding="utf-8")
    monkeypatch.setattr(ui_state, "STATE_FILE", blocker / "ui_state.json")

    with caplog.at_level("WARNING"):
        ui_state.save_state(SECTION, {"database_selector": "db"})

    assert "無法儲存介面紀錄" in caplog.text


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


# --- 對照表狀態 ---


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
    assert failed[0].title == "工具檢查失敗：vsearch"
    assert failed[0].message, "橫幅標題後面要有一句白話說明"
    assert "dl failed" in failed[0].detail, "下載失敗原因要附在工具失敗的詳細內容"
    download = build_banner_specs(fake_info(errors=["dl failed"]))
    assert [(s.key, s.kind) for s in download] == [("download", "warning")]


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
    root = get_app_root()
    files = [root / "src" / "main.py", *sorted((root / "src" / "ui").glob("*.py"))]
    assert len(files) > 10, "掃不到原始碼：稽核會變成永遠通過"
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


# --- 主視窗: 共用設定 ---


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


@pytest.fixture
def window(app: QApplication, state_file: Path, patched_ref: Path) -> Iterator[MainWindow]:
    win = MainWindow(fake_info())
    win.setGeometry(20, 20, 1040, 660)
    win.show()
    QCoreApplication.processEvents()
    yield win
    close_all()


def ngs(win: MainWindow) -> PlaceholderPage:
    page = win.pages["ngs"]
    assert isinstance(page, PlaceholderPage)
    return page


def resize_and_settle(win: MainWindow, width: int, height: int) -> None:
    win.resize(width, height)
    for _ in range(3):
        QCoreApplication.processEvents()


# --- 介面: Shell 與頁面 ---

PAGE_API = (
    "mode_title",
    "tabs",
    "current_tab",
    "set_current_tab",
    "header_fact",
    "content_width",
    "bottom_bar",
    "say",
    "set_compact",
    "show_toast",
    "is_running",
    "request_stop",
    "on_other_mode_running",
    "on_ref_changed",
)
PAGE_SIGNALS = (
    "running_changed",
    "progress_changed",
    "finished",
    "tabs_changed",
    "header_changed",
    "say_changed",
)
SHELL_API = (
    "show_log",
    "copy_diagnostics",
    "current_ref_path",
    "ref_status",
    "change_ref",
    "use_ref",
    "open_supplement",
    "supplement_count",
    "tool_statuses",
    "open_guide",
    "is_compact",
)


def test_page_and_shell_interface_is_complete() -> None:
    for name in PAGE_API:
        assert callable(getattr(AnalysisPageBase, name)), name
    for name in PAGE_SIGNALS:
        assert hasattr(AnalysisPageBase, name), name
    shell_members = {n for n in vars(Shell) if not n.startswith("_")}
    assert shell_members == set(SHELL_API), "Shell 的成員與文件列的不同：改了介面要一起改這裡"
    for name in SHELL_API:
        assert callable(getattr(MainWindow, name)), name


def test_base_methods_are_abstract() -> None:
    page = AnalysisPageBase.__new__(AnalysisPageBase)
    for name in PAGE_API:
        method = getattr(page, name)
        args = (0,) if name in {"set_compact", "show_toast", "set_current_tab"} else ()
        if name == "on_other_mode_running":
            args = (None,)
        with pytest.raises(NotImplementedError):
            method(*args)


# --- 側邊欄 ---


def test_nav_items_follow_page_tabs(window: MainWindow) -> None:
    page = ngs(window)
    rail = window.rail
    assert rail.tab_keys == [TAB_ANALYSIS, TAB_RESULTS]
    assert [rail.item(k).text() for k in rail.tab_keys] == ["分析", "結果"]
    assert not rail.item(TAB_RESULTS).isEnabled(), "沒有結果時停用"
    assert rail.item(TAB_RESULTS).count is None
    assert rail.item(TAB_ANALYSIS).selected and not rail.item(TAB_RESULTS).selected
    page.set_result_count(10)
    assert rail.item(TAB_RESULTS).isEnabled() and rail.item(TAB_RESULTS).count == 10
    page.set_current_tab(TAB_RESULTS)
    assert rail.item(TAB_RESULTS).selected and not rail.item(TAB_ANALYSIS).selected
    assert window.header.crumb == ("NGS", "結果")
    assert not rail.item(TAB_ANALYSIS).running


def test_running_shows_yellow_dot_and_disables_results_and_switch(window: MainWindow) -> None:
    page = ngs(window)
    page.set_result_count(10)
    rail = window.rail
    assert rail.switch_item.isEnabled()
    page.set_running(True)
    assert rail.item(TAB_ANALYSIS).running
    assert not rail.item(TAB_RESULTS).isEnabled(), "執行中結果停用"
    assert not rail.switch_item.isEnabled(), "執行中切換入口停用"
    image = rail.item(TAB_ANALYSIS).grab().toImage()
    dot = image.pixelColor(image.width() - 16 - 1, image.height() // 2)
    assert dot.name().upper() == tokens.BRAND_YELLOW
    page.set_running(False)
    assert not rail.item(TAB_ANALYSIS).running and rail.switch_item.isEnabled()


def test_clicking_a_nav_item_switches_the_page_tab(window: MainWindow) -> None:
    page = ngs(window)
    page.set_result_count(3)
    QTest.mouseClick(window.rail.item(TAB_RESULTS), Qt.MouseButton.LeftButton)
    assert page.current_tab() == TAB_RESULTS
    QTest.mouseClick(window.rail.item(TAB_ANALYSIS), Qt.MouseButton.LeftButton)
    assert page.current_tab() == TAB_ANALYSIS


def test_disabled_nav_item_ignores_clicks(window: MainWindow) -> None:
    QTest.mouseClick(window.rail.item(TAB_RESULTS), Qt.MouseButton.LeftButton)
    assert ngs(window).current_tab() == TAB_ANALYSIS


def test_mode_switch_entry_and_shortcuts(window: MainWindow) -> None:
    rail = window.rail
    assert window.current_mode == "ngs", "啟動進 NGS"
    assert rail.title_label.text() == "NGS 分析"
    assert rail.switch_item.text() == "切換到 Sanger"
    QTest.mouseClick(rail.switch_item, Qt.MouseButton.LeftButton)
    assert window.current_mode == "sanger"
    assert window.stack.currentWidget() is window.scrolls["sanger"]
    assert rail.title_label.text() == "Sanger 分析"
    assert rail.switch_item.text() == "切換到 NGS"
    assert window.header.crumb[0] == "Sanger"
    assert {s.key().toString() for s in window._shortcuts} == {
        "Ctrl+1",
        "Ctrl+2",
        "Ctrl+3",
        "Ctrl+L",
        "F1",
    }
    window.select_mode("ngs")
    assert window.current_mode == "ngs"


def test_database_is_a_primary_entry_next_to_ngs_and_sanger_stays_secondary(
    window: MainWindow,
) -> None:
    """資料庫與 NGS 同層 (側邊欄項目); Sanger 仍只有「切換到 …」; 三個頁面互相到得了"""
    rail = window.rail
    assert rail.entry_keys == ["database"], "NGS 頁: 另一個主要入口是資料庫"
    assert rail.entry("database").text() == "資料庫"
    QTest.mouseClick(rail.entry("database"), Qt.MouseButton.LeftButton)
    assert window.current_mode == "database"
    assert rail.title_label.text() == "資料庫"
    assert rail.entry_keys == ["ngs"], "資料庫頁: 主要入口是 NGS"
    assert rail.switch_item.text() == "切換到 Sanger"
    assert window.header.crumb[0] == "BLAST 資料庫"
    QTest.mouseClick(rail.entry("ngs"), Qt.MouseButton.LeftButton)
    assert window.current_mode == "ngs"
    window.select_mode("sanger")
    assert rail.entry_keys == ["database"], "Sanger 頁: 回 NGS 走「切換到 NGS」, 資料庫走主要入口"
    assert rail.switch_item.text() == "切換到 NGS"


def test_primary_entries_are_disabled_while_running(window: MainWindow) -> None:
    ngs(window).set_running(True)
    assert not window.rail.entry("database").isEnabled()
    window.select_mode("database")
    assert window.current_mode == "ngs"


def test_mode_cannot_change_while_running(window: MainWindow) -> None:
    ngs(window).set_running(True)
    window.select_mode("sanger")
    assert window.current_mode == "ngs"
    QTest.mouseClick(window.rail.switch_item, Qt.MouseButton.LeftButton)
    assert window.current_mode == "ngs"


def test_startup_always_opens_ngs_even_if_state_says_sanger(
    app: QApplication, state_file: Path, patched_ref: Path
) -> None:
    state_file.write_text(json.dumps({"mode": "sanger"}), encoding="utf-8")
    win = MainWindow(fake_info())
    try:
        assert win.current_mode == "ngs"
        assert win.stack.currentWidget() is win.scrolls["ngs"]
    finally:
        close_all()
    assert not hasattr(ui_state, "load_mode"), "沒有使用者的 mode 記錄函式已移除"


# --- 蝦虎陪伴區 ---


def test_companion_shows_page_say_and_follows_say_changed(window: MainWindow) -> None:
    page = ngs(window)
    zone = window.rail.companion
    assert zone.say == page.say()
    assert window.rail.mood == Mood.IDLE
    work = fish_lines.pick_running("ngs", "H", 20.0, 0.0, 0.0)
    page.set_say(work)
    assert zone.say is not None and zone.say.mood == Mood.WORK
    assert zone.say.text == work.text
    # 換到另一頁時顯示那一頁的句子
    sanger = window.pages["sanger"]
    assert isinstance(sanger, PlaceholderPage)
    sanger.set_say(fish_lines.pick_flow_error())
    window.select_mode("sanger")
    assert zone.say is not None and zone.say.mood == Mood.FAIL
    ngs(window).set_say(fish_lines.pick_cancelled())  # 不是目前頁: 不影響側邊欄
    assert zone.say.mood == Mood.FAIL


def test_companion_crossfades_when_say_changes(app: QApplication) -> None:
    zone = window_free_zone()
    zone.set_say(fish_lines.pick_form("ngs", ()), animate=False)
    assert not zone.fading
    zone.set_say(fish_lines.pick_flow_error())
    if theme.animations_enabled():
        assert zone.fading
    zone.set_say(fish_lines.pick_flow_error(), animate=False)  # 相同內容: 不重新動畫
    assert zone.say is not None and zone.say.mood == Mood.FAIL


def test_midway_interruption_resumes_the_fade_from_the_visible_opacity(app: QApplication) -> None:
    """泡泡淡化到一半又換句: 舊句從目前看得到的不透明度接著淡出, 不跳回全不透明"""
    if not theme.animations_enabled():
        pytest.skip("系統關閉動畫")
    zone = window_free_zone()
    zone.set_say(fish_lines.pick_form("ngs", ()), animate=False)
    zone.set_say(fish_lines.pick_flow_error(rng=_pick(0)))
    zone._anim.setCurrentTime(zone._anim.duration() // 2)
    seen = zone._t
    assert 0.2 < seen < 0.9
    zone.set_say(fish_lines.pick_flow_error(rng=_pick(2)))
    assert abs(zone._t - (1.0 - seen)) < 0.15, "新的淡化要從舊句目前的不透明度起算"


class _pick:
    """固定亂數: randrange 一律回傳 index"""

    def __init__(self, index: int) -> None:
        self.index = index

    def random(self) -> float:
        return 0.5

    def randrange(self, stop: int, /) -> int:
        return min(self.index, stop - 1)


def test_clicking_the_goby_shows_the_surprised_face_then_returns(
    app: QApplication, monkeypatch: pytest.MonkeyPatch
) -> None:
    """點蝦虎: 換成張嘴回望 (cancelling) 一小段時間再回到原本的神情; 泡泡不動; 反應中再點不重複觸發"""
    zone = window_free_zone()
    zone.set_say(fish_lines.pick_form("ngs", ()), animate=False)
    base_mood = zone.say.mood  # type: ignore[union-attr]
    assert base_mood is not Mood.CANCELLING
    bubble_before = zone.placement(zone.say).bubble  # type: ignore[arg-type]
    monkeypatch.setattr(theme, "motion_ms", lambda _key: 0)  # 不淡化: 神情立刻換
    starts: list[int] = []
    original = zone._react_hold.start
    monkeypatch.setattr(zone._react_hold, "start", lambda ms: (starts.append(ms), original(ms))[1])
    clicks: list[int] = []
    zone.clicked.connect(lambda: clicks.append(1))
    zone.click()
    zone.click()  # 反應進行中再點: 通知外殼 (由頁面決定換句), 但表情與小動作不重來、不排隊
    assert clicks == [1, 1] and starts == [tokens.GOBY_REACT_HOLD_MS]
    assert zone.reacting
    layers = dict(zone._fish_layers())
    assert layers[Mood.CANCELLING] == 1.0 and layers.get(base_mood, 0.0) == 0.0
    assert zone.placement(zone.say).bubble == bubble_before  # type: ignore[arg-type]
    zone._react_hold.timeout.emit()
    assert not zone.reacting
    assert zone._fish_layers() == [(base_mood, 1.0)]


def test_clicking_the_goby_makes_no_movement_when_animations_are_off(
    app: QApplication, monkeypatch: pytest.MonkeyPatch
) -> None:
    zone = window_free_zone()
    zone.set_say(fish_lines.pick_form("ngs", ()), animate=False)
    monkeypatch.setattr(theme, "motion_ms", lambda _key: 0)
    zone.click()
    assert zone.reacting and zone._bounce == 0.0
    assert zone._bounce_anim.state() == QVariantAnimation.State.Stopped
    QTest.qWait(30)
    assert zone._bounce == 0.0


def test_clicking_the_goby_lifts_it_four_pixels_and_back(app: QApplication) -> None:
    if not theme.animations_enabled():
        pytest.skip("系統關閉動畫")
    zone = window_free_zone()
    zone.set_say(fish_lines.pick_form("ngs", ()), animate=False)
    zone.click()
    bounce = zone._bounce_anim
    assert bounce.duration() == tokens.MOTION_MS["goby_bounce"] == 180
    peak = 0.0
    for ms in range(0, 181):  # OutCubic: 峰值在前段, 取整段的最高點
        bounce.setCurrentTime(ms)
        peak = max(peak, zone._bounce)
    assert abs(peak - 1.0) < 0.02 and tokens.GOBY_BOUNCE_PX == 4  # 最高時往上 4px
    bounce.setCurrentTime(180)
    assert abs(zone._bounce) < 1e-6  # 回到原位
    zone._react_hold.timeout.emit()


def test_clicking_on_the_fish_emits_clicked_but_empty_space_does_not(app: QApplication) -> None:
    zone = window_free_zone()
    zone.set_say(fish_lines.pick_form("ngs", ()), animate=False)
    zone.show()
    clicks: list[int] = []
    zone.clicked.connect(lambda: clicks.append(1))
    fish = zone.placement(zone.say).fish  # type: ignore[arg-type]
    QTest.mouseClick(zone, Qt.MouseButton.LeftButton, pos=fish.center().toPoint())
    assert clicks == [1]
    QTest.mouseClick(zone, Qt.MouseButton.LeftButton, pos=QPoint(2, 2))
    assert clicks == [1]
    zone._react_hold.timeout.emit()
    zone.close()


def window_free_zone():
    from src.ui.rail import CompanionZone

    zone = CompanionZone()
    zone.resize(tokens.SIZE["sidebar_w"], 300)
    return zone


def test_bitmap_art_loads_all_seven_moods_with_one_scale(app: QApplication) -> None:
    art = paint.fish_art()
    assert isinstance(art, BitmapFishArt), "預設美術是點陣圖"
    ref = art.measure(Mood.IDLE)
    width = 150.0
    scale = width / (ref.right - ref.left)
    assert len(paint.FISH_MOODS) == 7
    for mood in paint.FISH_MOODS:
        measure = art.measure(mood)
        rect = art.bounds(width, mood)
        # 同一縮放比: 圖的顯示寬 = 原圖寬 * s (與神情無關)
        assert abs(rect.width() - measure.image.width() * scale) < 1e-6, mood
        assert abs(rect.height() - measure.image.height() * scale) < 1e-6, mood
    assert abs(art.aspect - (ref.base - ref.top) / (ref.right - ref.left)) < 1e-9


def test_bitmap_art_aligns_every_mood_on_the_stone(app: QApplication) -> None:
    """石頭水平中心與底邊在七種神情下完全相同 (神情切換時石頭不跳)"""
    art = paint.fish_art()
    assert isinstance(art, BitmapFishArt)
    width = 150.0
    ref = art.measure(Mood.IDLE)
    scale = width / (ref.right - ref.left)
    stones = {}
    for mood in paint.FISH_MOODS:
        measure = art.measure(mood)
        rect = art.bounds(width, mood)
        stones[mood] = (rect.x() + measure.stone_x * scale, rect.y() + measure.base * scale)
    first = stones[Mood.IDLE]
    for mood, (x, y) in stones.items():
        assert abs(x - first[0]) < 1e-6 and abs(y - first[1]) < 1e-6, f"{mood} 的石頭位置不同"
    assert abs(first[1] - width * art.aspect) < 1e-6, "石頭底邊貼框底"
    # idle 的不透明外框水平置中於框
    idle = art.bounds(width, Mood.IDLE)
    left = idle.x() + ref.left * scale
    right = idle.x() + ref.right * scale
    assert abs(left - 0) < 1e-6 and abs(right - width) < 1e-6


def test_companion_placement_centers_fish_and_bubble(window: MainWindow) -> None:
    zone = window.rail.companion
    zone.set_say(fish_lines.pick_form("ngs", ()), animate=False)
    say = zone.say
    assert say is not None
    place = zone.placement(say)
    art = paint.fish_art()
    assert isinstance(art, BitmapFishArt)
    ref = art.measure(Mood.IDLE)
    scale = zone.fish_width / (ref.right - ref.left)
    # idle 蝦虎整隻水平置中於側邊欄 (側邊欄寬 = 元件寬)
    center = place.fish.x() + (ref.left + ref.right) / 2 * scale
    assert abs(center - zone.width() / 2) < 1.0
    # 石頭底邊 = 元件底邊 - 12 (元件底邊就是頁尾上緣)
    base = place.fish.y() + ref.base * scale
    assert abs(base - (zone.height() - tokens.SIZE["goby_bottom"])) < 1.0
    # 泡泡水平置中、不超過最大寬、底邊在蝦虎圖頂上方 4
    assert abs(place.bubble.center().x() - zone.width() / 2) < 1.0
    assert place.bubble.width() <= tokens.SIZE["sidebar_w"] - 2 * tokens.SIZE["sidebar_pad"]
    assert abs(place.bubble.bottom() - (place.fish.top() - tokens.SIZE["bubble_gap"])) < 1e-6
    assert (
        tokens.SIZE["bubble_tail_min_pct"] / 100
        <= place.tail
        <= tokens.SIZE["bubble_tail_max_pct"] / 100
    )


def test_goby_gets_smaller_in_short_windows(window: MainWindow) -> None:
    assert window.rail.companion.fish_width == tokens.SIZE["goby_w"]
    resize_and_settle(window, 1000, 560)
    assert window.rail.companion.fish_width == tokens.SIZE["goby_w_small"]
    resize_and_settle(window, 1000, 700)
    assert window.rail.companion.fish_width == tokens.SIZE["goby_w"]


def test_companion_paints_something_at_the_bottom_of_the_sidebar(window: MainWindow) -> None:
    window.rail.companion.set_say(fish_lines.pick_form("ngs", ()), animate=False)
    image = window.rail.companion.grab().toImage()
    bottom = [
        image.pixelColor(x, y)
        for y in range(image.height() - 60, image.height() - 12)
        for x in range(0, image.width(), 3)
    ]
    assert any(c.name().upper() != tokens.SIDEBAR for c in bottom), "蝦虎沒畫出來"


# --- 工作區骨架 ---


def test_header_shows_page_fact_and_crumb(window: MainWindow) -> None:
    page = ngs(window)
    assert window.header.fact == ""
    page.set_fact("MiFish-U · Q20")
    assert window.header.fact == "MiFish-U · Q20"
    assert window.header.crumb == ("NGS", "分析")
    assert window.header.height() == tokens.SIZE["header_h"]


def test_content_column_does_not_move_when_the_scrollbar_appears(window: MainWindow) -> None:
    """展開清單或開 Log 讓捲軸出現時, 內容欄左右緣不動 (版面跳動會被讀成壞掉)"""
    resize_and_settle(window, 1040, 700)
    tall = window.content_column()
    scroll = window.scrolls["ngs"]
    assert scroll.viewport().width() == scroll.width()  # 此時沒有捲軸
    window.pages["ngs"].setMinimumHeight(3000)  # 內容比視窗高: 捲軸出現
    resize_and_settle(window, 1040, 700)
    assert scroll.viewport().width() < scroll.width(), "測試前提: 要出現捲軸"
    assert window.content_column() == tall
    x0 = tall[0]
    assert window.pages["ngs"].mapTo(window.work, QPoint(0, 0)).x() == x0
    window.pages["ngs"].setMinimumHeight(0)


def test_content_column_width_and_centering_rules(window: MainWindow) -> None:
    resize_and_settle(window, 1040, 660)
    x0, width = window.content_column()
    assert width == min(tokens.SIZE["col_form"], window.scrolls["ngs"].viewport().width() - 48)
    scroll = window.scrolls["ngs"]
    assert x0 == (scroll.viewport().width() - scroll.scrollbar_reserve() - width) // 2
    page = window.pages["ngs"]
    assert page.width() == width, "頁面寬 = 內容欄寬"
    assert page.mapTo(window.work, QPoint(0, 0)).x() == x0, "頁面左緣 = 內容欄左緣（置中）"
    ngs(window).set_result_count(1)
    ngs(window).set_current_tab(TAB_RESULTS)
    resize_and_settle(window, 1500, 700)
    x0, width = window.content_column()
    assert width == tokens.SIZE["col_wide"], "結果頁內容欄 960"
    resize_and_settle(window, 900, 600)
    x0, width = window.content_column()
    scroll = window.scrolls["ngs"]
    assert (
        width
        == scroll.viewport().width() - scroll.scrollbar_reserve() - 2 * tokens.SIZE["col_margin"]
    )
    page = window.pages["ngs"]
    assert page.width() == width, "頁面固定成內容欄寬"


def test_banners_header_and_bottom_bar_align_with_the_content_column(window: MainWindow) -> None:
    window.add_banner(main_window.BannerSpec("tools", "error", "標題", "細節", "一句說明"))
    window.add_banner(main_window.BannerSpec("outdated", "warning", "標題二", "", ""))
    resize_and_settle(window, 1040, 660)
    x0, width = window.content_column()
    for banner in window.banners:
        left = banner.mapTo(window.work, QPoint(0, 0)).x()
        assert left == x0 and banner.width() == width, "橫幅寬 = 內容欄寬"
        assert banner.minimumHeight() == tokens.SIZE["banner_h"]
    bar = window.pages["ngs"].bottom_bar()
    assert bar.mapTo(window.work, QPoint(0, 0)).x() == x0 and bar.width() == width
    assert window.header._x0 == x0 and window.header._width == width
    first, second = window.banners
    gap = second.mapTo(window.work, QPoint(0, 0)).y() - (
        first.mapTo(window.work, QPoint(0, 0)).y() + first.height()
    )
    assert gap == tokens.SIZE["banner_gap"]
    first.hide()
    window._on_banner_dismissed("tools")
    assert not window.banner_area.isHidden(), "還有一則時橫幅區不收"


def test_dismissed_banner_does_not_come_back(window: MainWindow) -> None:
    spec = main_window.BannerSpec("tools", "error", "t", "", "")
    window._dismissed.add("tools")
    window.add_banner(spec)
    assert window.banners == []


def test_bottom_bar_holds_page_bar_with_edge_and_progress_line(window: MainWindow) -> None:
    page = ngs(window)
    bar = window.bottom
    assert bar.height() == tokens.SIZE["bar_h"]
    assert bar.isAncestorOf(page.bottom_bar())
    assert bar.fraction is None
    page.progress_changed.emit(0.5)
    bar.set_progress(0.5, animate=False)
    assert bar.fraction == 0.5
    image = bar.grab().toImage()
    yellow = [
        x
        for x in range(image.width())
        if image.pixelColor(x, 0).name().upper() == tokens.BRAND_YELLOW
    ]
    assert abs(len(yellow) - image.width() * 0.5) <= 2, "進度線長度 = 寬 * 進度"
    assert image.pixelColor(image.width() - 1, 0).name().upper() == tokens.EDGE
    assert image.pixelColor(10, 2).name().upper() == tokens.BG, "進度線只有 2px"
    page.running_changed.emit(False)
    assert bar.fraction is None


def test_log_panel_toggle_and_height_rule(window: MainWindow) -> None:
    resize_and_settle(window, 1040, 660)
    assert not window.log_panel.is_open
    window.show_log(animate=False)
    assert window.log_panel.is_open and window.log_panel.height() == tokens.SIZE["log_h"]
    window.show_log(animate=False)
    assert not window.log_panel.is_open, "show_log 是開關"
    resize_and_settle(window, 900, 540)
    window.show_log(animate=False)
    assert window.log_panel.height() == tokens.SIZE["log_h_short"], "剩餘可視高不足時用 160"
    assert window.log_panel.parentWidget() is window.work
    layout = window.work.layout()
    assert layout is not None
    assert layout.indexOf(window.log_panel) + 1 == layout.indexOf(window.bottom), (
        "Log 在底部列正上方"
    )


def test_log_panel_aligns_to_the_wide_column(window: MainWindow) -> None:
    resize_and_settle(window, 1040, 660)
    window.show_log(animate=False)
    resize_and_settle(window, 1040, 661)
    margin = window.log_panel._layout.contentsMargins().left()
    expected = (window.work.width() - (window.work.width() - 48)) // 2
    assert margin == max(24, expected)


def test_compact_mode_follows_visible_content_height(window: MainWindow) -> None:
    seen: list[bool] = []
    page = ngs(window)
    with mock.patch.object(page, "set_compact", side_effect=seen.append):
        resize_and_settle(window, 1040, 660)
        assert not window.is_compact()
        resize_and_settle(window, 1093, 545)
        assert window.is_compact() and seen[-1] is True
        resize_and_settle(window, 1040, 660)
        window.show_log(animate=False)  # 開 Log 也會壓成緊湊
        QCoreApplication.processEvents()
        assert window.is_compact()
        window.show_log(animate=False)
        QCoreApplication.processEvents()
        assert not window.is_compact() and seen[-1] is False
    sanger = window.pages["sanger"]
    with mock.patch.object(sanger, "set_compact") as notified:
        resize_and_settle(window, 900, 540)
        notified.assert_called_with(True)  # 每一頁都會收到通知


def test_page_toast_is_shown_by_the_page(window: MainWindow) -> None:
    window.toast("文字")
    assert ngs(window).toasts == ["文字"]
    window.copy_diagnostics()
    assert ngs(window).toasts[-1] == "已複製診斷資訊"
    assert QApplication.clipboard().text()


# --- 頁尾與選單 ---


def test_footer_version_dot_and_icon_buttons(window: MainWindow) -> None:
    footer = window.rail.footer
    assert (
        footer.version_button.text() == f"v{read_project_version()}"
    )  # pyproject 的版本, 不是假的啟動資訊
    assert footer.height() == tokens.SIZE["footer_h"]
    assert (footer.help_button.width(), footer.help_button.height()) == (28, 28)
    assert footer.help_button.toolTip() == footer.help_button.accessibleName() == "使用說明"
    assert footer.language_button.toolTip() == footer.language_button.accessibleName() == "語言"
    assert (
        footer.language_button.geometry().right() + 1
        == footer.width() - tokens.SIZE["footer_right"]
    )
    image = footer.version_button.grab().toImage()
    dots = {image.pixelColor(x, image.height() // 2).name().upper() for x in range(image.width())}
    assert tokens.SUCCESS in dots


def test_footer_shows_version_before_the_startup_check_finishes(
    app: QApplication, state_file: Path, patched_ref: Path
) -> None:
    """啟動檢查還沒跑完 (startup 是 None) 時也要顯示版本號, 不可退回顯示程式名稱"""
    win = MainWindow(None)
    win.show()
    try:
        assert win._startup is None
        assert win.rail.footer.version_button.text() == f"v{read_project_version()}"
    finally:
        close_all()


def test_footer_says_version_unknown_when_pyproject_is_unreadable(
    app: QApplication, state_file: Path, patched_ref: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(main_window, "get_version_number", lambda: None)
    win = MainWindow(fake_info())
    win.show()
    try:
        assert win.rail.footer.version_button.text() == "版本號查不到"
    finally:
        close_all()


def test_footer_dot_turns_red_when_a_tool_fails(
    app: QApplication, state_file: Path, patched_ref: Path
) -> None:
    win = MainWindow(fake_info("not found"))
    win.show()
    try:
        image = win.rail.footer.version_button.grab().toImage()
        dots = {
            image.pixelColor(x, image.height() // 2).name().upper() for x in range(image.width())
        }
        assert tokens.ERROR in dots and tokens.SUCCESS not in dots
        menu = win.build_version_menu()
        notes = [e for e in menu.entries() if e.kind == "note"]
        assert notes[-1].dot == tokens.ERROR and "vsearch" in notes[-1].title
    finally:
        close_all()


def test_version_menu_entries_and_width(window: MainWindow) -> None:
    menu = window.build_version_menu()
    kinds = [(e.kind, e.key) for e in menu.entries()]
    assert kinds == [
        ("note", ""),
        ("note", ""),
        ("separator", ""),
        ("item", "changelog"),
        ("item", "report"),
        ("separator", ""),
        ("item", "log"),
    ]
    assert menu.entries()[1].dot == tokens.SUCCESS
    assert menu.entries()[-1].shortcut == "Ctrl+L"
    assert menu.body_size().width() >= tokens.SIZE["menu_version_w"]
    assert any("v4.5.0" in e.title for e in menu.entries() if e.kind == "note")


def test_version_menu_actions(window: MainWindow) -> None:
    with (
        mock.patch.object(window, "open_changelog") as changelog,
        mock.patch.object(window, "copy_diagnostics") as report,
    ):
        window._on_version_action("changelog")
        window._on_version_action("report")
    changelog.assert_called_once()
    report.assert_called_once()
    window._on_version_action("log")
    assert window.log_panel.is_open


def test_menus_open_upward_from_the_footer(window: MainWindow, no_motion: None) -> None:
    window._show_version_menu()
    menu = window._menus[0]
    assert menu.isVisible()
    anchor = window.rail.version_anchor
    top_of_anchor = anchor.mapToGlobal(QPoint(0, 0)).y()
    body_bottom = menu.mapToGlobal(QPoint(0, 0)).y() + menu.height() - 20  # 扣陰影留邊
    assert body_bottom <= top_of_anchor, "向上展開：選單在觸發鈕上方"
    menu.hide()
    window._show_language_menu()
    lang = window._menus[0]
    anchor = window.rail.language_anchor
    body_right = lang.mapToGlobal(QPoint(0, 0)).x() + lang.width() - 20
    assert abs(body_right - (anchor.mapToGlobal(QPoint(0, 0)).x() + anchor.width())) <= 1, (
        "右緣對齊地球鈕"
    )
    assert lang.body_size().width() == tokens.SIZE["menu_language_w"]
    lang.hide()


@pytest.fixture
def no_motion(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(theme, "animations_enabled", lambda: False)


def test_language_menu_lists_languages_with_current_checked(window: MainWindow) -> None:
    entries = window.build_language_menu().entries()
    assert [(e.key, e.title, e.checked) for e in entries] == [
        ("zh", "中文", True),
        ("en", "English", False),
    ]


def test_language_switch_rebuilds_window_in_english(
    app: QApplication, state_file: Path, patched_ref: Path
) -> None:
    win = MainWindow(fake_info())
    win.show()
    assert win.rail.title_label.text() == "NGS 分析"
    win._on_language_selected("en")
    try:
        assert len(MainWindow._alive) == 1
        new = MainWindow._alive[0]
        assert new is not win
        assert new.rail.title_label.text() == "NGS analysis"
        assert [new.rail.item(k).text() for k in new.rail.tab_keys] == ["Analysis", "Results"]
        assert new.rail.switch_item.text() == "Switch to Sanger"
        assert new.rail.footer.help_button.toolTip() == "Guide"
        assert new.rail.footer.language_button.toolTip() == "Language"
        assert new.header.crumb == ("NGS", "Analysis")
        assert new.rail.companion.say is not None
        assert new.rail.companion.say.text == "Start with the first field: pick a database."
        entries = new.build_version_menu().entries()
        assert [e.title for e in entries if e.kind == "item"] == [
            "Changelog",
            "Report an issue",
            "Show Log",
        ]
        assert [e.checked for e in new.build_language_menu().entries()] == [False, True]
        assert ui_state.load_language() == "en"
    finally:
        close_all()


def test_language_switch_is_refused_while_running(window: MainWindow) -> None:
    page = ngs(window)
    page.set_running(True)
    window._on_language_selected("en")
    assert i18n.get_language() == "zh"
    assert page.toasts[-1] == "分析進行中不能切換語言"
    assert MainWindow._alive == [window]


# --- tooltip 允許清單 (只有被省略的文字、被縮寫的內容與純圖示鈕) ---

ALLOWED_TOOLTIP_TYPES = (IconButton,)  # 純圖示鈕的名稱; 被省略的文字由頁面自己負責


def all_widgets(root: QWidget) -> list[QWidget]:
    return [root, *root.findChildren(QWidget)]


def test_only_icon_buttons_have_tooltips(window: MainWindow) -> None:
    window.add_banner(main_window.BannerSpec("tools", "error", "標題", "細節", "說明"))
    window.show_log(animate=False)
    with_tip = [w for w in all_widgets(window) if w.toolTip()]
    assert with_tip, "沒有任何 tooltip：這個測試沒有在量"
    for widget in with_tip:
        assert isinstance(widget, ALLOWED_TOOLTIP_TYPES), f"{type(widget).__name__} 不該有 tooltip"
        assert widget.toolTip() == widget.accessibleName()
    names = {w.toolTip() for w in with_tip}
    assert names == {"使用說明", "語言"}, "關閉橫幅等圖示鈕的名稱只給無障礙，不顯示"
    menu = window.build_version_menu()
    assert all(w.toolTip() == "" for w in all_widgets(menu))


# --- 執行中: 標題、提醒、確認框 ---


def test_running_page_updates_title_progress_and_alert(window: MainWindow) -> None:
    page = ngs(window)
    other = window.pages["sanger"]
    seen: list[str | None] = []
    with (
        mock.patch.object(other, "on_other_mode_running", side_effect=seen.append),
        mock.patch.object(QApplication, "alert") as alert,
    ):
        page.set_running(True)
        page.progress_changed.emit(0.42)
        assert window.windowTitle().startswith("42% · NGS 分析 - Trim2Sort")
        assert seen == ["NGS 分析"]
        assert window.bottom.fraction == 0.42
        page.finished.emit(True)
        alert.assert_called_once_with(window)
        page.finished.emit(False)
        assert alert.call_count == 1, "取消不提醒"
        page.set_running(False)
    assert window.windowTitle() == main_window.get_window_title("Trim2Sort")
    assert seen == ["NGS 分析", None]
    assert window.bottom.fraction is None


def test_closing_while_running_asks_first(window: MainWindow) -> None:
    page = ngs(window)
    page.set_running(True)
    stops: list[bool] = []
    with (
        mock.patch.object(page, "request_stop", side_effect=lambda: stops.append(True)),
        mock.patch.object(window, "_confirm_stop", return_value=False) as ask,
    ):
        event = QCloseEvent()
        window.closeEvent(event)
        ask.assert_called_once()
        assert not event.isAccepted() and stops == [], "選繼續分析：視窗不關、不停止"
    with (
        mock.patch.object(page, "request_stop", side_effect=lambda: stops.append(True)),
        mock.patch.object(window, "_confirm_stop", return_value=True),
    ):
        event = QCloseEvent()
        window.closeEvent(event)
        assert event.isAccepted() and stops == [True]


def test_closing_when_idle_does_not_ask(window: MainWindow) -> None:
    with mock.patch.object(window, "_confirm_stop") as ask:
        event = QCloseEvent()
        window.closeEvent(event)
        ask.assert_not_called()
        assert event.isAccepted()


# --- 對照表與補充表 ---


def test_ref_status_change_ref_and_notification(window: MainWindow, tmp_path: Path) -> None:
    status = window.ref_status()
    assert status.state == RefState.OK and status.filename == "ref_20261212.xlsx"
    assert not status.manual
    other = tmp_path / "ref_custom.xlsx"
    other.write_bytes(b"")
    page = window.pages["sanger"]
    with (
        mock.patch.object(
            main_window.QFileDialog, "getOpenFileName", return_value=(str(other), "")
        ),
        mock.patch.object(page, "on_ref_changed") as changed,
    ):
        window.change_ref()
    changed.assert_called_once()
    assert window.current_ref_path() == str(other)
    assert window.ref_status().manual and window.ref_status().filename == "ref_custom.xlsx"
    with mock.patch.object(main_window.QFileDialog, "getOpenFileName", return_value=("", "")):
        window.change_ref()
    assert window.current_ref_path() == str(other), "取消選擇不改"


def test_supplement_count_distinguishes_missing_from_empty(tmp_path: Path) -> None:
    import pandas as pd

    path = tmp_path / "custom_ref.xlsx"
    assert count_supplement_rows(path) is None, "檔案不存在不是 0 筆"
    pd.DataFrame({"Scientific_name": []}).to_excel(path, index=False)
    assert count_supplement_rows(path) == 0
    pd.DataFrame({"Scientific_name": ["A b", "", None, "C d"]}).to_excel(path, index=False)
    assert count_supplement_rows(path) == 2
    pd.DataFrame({"other": ["x"]}).to_excel(path, index=False)
    assert count_supplement_rows(path) is None, "沒有 Scientific_name 欄：讀不出來"
    path.write_bytes(b"not excel")
    assert count_supplement_rows(path) is None


def test_open_supplement_creates_and_notifies(
    window: MainWindow, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    path = tmp_path / "custom_ref.xlsx"
    monkeypatch.setattr(main_window, "get_user_ref_path", lambda: path)
    opened: list[Path] = []
    monkeypatch.setattr(main_window, "open_with_default_app", opened.append)
    with mock.patch.object(window.pages["ngs"], "on_ref_changed") as changed:
        window.open_supplement()
    assert path.exists() and opened == [path]
    changed.assert_called_once()
    assert ngs(window).toasts[-1] == "已建立補充表"
    assert window.supplement_count() == 0


# --- 說明視窗的入口 ---


def test_guide_and_changelog_share_one_window(window: MainWindow) -> None:
    """側邊欄的使用說明與頁尾選單的更新日誌開的是同一個視窗, 只是顯示的文件不同"""
    window.rail.guide_requested.emit()
    viewers = list(window._viewers.values())
    assert len(viewers) == 1 and viewers[0].isVisible()
    assert viewers[0].current_key == "guide"
    window._on_version_action("changelog")
    assert list(window._viewers.values()) == viewers, "沒有另開第二個說明視窗"
    assert viewers[0].current_key == "changelog"
    window.open_guide()
    assert viewers[0].current_key == "guide"


def test_f1_opens_the_guide(window: MainWindow) -> None:
    f1 = next(s for s in window._shortcuts if s.key().toString() == "F1")
    f1.activated.emit()
    assert next(iter(window._viewers.values())).current_key == "guide"


def test_unreadable_guide_shows_the_error_box_and_no_window(
    window: MainWindow, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setattr(main_window, "get_readme_path", lambda: tmp_path / "missing.md")
    window._viewers.clear()
    with mock.patch.object(main_window.QMessageBox, "critical") as box:
        window.open_guide()
    box.assert_called_once()
    assert box.call_args.args[1] == "無法開啟文件" and "missing.md" in box.call_args.args[2]
    assert not any(v.isVisible() for v in window._viewers.values())


def test_closing_the_main_window_closes_the_document_window(window: MainWindow) -> None:
    window.open_guide()
    viewer = next(iter(window._viewers.values()))
    assert viewer.isVisible()
    window._rebuilding = True
    window.close()
    assert not viewer.isVisible()


# --- 視窗大小 ---


def test_sidebar_does_not_need_to_collapse_at_the_minimum_width() -> None:
    """最小視窗寬 < 860 時側邊欄就得縮成圖示條 (沒有實作); 守住最小寬不低於 860"""
    assert tokens.SIZE["window_min_w"] >= 860
    assert tokens.SIZE["sidebar_w"] == 200
