"""結果分頁 (src/ui/results_view.py) 的測試: 排序、None 顯示、欄位隱藏、警告與提醒、開檔、錯誤狀態、英文

不需要人操作: 用 offscreen 平台建立 QApplication; 開檔一律換成記錄器, 不會真的開任何東西。
"""

from collections.abc import Iterator
import os
from pathlib import Path
import re

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication, QLabel, QPushButton, QWidget

from src.ngs import AnalysisReport, SampleOutcome, SampleStatus
from src.sanger import SangerReport
from src.ui import results_view, tokens
from src.ui.results_view import (
    COL_OTUS,
    COL_READS,
    COL_SAMPLE,
    COL_STATUS,
    NOT_COUNTED,
    PAGE_EMPTY,
    PAGE_ERROR,
    PAGE_REPORT,
    Column,
    ResultsView,
    StatusBadgeDelegate,
)
from src.ui.theme import apply_theme
from src.ui.widgets import Banner
from src.utils import i18n

CJK = re.compile(r"[㐀-鿿　-〿＀-￯]")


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


class Recorder:
    """替換 open_path 與錯誤框: 記下被呼叫的路徑, 不開任何東西"""

    def __init__(self) -> None:
        self.opened: list[Path] = []
        self.errors: list[tuple[Path, BaseException]] = []


@pytest.fixture
def recorder(monkeypatch: pytest.MonkeyPatch) -> Recorder:
    rec = Recorder()
    monkeypatch.setattr(os, "startfile", lambda path: rec.opened.append(Path(path)), raising=False)
    monkeypatch.setattr(
        results_view, "show_open_error", lambda _parent, path, err: rec.errors.append((path, err))
    )
    return rec


def ok(
    name: str, folder: Path, otus: int | None = 5, species: int | None = 3, reads: int | None = 100
):
    file = folder / f"{name}_zh_added.xlsx"
    file.write_bytes(b"")
    return SampleOutcome(name, SampleStatus.OK, "", otus, species, reads, file)


def ngs_report(tmp_path: Path, **overrides: object) -> AnalysisReport:
    outcomes = (
        ok("site10", tmp_path, 7, 4, 120_345),
        ok("site2", tmp_path, 3, 2, 9_876),
        SampleOutcome("site7", SampleStatus.FAILED, "BLAST step failed"),
        ok("site1", tmp_path, 69, 39, 48_210),
        SampleOutcome("site3", SampleStatus.EMPTY, "no reads merged"),
    )
    fields: dict[str, object] = {
        "outcomes": outcomes,
        "warnings": ("no Chinese names produced",),
        "result_dir": tmp_path,
        "notes": ("reference table is old",),
    }
    fields.update(overrides)
    return AnalysisReport(**fields)


def sanger_report(tmp_path: Path, unmatched: tuple[str, ...] = ("A03", "B12")) -> SangerReport:
    return SangerReport(
        total=10,
        matched=10 - len(unmatched),
        unmatched=unmatched,
        result_file=tmp_path / "result.xlsx",
        zh_file=tmp_path / "result_zh.xlsx",
        warnings=(),
    )


def rows(view: ResultsView, column: Column = COL_SAMPLE) -> list[str]:
    """表格目前由上到下的某一欄文字"""
    proxy = view.table.model()
    model = view.results_model
    col = model.column_index(column)
    return [proxy.index(r, col).data() for r in range(proxy.rowCount())]


def cell(view: ResultsView, sample: str, column: Column) -> str:
    proxy = view.table.model()
    model = view.results_model
    row = rows(view).index(sample)
    return proxy.index(row, model.column_index(column)).data()


def index_of(view: ResultsView, sample: str):
    return view.table.model().index(rows(view).index(sample), 0)


def make_ngs(app: QApplication, report: AnalysisReport) -> ResultsView:
    view = ResultsView("ngs")
    view.resize(808, 520)
    view.show_ngs_report(report)
    return view


def all_texts(root: QWidget) -> list[str]:
    texts: list[str] = []
    for widget in [root, *root.findChildren(QWidget)]:
        texts.append(widget.toolTip())
        if isinstance(widget, QLabel | QPushButton):
            texts.append(widget.text())
    return [t for t in texts if t]


# --- 排序 ---


def test_default_order_is_failed_then_empty_then_ok_with_natural_sample_order(
    app: QApplication, tmp_path: Path
) -> None:
    view = make_ngs(app, ngs_report(tmp_path))
    assert rows(view) == ["site7", "site3", "site1", "site2", "site10"]  # site2 在 site10 前


def test_numeric_columns_sort_by_value_not_text(app: QApplication, tmp_path: Path) -> None:
    from PySide6.QtCore import Qt

    view = make_ngs(app, ngs_report(tmp_path))
    model = view.results_model
    view.table.sortByColumn(model.column_index(COL_READS), Qt.SortOrder.AscendingOrder)
    ok_rows = [s for s in rows(view) if s not in ("site7", "site3")]
    assert ok_rows == ["site2", "site1", "site10"]  # 9,876 < 48,210 < 120,345 (文字排序會錯)
    assert cell(view, "site10", COL_READS) == "120,345"


def test_sorting_by_sample_header_uses_natural_order(app: QApplication, tmp_path: Path) -> None:
    from PySide6.QtCore import Qt

    view = make_ngs(app, ngs_report(tmp_path))
    model = view.results_model
    view.table.sortByColumn(model.column_index(COL_SAMPLE), Qt.SortOrder.AscendingOrder)
    assert rows(view) == ["site1", "site2", "site3", "site7", "site10"]


# --- None 與隱藏 ---


def test_none_counts_show_dash_not_zero(app: QApplication, tmp_path: Path) -> None:
    view = make_ngs(app, ngs_report(tmp_path))
    for column in (COL_OTUS, COL_READS):
        assert cell(view, "site7", column) == NOT_COUNTED == "—"
        assert cell(view, "site3", column) == NOT_COUNTED


def test_measured_zero_is_shown_as_zero(app: QApplication, tmp_path: Path) -> None:
    """量出來的 0 要顯示 0, 與沒有算的 — 分得開"""
    report = ngs_report(tmp_path, outcomes=(ok("a", tmp_path, 0, 0, 0),))
    view = make_ngs(app, report)
    assert cell(view, "a", COL_OTUS) == "0"


def test_count_columns_hidden_only_when_every_sample_is_none(
    app: QApplication, tmp_path: Path
) -> None:
    none_report = ngs_report(
        tmp_path,
        outcomes=(
            ok("a", tmp_path, None, None, None),
            SampleOutcome("b", SampleStatus.FAILED, "x"),
        ),
    )
    view = make_ngs(app, none_report)
    model = view.results_model
    for column in (COL_OTUS, COL_READS):
        assert view.table.isColumnHidden(model.column_index(column))
    assert not view.table.isColumnHidden(model.column_index(COL_SAMPLE))
    view.show_ngs_report(ngs_report(tmp_path))  # 有值 → 再顯示
    model = view.results_model
    for column in (COL_OTUS, COL_READS):
        assert not view.table.isColumnHidden(model.column_index(column))


# --- 狀態徽章 ---


def test_status_badge_has_text_and_a_dot(app: QApplication, tmp_path: Path) -> None:
    view = make_ngs(app, ngs_report(tmp_path))
    assert cell(view, "site7", COL_STATUS) == "失敗"
    assert cell(view, "site3", COL_STATUS) == "沒有結果"
    assert cell(view, "site1", COL_STATUS) == "完成"
    model = view.results_model
    status_col = model.column_index(COL_STATUS)
    assert isinstance(view.table.itemDelegateForColumn(status_col), StatusBadgeDelegate)
    # 圓點真的畫出來了: 第一列 (失敗) 圓點位置是 ERROR 色
    view.show()
    image = view.table.viewport().grab().toImage()
    x = tokens.SPACE["sm"] + tokens.SIZE["dot"] // 2
    y = tokens.SIZE["table_row_h"] // 2 - 1
    assert image.pixelColor(x, y).name().upper() == tokens.ERROR


# --- 警告與提醒 ---


def test_warnings_and_notes_are_shown_separately(app: QApplication, tmp_path: Path) -> None:
    view = make_ngs(app, ngs_report(tmp_path))
    banners = view.notices.findChildren(Banner)
    assert [b.title_label.text() for b in banners] == ["no Chinese names produced"]
    assert banners[0].kind == "warning"
    note_labels = [
        w
        for w in view.notices.findChildren(QLabel)
        if w.text() == "reference table is old" and not any(b.isAncestorOf(w) for b in banners)
    ]
    assert len(note_labels) == 1  # 提醒是灰字, 不在警告橫幅裡


def test_only_notes_has_no_warning_banner(app: QApplication, tmp_path: Path) -> None:
    view = make_ngs(app, ngs_report(tmp_path, warnings=()))
    assert view.notices.findChildren(Banner) == []
    assert not view.notices.isHidden()
    view.show_ngs_report(ngs_report(tmp_path, warnings=(), notes=()))
    assert view.notices.isHidden()


# --- 開檔 ---


def test_open_button_opens_that_samples_result_file(
    app: QApplication, tmp_path: Path, recorder: Recorder
) -> None:
    view = make_ngs(app, ngs_report(tmp_path))
    view._activate(index_of(view, "site2"))
    assert recorder.opened == [tmp_path / "site2_zh_added.xlsx"]
    assert recorder.errors == []


def test_missing_result_file_shows_error_and_does_not_open(
    app: QApplication, tmp_path: Path, recorder: Recorder
) -> None:
    view = make_ngs(app, ngs_report(tmp_path))
    (tmp_path / "site1_zh_added.xlsx").unlink()
    view._activate(index_of(view, "site1"))
    assert recorder.opened == []
    assert len(recorder.errors) == 1
    assert recorder.errors[0][0] == tmp_path / "site1_zh_added.xlsx"


def test_os_error_from_startfile_shows_error(
    app: QApplication, tmp_path: Path, recorder: Recorder, monkeypatch: pytest.MonkeyPatch
) -> None:
    def boom(_path: object) -> None:
        raise OSError("no application associated")

    monkeypatch.setattr(os, "startfile", boom, raising=False)
    view = make_ngs(app, ngs_report(tmp_path))
    view._activate(index_of(view, "site1"))
    assert len(recorder.errors) == 1
    assert "no application" in str(recorder.errors[0][1])


def test_failed_row_requests_log_and_empty_row_does_nothing(
    app: QApplication, tmp_path: Path, recorder: Recorder
) -> None:
    view = make_ngs(app, ngs_report(tmp_path))
    fired: list[bool] = []
    view.open_log_requested.connect(lambda: fired.append(True))
    view._activate(index_of(view, "site7"))
    assert fired == [True]
    view._activate(index_of(view, "site3"))
    assert fired == [True]
    assert recorder.opened == []


def test_log_hint_only_when_something_failed(app: QApplication, tmp_path: Path) -> None:
    view = make_ngs(app, ngs_report(tmp_path))
    assert not view.log_hint_button.isHidden()
    fired: list[bool] = []
    view.open_log_requested.connect(lambda: fired.append(True))
    view.log_hint_button.click()
    assert fired == [True]
    only_ok = ngs_report(tmp_path, outcomes=(ok("a", tmp_path),))
    view.show_ngs_report(only_ok)
    assert view.log_hint_button.isHidden()


def test_open_results_folder_enabled_only_with_a_finished_sample(
    app: QApplication, tmp_path: Path, recorder: Recorder
) -> None:
    view = make_ngs(app, ngs_report(tmp_path))
    assert view.open_folder_button.isEnabled()
    view.open_folder_button.click()
    assert recorder.opened == [tmp_path]
    failed_only = ngs_report(
        tmp_path, outcomes=(SampleOutcome("a", SampleStatus.FAILED, "x"),), warnings=()
    )
    view.show_ngs_report(failed_only)
    assert not view.open_folder_button.isEnabled()
    assert view.open_folder_button.toolTip() == "沒有產生任何結果"


def test_footer_shows_result_dir_and_copy_puts_it_on_clipboard(
    app: QApplication, tmp_path: Path
) -> None:
    view = make_ngs(app, ngs_report(tmp_path))
    assert view.path_label.full_text() == f"結果位於: {tmp_path}"
    view.copy_button.click()
    assert QApplication.clipboard().text() == str(tmp_path)


# --- Sanger ---


def test_sanger_lists_only_unmatched_samples(app: QApplication, tmp_path: Path) -> None:
    view = ResultsView("sanger")
    view.resize(808, 520)
    view.show_sanger_report(sanger_report(tmp_path))
    assert view.title_label.text() == "10 個樣本"
    assert view.counts_label.text() == "有比對結果 8 · 沒有結果 2"
    assert rows(view) == ["A03", "B12"]
    assert view.body.currentWidget() is view.table
    model = view.results_model
    assert [c.key for c in model.columns] == ["status", "sample", "reason"]
    assert cell(view, "A03", COL_STATUS) == "沒有結果"


def test_sanger_all_matched_replaces_table_with_one_line(app: QApplication, tmp_path: Path) -> None:
    view = ResultsView("sanger")
    view.show_sanger_report(sanger_report(tmp_path, unmatched=()))
    assert view.body.currentWidget() is view.all_matched
    assert "每個樣本都有比對結果" in all_texts(view.all_matched)


def test_sanger_buttons_open_zh_file_then_fall_back_to_plain(
    app: QApplication, tmp_path: Path, recorder: Recorder
) -> None:
    view = ResultsView("sanger")
    report = sanger_report(tmp_path)
    for name in ("result.xlsx", "result_zh.xlsx"):
        (tmp_path / name).write_bytes(b"")
    view.show_sanger_report(report)
    assert view.open_file_button is not None
    view.open_file_button.click()
    view.open_folder_button.click()
    assert recorder.opened == [tmp_path / "result_zh.xlsx", tmp_path]
    plain = SangerReport(10, 8, ("A03",), report.result_file, None, ())
    view.show_sanger_report(plain)
    view.open_file_button.click()
    assert recorder.opened[-1] == tmp_path / "result.xlsx"


# --- 流程錯誤、清除、種類 ---


def test_show_error_shows_message_and_both_buttons_emit(app: QApplication) -> None:
    view = ResultsView("ngs")
    view.show_error("boom: database not found")
    assert view._stack is not None
    assert view._stack.currentIndex() == PAGE_ERROR
    assert view.error_text.toPlainText() == "boom: database not found"
    assert view.error_text.isReadOnly()
    assert "分析失敗" in all_texts(view)
    got: list[str] = []
    view.open_log_requested.connect(lambda: got.append("log"))
    view.report_problem_requested.connect(lambda: got.append("report"))
    view.error_log_button.click()
    view.error_report_button.click()
    assert got == ["log", "report"]


def test_clear_returns_to_empty_page_and_drops_the_report(
    app: QApplication, tmp_path: Path
) -> None:
    view = make_ngs(app, ngs_report(tmp_path))
    view.clear()
    assert view._stack is not None
    assert view._stack.currentIndex() == PAGE_EMPTY
    assert view.table.model() is None
    view.show_error("x")
    view.clear()
    assert view._stack.currentIndex() == PAGE_EMPTY
    view.show_ngs_report(ngs_report(tmp_path))
    assert view._stack.currentIndex() == PAGE_REPORT


def test_wrong_report_kind_is_rejected(app: QApplication, tmp_path: Path) -> None:
    with pytest.raises(ValueError, match="cannot show"):
        ResultsView("sanger").show_ngs_report(ngs_report(tmp_path))
    with pytest.raises(ValueError, match="cannot show"):
        ResultsView("ngs").show_sanger_report(sanger_report(tmp_path))
    with pytest.raises(ValueError, match="unsupported"):
        ResultsView("other")


# --- 英文 ---


def test_english_mode_has_no_chinese_anywhere(app: QApplication, tmp_path: Path) -> None:
    i18n.set_language("en")
    view = make_ngs(app, ngs_report(tmp_path))
    view.show()
    model = view.table.model()
    headers = [
        model.headerData(c, view.table.horizontalHeader().orientation())
        for c in range(model.columnCount())
    ]
    cells = [model.index(r, c).data() for r in range(model.rowCount()) for c in range(5)]
    tips = [model.index(r, 6).data(3) for r in range(model.rowCount())]  # ToolTipRole
    texts = [*all_texts(view), *map(str, headers), *map(str, cells), *map(str, tips)]
    assert any("samples" in t for t in texts)  # 確實有英文內容, 檢查不是空跑
    assert [t for t in texts if CJK.search(t)] == []
    sanger = ResultsView("sanger")
    sanger.show_sanger_report(sanger_report(tmp_path))
    sanger_error = ResultsView("sanger")
    sanger_error.show_error("e")
    for other in (sanger, sanger_error):
        assert [t for t in all_texts(other) if CJK.search(t)] == []


def test_retranslate_keeps_the_report_and_switches_language(
    app: QApplication, tmp_path: Path
) -> None:
    view = make_ngs(app, ngs_report(tmp_path))
    assert view.title_label.text() == "5 個樣本"
    i18n.set_language("en")
    view.retranslate()
    assert view.title_label.text() == "5 samples"
    assert rows(view)[0] == "site7"


def test_error_page_puts_the_first_line_on_top_and_the_full_text_below(app: QApplication) -> None:
    view = ResultsView("ngs")
    view.show_error("\nfirst line: reason\n  traceback line 1\n  traceback line 2")
    assert view.error_summary.text() == "first line: reason"
    assert "traceback line 2" in view.error_text.toPlainText()


def test_open_error_box_carries_the_version_label(
    app: QApplication, monkeypatch: pytest.MonkeyPatch
) -> None:
    shown: list[str] = []
    monkeypatch.setattr(
        results_view.QMessageBox, "critical", staticmethod(lambda _p, _t, msg: shown.append(msg))
    )
    monkeypatch.setattr(results_view, "append_version", lambda message: f"{message}\nversion: X")
    results_view.show_open_error(QWidget(), Path("C:/x.xlsx"), OSError("denied"))
    assert shown and shown[0].endswith("\nversion: X") and "denied" in shown[0]


def test_report_and_error_pages_add_no_outer_padding(app: QApplication) -> None:
    """外距只在分析頁的結果分頁外框一處 (切換分頁時內容不可左右跳)"""
    view = ResultsView("ngs")
    assert view._stack is not None
    for index in (results_view.PAGE_REPORT, results_view.PAGE_ERROR):
        page = view._stack.widget(index)
        layout = page.layout() if page is not None else None
        assert layout is not None
        margins = layout.contentsMargins()
        assert (margins.left(), margins.top(), margins.right(), margins.bottom()) == (0, 0, 0, 0)
