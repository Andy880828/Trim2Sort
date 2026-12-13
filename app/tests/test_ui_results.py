"""結果分頁 (src/ui/results_view.py) 的測試

涵蓋: 共同後綴、百分比與分母、物種名稱與「+n」、None 與 0、排序、原因跨欄、窄表格、摘要與說明行、
蝦虎的話、底部列、開檔、Sanger、流程錯誤、tooltip 允許清單、英文介面。

不需要人操作: 用 offscreen 平台建立 QApplication; 開檔一律換成記錄器, 不會真的開任何東西。
"""
# (欄名與蝦虎的句子是全形標點, 要逐字比對)

from collections.abc import Callable, Iterator
import os
from pathlib import Path
import re

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QEvent, QModelIndex, QPoint, QPointF, Qt
from PySide6.QtGui import QMouseEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QLabel, QPlainTextEdit, QWidget

from src.ngs import AnalysisReport, SampleOutcome, SampleStatus, SpeciesShare
from src.sanger import SangerReport
from src.ui import paint, results_view, tokens
from src.ui.fish_lines import Say
from src.ui.results_view import (
    COL_ACTION,
    COL_NOHIT,
    COL_OTUS,
    COL_READS,
    COL_REASON,
    COL_SAMPLE,
    COL_SPECIES,
    COL_STATUS,
    COL_TOP,
    NOT_COUNTED,
    PAGE_EMPTY,
    PAGE_ERROR,
    PAGE_REPORT,
    Column,
    ResultsView,
    abbreviate_genus,
    common_suffix,
    elide_distinct,
    format_elapsed,
    layout_species,
    name_overlaps,
    percent_text,
    species_name,
)
from src.ui.theme import apply_theme
from src.ui.widgets import Banner
from src.utils import i18n
from src.utils.tools import get_version_label

CJK = re.compile(r"[㐀-鿿　-〿＀-￯]")
RES = tokens.RESULTS
WIDE, NARROW = 792, 652  # 1040 視窗與 900 視窗的內容欄寬
SUFFIX = "_BXA66618-1231_L1"

SHORT_DIR = Path("D:/out_1203/I_sorted_blasts")  # 只用來顯示, 不會被開啟

SPECIES = {
    "大鱗鮻": "Planiliza macrolepis",
    "褐臭肚魚": "Siganus fuscescens",
    "壯體美銀漢魚": "Atherinomorus pinguis",
    "厚唇光唇魚": "Acrossocheilus wuyiensis",
    "高身白甲魚": "Onychostoma alticorpus",
    "何氏棘䰾": "Spinibarbus hollandi",
}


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
def _close_views() -> Iterator[list[QWidget]]:
    opened: list[QWidget] = []
    yield opened
    for widget in opened:
        widget.close()


class Recorder:
    """替換 open_path 與錯誤框: 記下被呼叫的路徑, 不開任何東西"""

    def __init__(self) -> None:
        self.opened: list[Path] = []
        self.errors: list[tuple[Path, BaseException]] = []


@pytest.fixture
def recorder(monkeypatch: pytest.MonkeyPatch) -> Recorder:
    rec = Recorder()
    monkeypatch.setattr(
        results_view, "open_with_default_app", lambda path: rec.opened.append(Path(path))
    )
    monkeypatch.setattr(
        results_view, "show_open_error", lambda _parent, path, err: rec.errors.append((path, err))
    )
    return rec


class FixedRng:
    """固定的亂數來源: random() 回傳固定值, randrange() 回傳固定索引"""

    def __init__(self, value: float, pick: int = 0) -> None:
        self.value, self.pick = value, pick

    def random(self) -> float:
        return self.value

    def randrange(self, stop: int, /) -> int:
        return self.pick


NO_EGG = FixedRng(0.99)  # 不會觸發彩蛋
EGG = FixedRng(0.0)  # 一定觸發彩蛋


def shares(reads: int, *items: tuple[str, int]) -> tuple[SpeciesShare, ...]:
    """items 是 (中文名, 占總讀數的百分比); 讀數照百分比換算"""
    return tuple(SpeciesShare(SPECIES[name], name, reads * pct // 100) for name, pct in items)


_DEFAULT_TOP: tuple[SpeciesShare, ...] = (SpeciesShare("", None, 0),)  # 哨兵: 沒指定就用預設前三名


def ok(
    name: str,
    folder: Path,
    otus: int | None = 5,
    species: int | None = 3,
    reads: int | None = 1000,
    no_hit: int | None = 60,
    top: tuple[SpeciesShare, ...] | None = _DEFAULT_TOP,
) -> SampleOutcome:
    file = folder / f"{name}_zh_added.xlsx"
    file.write_bytes(b"")
    if top is _DEFAULT_TOP:
        top = shares(reads or 1000, ("大鱗鮻", 41), ("褐臭肚魚", 18), ("壯體美銀漢魚", 9))
    return SampleOutcome(name, SampleStatus.OK, "", otus, species, reads, file, no_hit, top)


def failed(name: str, detail: str = "BLAST step failed") -> SampleOutcome:
    return SampleOutcome(name, SampleStatus.FAILED, detail)


def empty(name: str, detail: str = "no reads merged") -> SampleOutcome:
    return SampleOutcome(name, SampleStatus.EMPTY, detail)


def ngs_report(tmp_path: Path, **overrides: object) -> AnalysisReport:
    outcomes = (
        ok("site10", tmp_path, 7, 4, 120_345, 3_610),
        ok("site2", tmp_path, 3, 2, 9_876, 99),
        failed("site7"),
        ok("site1", tmp_path, 69, 39, 48_210, 2_893),
        empty("site3"),
    )
    fields: dict[str, object] = {
        "outcomes": outcomes,
        "warnings": ("no Chinese names produced",),
        "result_dir": tmp_path,
        "notes": ("reference table is old",),
    }
    fields.update(overrides)
    return AnalysisReport(**fields)  # type: ignore


def sanger_report(
    tmp_path: Path, unmatched: tuple[str, ...] = ("A03_F", "B12_R"), zh: bool = True
) -> SangerReport:
    (tmp_path / "result.xlsx").write_bytes(b"")
    (tmp_path / "result_zh.xlsx").write_bytes(b"")
    return SangerReport(
        total=10,
        matched=10 - len(unmatched),
        unmatched=unmatched,
        result_file=tmp_path / "result.xlsx",
        zh_file=tmp_path / "result_zh.xlsx" if zh else None,
        warnings=(),
    )


def make_view(
    app: QApplication,
    opened: list[QWidget],
    report: AnalysisReport | SangerReport,
    width: int = WIDE,
    rng: FixedRng = NO_EGG,
    elapsed: float | None = 1112.0,
) -> ResultsView:
    view = ResultsView("ngs" if isinstance(report, AnalysisReport) else "sanger", rng=rng)
    view.resize(width, 600)
    if isinstance(report, AnalysisReport):
        view.show_ngs_report(report, elapsed)
    else:
        view.show_sanger_report(report, elapsed)
    view.show()
    QApplication.processEvents()
    opened.append(view)
    return view


type Factory = Callable[..., ResultsView]


@pytest.fixture
def make(app: QApplication, _close_views: list[QWidget]) -> Factory:
    def factory(
        report: AnalysisReport | SangerReport,
        width: int = WIDE,
        rng: FixedRng = NO_EGG,
        elapsed: float | None = 1112.0,
    ) -> ResultsView:
        return make_view(app, _close_views, report, width, rng, elapsed)

    return factory


def rows(view: ResultsView, column: Column = COL_SAMPLE) -> list[str]:
    """表格目前由上到下的某一欄文字 (代理順序)"""
    proxy = view.table.model()
    col = view.results_model.column_index(column)
    return [proxy.index(r, col).data() for r in range(proxy.rowCount())]


def index_of(view: ResultsView, sample: str, column: Column = COL_SAMPLE) -> QModelIndex:
    """某樣本 (顯示名) 那一列的指定欄 (代理索引)"""
    row = rows(view).index(sample)
    return view.table.model().index(row, view.results_model.column_index(column))


def cell(view: ResultsView, sample: str, column: Column) -> str:
    return index_of(view, sample, column).data()


def said(view: ResultsView) -> Say:
    """蝦虎的話 (已確定有)"""
    say = view.say()
    assert say is not None
    return say


def double_click(widget: QWidget, pos: QPoint) -> None:
    """按、放、雙擊事件、放 (QTest.mouseDClick 在 offscreen 不會送出雙擊事件)"""
    QTest.mouseClick(widget, Qt.MouseButton.LeftButton, pos=pos)
    event = QMouseEvent(
        QEvent.Type.MouseButtonDblClick,
        QPointF(pos),
        QPointF(widget.mapToGlobal(pos)),
        Qt.MouseButton.LeftButton,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
    )
    QApplication.sendEvent(widget, event)
    QTest.mouseRelease(widget, Qt.MouseButton.LeftButton, pos=pos)


def texts(root: QWidget) -> list[str]:
    """畫面上所有看得到的文字 (標籤、按鈕、表頭、儲存格)"""
    found: list[str] = []
    for widget in [root, *root.findChildren(QWidget)]:
        text = getattr(widget, "text", None)
        if callable(text):
            value = text()
            if isinstance(value, str) and value:
                found.append(value)
    table = getattr(root, "table", None)
    if table is not None and table.model() is not None:
        model = table.model()
        for r in range(model.rowCount()):
            found.extend(str(model.index(r, c).data() or "") for c in range(model.columnCount()))
        found.extend(
            str(model.headerData(c, Qt.Orientation.Horizontal) or "")
            for c in range(model.columnCount())
        )
    return [t for t in found if t]


# --- common_suffix ---


@pytest.mark.parametrize(
    ("names", "expected"),
    [
        (
            [
                "SXT-3aL-1_BXA66618-1231_L1",
                "SXT-3aL-2_BXA66618-1231_L1",
                "ZB-3aU-1_BXA66618-1231_L1",
            ],
            "_BXA66618-1231_L1",
        ),
        (["ZB-3aU-1_BXA66618-1231_L1", "ZB-3aU-2_BXA66618-1231_L1"], "_BXA66618-1231_L1"),
        (  # 只在底線邊界切: 測站代碼裡的「-1」不會被當成後綴的一部分
            ["SXT-3aL-1_BXA66618-1231_L1", "SXT-3aU-1_BXA66618-1231_L1"],
            "_BXA66618-1231_L1",
        ),
    ],
)
def test_common_suffix_is_removed_when_every_sample_shares_it(
    names: list[str], expected: str
) -> None:
    assert common_suffix(names) == expected
    heads = [n[: -len(expected)] for n in names]
    assert all(h and "_" not in h for h in heads)  # 前段是完整的測站代碼


@pytest.mark.parametrize(
    "names",
    [
        pytest.param(["SXT-3aL-1_BXA66618-1231_L1"], id="只有一個樣本"),
        pytest.param(
            ["SXT-3aL-1_BXA66618-1231_L1", "ZB-3aU-1_BXB77001-0108_L1"],
            id="兩批混在一起（只剩 lane 相同）",
        ),
        pytest.param(["SXT-3aL-1_L1", "SXT-3aL-2_L1", "ZB-3aU-1_L1"], id="只有 lane 相同"),
        pytest.param(["SXT-3aL-1", "SXT-3aL-2", "ZB-3aU-1"], id="名稱沒有底線"),
        pytest.param(
            ["SXT-3aL-1_BXA66618-1231_L1", "SXT-3aL-1_BXA66618-1231_L1"], id="去掉後會重名"
        ),
        pytest.param(
            ["_BXA66618-1231_L1", "SXT-3aL-2_BXA66618-1231_L1"], id="去掉後有名稱變成空的"
        ),
        pytest.param([], id="沒有樣本"),
    ],
)
def test_common_suffix_keeps_full_names_in_every_exception(names: list[str]) -> None:
    assert common_suffix(names) == ""


def test_common_suffix_needs_at_least_six_characters() -> None:
    assert common_suffix(["A-1_ab12", "B-2_ab12"]) == "_ab12"[:0]  # 5 個字: 太短
    assert common_suffix(["A-1_abcd12", "B-2_abcd12"]) == "_abcd12"  # 7 個字


def test_display_name_trims_the_suffix_but_the_outcome_keeps_the_full_name(
    make: Factory, tmp_path: Path
) -> None:
    names = ["SXT-3aL-1", "SXT-3aL-2", "ZB-3aU-1"]
    report = ngs_report(
        tmp_path, outcomes=tuple(ok(n + SUFFIX, tmp_path) for n in names), warnings=(), notes=()
    )
    view = make(report)
    model = view.results_model
    assert model.suffix == SUFFIX
    assert rows(view) == names
    assert [model.outcome(r).sample for r in range(3)] == [n + SUFFIX for n in names]
    assert view.suffix_value.text() == SUFFIX
    assert not view.suffix_caption.isHidden()
    assert view.suffix_value.textInteractionFlags() & Qt.TextInteractionFlag.TextSelectableByMouse


def test_mixed_batches_show_full_names_and_no_suffix_label(make: Factory, tmp_path: Path) -> None:
    outcomes = (
        ok("SXT-3aL-1" + SUFFIX, tmp_path),
        ok("ZB-3aU-1_BXB77001-0108_L1", tmp_path),
    )
    view = make(ngs_report(tmp_path, outcomes=outcomes, warnings=(), notes=()))
    assert rows(view) == ["SXT-3aL-1" + SUFFIX, "ZB-3aU-1_BXB77001-0108_L1"]
    assert view.suffix_value.isHidden() and view.suffix_caption.isHidden()


def test_opening_a_row_uses_the_full_sample_name(
    make: Factory, tmp_path: Path, recorder: Recorder
) -> None:
    names = ["SXT-3aL-1" + SUFFIX, "SXT-3aL-2" + SUFFIX]
    view = make(
        ngs_report(tmp_path, outcomes=tuple(ok(n, tmp_path) for n in names), warnings=(), notes=())
    )
    view._activate(index_of(view, "SXT-3aL-2"))
    assert recorder.opened == [tmp_path / f"SXT-3aL-2{SUFFIX}_zh_added.xlsx"]


def test_sample_column_width_follows_the_longest_name_within_limits(
    make: Factory, tmp_path: Path
) -> None:
    short = make(
        ngs_report(tmp_path, outcomes=(ok("A1", tmp_path), ok("B2", tmp_path)), warnings=())
    )
    col = short.results_model.column_index(COL_SAMPLE)
    assert short.table.columnWidth(col) == RES["sample_min"]
    long_names = tuple(ok(f"{'X' * 60}{i}", tmp_path) for i in range(2))
    wide = make(ngs_report(tmp_path, outcomes=long_names, warnings=()))
    wide.resize(WIDE + 400, 600)  # 夠寬: 物種欄分到 top_min 以上, 樣本欄才不必讓出空間
    wide._fit()
    assert wide.table.columnWidth(col) == RES["sample_max"]


def test_species_column_keeps_its_minimum_width_by_shrinking_the_sample_column(
    make: Factory, tmp_path: Path
) -> None:
    """混批長名稱 + 窄表格: 物種欄不低於 top_min, 樣本欄讓出空間 (不低於 sample_min)"""
    long_names = tuple(ok(f"{'X' * 60}{i}", tmp_path) for i in range(3))
    view = make(ngs_report(tmp_path, outcomes=long_names, warnings=()))
    for width in (NARROW + 40, WIDE):
        view.resize(width, 600)
        view._fit()
        top = view.table.columnWidth(view.results_model.column_index(COL_TOP))
        sample = view.table.columnWidth(view.results_model.column_index(COL_SAMPLE))
        assert top >= RES["top_min"] or sample == RES["sample_min"], (width, top, sample)
        assert sample >= RES["sample_min"]


def test_elided_sample_name_gets_a_tooltip_with_the_full_name(
    make: Factory, tmp_path: Path
) -> None:
    name = "S" * 80
    view = make(
        ngs_report(tmp_path, outcomes=(ok(name, tmp_path), ok("B2", tmp_path)), warnings=())
    )
    assert view.table.tooltip_for(index_of(view, name)) == name
    assert view.table.tooltip_for(index_of(view, "B2")) == ""  # 沒被省略就沒有 tooltip


MIDDLE_SITES = ("A01", "A02", "B01", "B12")


@pytest.mark.parametrize(
    "names",
    [
        # 只有中段不同 (共同前綴與共同後綴都很長)
        [f"PROJ2026-Kenting_{site}_BXA66618-1231_L1" for site in MIDDLE_SITES],
        # 混批: 同一個測站出現在兩批 (只差在批號與 lane), 不同測站只差在中段
        [
            f"PROJ2026-Kenting_{site}{batch}"
            for site in MIDDLE_SITES
            for batch in (SUFFIX, "_BXB77001-0108_L2")
        ],
    ],
)
def test_elided_sample_names_stay_distinct_at_the_minimum_width(
    make: Factory, tmp_path: Path, names: list[str]
) -> None:
    """V1: 最小欄寬下省略後的樣本名兩兩不同, 且都保住各自的測站代碼; 完整名稱在 tooltip"""
    view = make(ngs_report(tmp_path, outcomes=tuple(ok(n, tmp_path) for n in names), warnings=()))
    model = view.results_model
    room = RES["sample_min"] - RES["sample_elide_gap"]
    shown = {model.display_name(r): model.shown_name(r, room) for r in range(model.rowCount())}
    assert all(text != full for full, text in shown.items()), "名稱要長到在最小欄寬下會被省略"
    assert len(set(shown.values())) == len(names), shown
    for full, text in shown.items():
        site = next(s for s in MIDDLE_SITES if f"_{s}" in full)
        assert site in text, (full, text)
        width = paint.text_width(
            text, tokens.TYPE["table_body"].px, tokens.TYPE["table_body"].weight
        )
        assert width <= room, (text, width)


def test_elide_distinct_keeps_the_differing_part_by_character_count() -> None:
    """純函式: 以字數當寬度, 確認保住的段落 (前段補到底線邊界, 後段補滿剩下的空間)"""
    names = [
        "SXT-3aL-1_BXA66618-1231_L1",
        "SXT-3aL-2_BXA66618-1231_L1",
        "SXT-3aL-1_BXB77001-0108_L2",
    ]
    overlaps = name_overlaps(names)
    shown = [elide_distinct(n, o, 16, len) for n, o in zip(names, overlaps, strict=True)]
    assert len(set(shown)) == 3 and all(len(s) <= 16 for s in shown), shown
    assert shown[0].startswith("SXT-3aL-1") and shown[1].startswith("SXT-3aL-2")
    assert shown[0].endswith("L1") and shown[2].endswith("L2"), shown
    assert elide_distinct("SHORT", (), 16, len) == "SHORT"


# --- 百分比與分母 ---


@pytest.mark.parametrize(
    ("part", "total", "expected"),
    [
        (41, 100, "41%"),
        (4_821, 48_210, "10%"),
        (1000, 1000, "100%"),
        (49, 1000, "5%"),  # 4.9% → 5%
        (5, 1000, "1%"),  # 剛好 0.5% 進位
        (4, 1000, "<1%"),  # 大於 0 但不到 0.5%: 不顯示成 0%
        (1, 120_345, "<1%"),
        (0, 100, "0%"),  # 量出來的 0
        (5, 0, NOT_COUNTED),  # 總讀數 0: 不除以零, 不湊 0%
        (5, None, NOT_COUNTED),
        (None, 100, NOT_COUNTED),
    ],
)
def test_percent_text(part: int | None, total: int | None, expected: str) -> None:
    assert percent_text(part, total) == expected


def test_percentages_use_the_samples_total_reads_as_the_denominator(
    make: Factory, tmp_path: Path
) -> None:
    sample = ok("a", tmp_path, reads=2000, no_hit=500, top=shares(2000, ("大鱗鮻", 50)))
    view = make(ngs_report(tmp_path, outcomes=(sample,), warnings=()))
    assert cell(view, "a", COL_NOHIT) == "25%"  # 500 / 2000
    assert cell(view, "a", COL_TOP) == "大鱗鮻 50%"  # 1000 / 2000


def test_zero_or_missing_total_reads_show_a_dash_not_a_percentage(
    make: Factory, tmp_path: Path
) -> None:
    zero = ok("zero", tmp_path, reads=0, no_hit=0, top=shares(100, ("大鱗鮻", 50)))
    none = ok("none", tmp_path, reads=None, no_hit=3, top=shares(100, ("大鱗鮻", 50)))
    view = make(ngs_report(tmp_path, outcomes=(zero, none), warnings=()))
    for name in ("zero", "none"):
        assert cell(view, name, COL_NOHIT) == NOT_COUNTED
        assert cell(view, name, COL_TOP) == f"大鱗鮻 {NOT_COUNTED}"
    assert cell(view, "zero", COL_READS) == "0"  # 量出來的 0 仍是 0
    assert cell(view, "none", COL_READS) == NOT_COUNTED


# --- 物種名稱與「+n」 ---


def test_species_name_follows_the_language() -> None:
    both = SpeciesShare("Planiliza macrolepis", "大鱗鮻", 10)
    only_sci = SpeciesShare("Planiliza macrolepis", None, 10)
    assert species_name(both, "zh") == "大鱗鮻"
    assert species_name(only_sci, "zh") == "Planiliza macrolepis"  # 沒有中文名用學名
    assert species_name(both, "en") == "Planiliza macrolepis"  # 英文一律學名


def test_genus_is_abbreviated_to_its_initial() -> None:
    assert abbreviate_genus("Acrossocheilus wuyiensis") == "A. wuyiensis"
    assert abbreviate_genus("Seriola") == "Seriola"


def test_layout_shows_all_three_when_there_is_room() -> None:
    top = shares(1000, ("大鱗鮻", 41), ("褐臭肚魚", 18), ("壯體美銀漢魚", 9))
    layout = layout_species(top, 1000, 1000)
    assert [i.name for i in layout.items] == ["大鱗鮻", "褐臭肚魚", "壯體美銀漢魚"]
    assert [i.pct for i in layout.items] == ["41%", "18%", "9%"]
    assert layout.hidden == 0 and not layout.clipped
    xs = [i.x for i in layout.items]
    assert xs == sorted(xs) and xs[0] == 0


def test_layout_ends_with_plus_n_and_always_keeps_the_first(app: QApplication) -> None:
    top = shares(1000, ("大鱗鮻", 41), ("褐臭肚魚", 18), ("壯體美銀漢魚", 9))
    full = layout_species(top, 1000, 1000)
    first_end = paint.text_width("大鱗鮻", 13) + RES["pct_gap"] + paint.text_width("41%", 12)
    plus = paint.text_width("+2", 12) + RES["plus_gap"]
    layout = layout_species(top, 1000, first_end + plus + 1)  # 只放得下第一名與「+2」
    assert [i.name for i in layout.items] == ["大鱗鮻"]
    assert layout.hidden == 2 and layout.clipped
    assert layout.plus_x == pytest.approx(first_end + RES["plus_gap"])
    assert len(full.items) == 3
    # 「+2」要預留位置: 寬度只比第一名多一點時, 第一名要先縮短, 不能把「+2」擠出欄外
    reserved = layout_species(top, 1000, first_end + 1)
    assert reserved.items[0].name != "大鱗鮻" and reserved.clipped
    tiny = layout_species(top, 1000, 1)  # 再窄也一定有第一名 (名稱被省略)
    assert len(tiny.items) == 1 and tiny.clipped and tiny.items[0].pct == "41%"


def test_layout_abbreviates_the_genus_before_eliding(app: QApplication) -> None:
    i18n.set_language("en")
    share = SpeciesShare("Acrossocheilus wuyiensis", "厚唇光唇魚", 460)
    full_w = (
        paint.text_width(share.scientific_name, 13) + RES["pct_gap"] + paint.text_width("46%", 12)
    )
    short_w = paint.text_width("A. wuyiensis", 13) + RES["pct_gap"] + paint.text_width("46%", 12)
    layout = layout_species((share,), 1000, (full_w + short_w) / 2)
    assert [i.name for i in layout.items] == ["A. wuyiensis"]
    assert layout.hidden == 0 and layout.clipped  # 縮寫算被省略: tooltip 要給完整學名
    roomy = layout_species((share,), 1000, full_w + 1)
    assert roomy.items[0].name == "Acrossocheilus wuyiensis" and not roomy.clipped


def test_plus_n_tooltip_lists_the_full_top_with_percentages(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path, warnings=(), notes=()), width=NARROW)
    i18n.set_language("zh")
    clipped = [r for r in rows(view) if view.table.tooltip_for(index_of(view, r, COL_TOP))]
    assert clipped, "窄寬度下至少有一列放不下三個物種"
    tip = view.table.tooltip_for(index_of(view, clipped[0], COL_TOP))
    assert tip.splitlines() == ["大鱗鮻 41%", "褐臭肚魚 18%", "壯體美銀漢魚 9%"]


def test_fully_shown_species_have_no_tooltip(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path, warnings=(), notes=()), width=1100)
    for sample in ("site1", "site2", "site10"):
        assert view.table.tooltip_for(index_of(view, sample, COL_TOP)) == ""


def test_species_cell_distinguishes_not_counted_from_no_species(
    make: Factory, tmp_path: Path
) -> None:
    view = make(
        ngs_report(
            tmp_path,
            outcomes=(ok("a", tmp_path, top=None), ok("b", tmp_path, top=())),
            warnings=(),
        )
    )
    assert cell(view, "a", COL_TOP) == NOT_COUNTED  # 沒有算
    assert cell(view, "b", COL_TOP) == "沒有物種"  # 算過, 沒有通過門檻的物種


# --- None 與 0 ---


def test_none_counts_show_dash_not_zero(make: Factory, tmp_path: Path) -> None:
    sample = ok("a", tmp_path, otus=None, species=None, reads=None, no_hit=None, top=None)
    view = make(ngs_report(tmp_path, outcomes=(sample,), warnings=()))
    for column in (COL_READS, COL_OTUS, COL_SPECIES, COL_NOHIT, COL_TOP):
        assert cell(view, "a", column) == NOT_COUNTED


def test_measured_zero_is_shown_as_zero(make: Factory, tmp_path: Path) -> None:
    sample = ok("a", tmp_path, otus=0, species=0, reads=0, no_hit=0, top=())
    view = make(ngs_report(tmp_path, outcomes=(sample,), warnings=()))
    for column in (COL_READS, COL_OTUS, COL_SPECIES):
        assert cell(view, "a", column) == "0"


def test_counts_have_thousands_separators(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path, warnings=()))
    assert cell(view, "site10", COL_READS) == "120,345"


# --- 排序 ---


def test_default_order_is_failed_then_empty_then_ok_with_natural_sample_order(
    make: Factory, tmp_path: Path
) -> None:
    view = make(ngs_report(tmp_path))
    assert rows(view) == ["site7", "site3", "site1", "site2", "site10"]  # site2 在 site10 前


def test_numeric_columns_sort_by_value_not_text(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path))
    model = view.results_model
    view.table.sortByColumn(model.column_index(COL_READS), Qt.SortOrder.AscendingOrder)
    ok_rows = [s for s in rows(view) if s not in ("site7", "site3")]
    assert ok_rows == ["site2", "site1", "site10"]  # 9,876 < 48,210 < 120,345 (文字排序會錯)


def test_no_hit_sorts_by_ratio_and_species_by_the_top_species(
    make: Factory, tmp_path: Path
) -> None:
    view = make(ngs_report(tmp_path))
    model = view.results_model
    view.table.sortByColumn(model.column_index(COL_NOHIT), Qt.SortOrder.AscendingOrder)
    ok_rows = [s for s in rows(view) if s not in ("site7", "site3")]
    assert ok_rows == ["site2", "site10", "site1"]  # 1% < 3% < 6%


def test_sorting_by_sample_header_uses_natural_order(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path))
    model = view.results_model
    view.table.sortByColumn(model.column_index(COL_SAMPLE), Qt.SortOrder.AscendingOrder)
    assert rows(view) == ["site1", "site2", "site3", "site7", "site10"]


def test_none_sorts_to_the_small_end(make: Factory, tmp_path: Path) -> None:
    outcomes = (
        ok("a", tmp_path, reads=500),
        ok("b", tmp_path, reads=None, top=None),
        ok("c", tmp_path, reads=0, top=None),
    )
    view = make(ngs_report(tmp_path, outcomes=outcomes, warnings=()))
    view.table.sortByColumn(view.results_model.column_index(COL_READS), Qt.SortOrder.AscendingOrder)
    assert rows(view) == ["b", "c", "a"]


def test_clicking_headers_sorts_but_the_action_column_ignores_clicks(
    make: Factory, tmp_path: Path
) -> None:
    view = make(ngs_report(tmp_path))
    header = view.table.results_header
    model = view.results_model

    def click(column: Column) -> None:
        section = model.column_index(column)
        x = header.sectionViewportPosition(section) + 4
        QTest.mouseClick(header.viewport(), Qt.MouseButton.LeftButton, pos=QPoint(x, 8))

    assert header.user_sorted is False  # 預設排序不畫箭頭
    before = rows(view)
    click(COL_ACTION)
    assert rows(view) == before and header.user_sorted is False
    click(COL_SAMPLE)
    assert header.user_sorted is True
    assert rows(view) == ["site1", "site2", "site3", "site7", "site10"]


# --- 失敗與沒有結果的列 ---


def test_failed_and_empty_rows_span_the_reason_from_reads_to_before_no_hit(
    make: Factory, tmp_path: Path
) -> None:
    view = make(ngs_report(tmp_path))
    model = view.results_model
    reads, nohit = model.column_index(COL_READS), model.column_index(COL_NOHIT)
    proxy = view.table.model()
    for r, sample in enumerate(rows(view)):
        span = view.table.columnSpan(r, reads)
        if sample in ("site7", "site3"):
            assert span == nohit - reads, sample
        else:
            assert span == 1, sample
    assert cell(view, "site7", COL_READS) == "BLAST step failed"
    assert cell(view, "site3", COL_READS) == "no reads merged"
    assert proxy.rowCount() == 5


def test_spans_follow_the_rows_after_sorting(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path))
    model = view.results_model
    view.table.sortByColumn(model.column_index(COL_SAMPLE), Qt.SortOrder.DescendingOrder)
    reads = model.column_index(COL_READS)
    spanned = [s for r, s in enumerate(rows(view)) if view.table.columnSpan(r, reads) > 1]
    assert sorted(spanned) == ["site3", "site7"]


def test_long_reason_is_elided_with_a_tooltip_and_short_reason_is_not(
    make: Factory, tmp_path: Path
) -> None:
    long_reason = "BLAST 步驟失敗：" + "blastn exit code 2 " * 12
    outcomes = (failed("a", long_reason), empty("b", "short"), ok("c", tmp_path))
    view = make(ngs_report(tmp_path, outcomes=outcomes, warnings=()))
    assert view.table.tooltip_for(index_of(view, "a", COL_READS)) == long_reason
    assert view.table.tooltip_for(index_of(view, "b", COL_READS)) == ""


def test_status_dot_is_painted_with_the_status_color(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path))
    image = view.table.viewport().grab().toImage()
    row_h = view.table.rowHeight(0)
    x = RES["status_pad"] + RES["status_dot"] // 2
    assert image.pixelColor(x, row_h // 2).name().upper() == tokens.ERROR  # 第一列: 失敗
    assert image.pixelColor(x, row_h + row_h // 2).name().upper() == tokens.WARNING  # 沒有結果
    assert image.pixelColor(x, 2 * row_h + row_h // 2).name().upper() == tokens.SUCCESS


def test_hovering_a_row_highlights_the_whole_row(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path))
    table = view.table
    table._set_hover(2, -1)
    image = table.viewport().grab().toImage()
    row_h = table.rowHeight(0)
    sample_col = view.results_model.column_index(COL_SAMPLE)
    x = table.columnViewportPosition(sample_col) + table.columnWidth(sample_col) - 3
    assert image.pixelColor(x, 2 * row_h + 4).name().upper() == tokens.ROW_HOVER
    assert image.pixelColor(x, 3 * row_h + 4).name().upper() == tokens.PANEL


# --- 窄表格 ---


def test_wide_table_has_separate_otu_and_species_columns(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path), width=WIDE)
    model = view.results_model
    assert not view.table.narrow
    assert not view.table.isColumnHidden(model.column_index(COL_SPECIES))
    assert cell(view, "site1", COL_OTUS) == "69"
    assert cell(view, "site1", COL_SPECIES) == "39"
    assert model.headerData(model.column_index(COL_OTUS), Qt.Orientation.Horizontal) == "OTU"


def test_narrow_table_merges_otu_and_species(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path), width=NARROW)
    model = view.results_model
    assert view.table.narrow
    assert view.table.isColumnHidden(model.column_index(COL_SPECIES))
    assert cell(view, "site1", COL_OTUS) == "69 / 39"
    assert model.headerData(model.column_index(COL_OTUS), Qt.Orientation.Horizontal) == "OTU／物種"
    view.resize(WIDE, 600)
    QApplication.processEvents()
    assert not view.table.narrow and cell(view, "site1", COL_OTUS) == "69"


def test_narrow_row_buttons_are_icon_buttons_with_a_name_tooltip(
    make: Factory, tmp_path: Path
) -> None:
    narrow = make(ngs_report(tmp_path), width=NARROW)
    assert narrow.table.tooltip_for(index_of(narrow, "site1", COL_ACTION)) == "開啟"
    assert narrow.table.tooltip_for(index_of(narrow, "site7", COL_ACTION)) == "看 Log"
    rect = narrow.table.button_rect(index_of(narrow, "site1", COL_ACTION))
    assert rect is not None and rect.width() == RES["btn_icon_w"]
    wide = make(ngs_report(tmp_path), width=WIDE)
    assert wide.table.tooltip_for(index_of(wide, "site1", COL_ACTION)) == ""  # 有字的按鈕不需要
    wide_rect = wide.table.button_rect(index_of(wide, "site1", COL_ACTION))
    assert wide_rect is not None and wide_rect.width() > RES["btn_icon_w"]


def test_compact_mode_shrinks_rows(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path))
    assert view.table.rowHeight(0) == tokens.SIZE["table_row_h"] == 32
    view.set_compact(True)
    assert view.table.rowHeight(0) == RES["row_h_compact"] == 30
    view.set_compact(False)
    assert view.table.rowHeight(0) == 32


# --- 摘要與說明行 ---


def test_summary_lists_only_nonzero_status_counts(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path))
    assert view.summary.total == "5 個樣本"
    assert [t for _dot, t in view.summary.parts] == ["完成 3", "沒有結果 1", "失敗 1"]
    all_ok = make(ngs_report(tmp_path, outcomes=(ok("a", tmp_path), ok("b", tmp_path))))
    assert [t for _dot, t in all_ok.summary.parts] == ["完成 2"]
    all_failed = make(ngs_report(tmp_path, outcomes=(failed("a"), failed("b"))))
    assert [t for _dot, t in all_failed.summary.parts] == ["失敗 2"]


def test_summary_dots_use_the_status_colors(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path))
    assert [d for d, _t in view.summary.parts] == [tokens.SUCCESS, tokens.WARNING, tokens.ERROR]


def test_warnings_and_notes_are_neutral_lines_under_the_summary(
    make: Factory, tmp_path: Path
) -> None:
    view = make(ngs_report(tmp_path))
    lines = view.notes_box.findChildren(QLabel)
    assert [w.text() for w in lines] == ["no Chinese names produced", "reference table is old"]
    assert not view.notes_box.isHidden()
    for line in lines:
        assert line.property("role") == "meta"  # 中性的 12 號小字, 沒有圖示或底色
    none = make(ngs_report(tmp_path, warnings=(), notes=()))
    assert none.notes_box.isHidden()


def test_there_is_no_warning_or_error_block_anywhere(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path))
    assert view.findChildren(Banner) == []
    roles = {w.property("role") for w in view.findChildren(QWidget)}
    assert not roles & {"warning", "error", "ok"}
    sheet = " ".join(w.styleSheet() for w in view.findChildren(QWidget))
    assert tokens.WARNING not in sheet and tokens.ERROR not in sheet


# --- 蝦虎的話 ---


def test_say_for_all_done_partial_and_all_failed(make: Factory, tmp_path: Path) -> None:
    done = make(ngs_report(tmp_path, outcomes=(ok("a", tmp_path), ok("b", tmp_path))))
    assert (said(done).mood.value, said(done).line_id) == ("done", "done-1")
    assert said(done).text == "2 個樣本都好了，辛苦了。"
    partial = make(ngs_report(tmp_path))
    assert (said(partial).mood.value, said(partial).line_id) == ("partial", "partial-1")
    assert said(partial).text.startswith("3 個完成了")
    failed_all = make(ngs_report(tmp_path, outcomes=(failed("a"), failed("b"))))
    assert said(failed_all).mood.value == "fail" and said(failed_all).line_id in (
        "fail-1",
        "fail-4",
    )


def test_say_for_a_flow_error(app: QApplication, _close_views: list[QWidget]) -> None:
    view = ResultsView("ngs")
    _close_views.append(view)
    emitted: list[bool] = []
    view.say_changed.connect(lambda: emitted.append(True))
    view.show_error("boom", "H · BLAST 比對")
    assert said(view).mood.value == "fail" and said(view).line_id in ("fail-1", "fail-2", "fail-3")
    assert emitted == [True]


def test_easter_egg_appears_only_when_the_injected_rng_says_so(
    make: Factory, tmp_path: Path
) -> None:
    outcomes = (ok("a", tmp_path), ok("b", tmp_path))
    egg = make(ngs_report(tmp_path, outcomes=outcomes), rng=EGG)
    assert said(egg).line_id.startswith("egg-") and said(egg).mood.value == "done"
    plain = make(ngs_report(tmp_path, outcomes=outcomes), rng=NO_EGG)
    assert said(plain).line_id == "done-1"
    partial_with_egg_rng = make(ngs_report(tmp_path), rng=EGG)
    assert said(partial_with_egg_rng).line_id == "partial-1"  # 只有全部完成才有彩蛋


def test_say_is_chosen_once_per_report_and_changes_only_on_the_next_show(
    app: QApplication, tmp_path: Path, _close_views: list[QWidget]
) -> None:
    class Counting:
        calls = 0

        def random(self) -> float:
            Counting.calls += 1
            return 0.0 if Counting.calls == 1 else 0.99

        def randrange(self, stop: int, /) -> int:
            return 1

    view = ResultsView("ngs", rng=Counting())
    _close_views.append(view)
    emitted: list[bool] = []
    view.say_changed.connect(lambda: emitted.append(True))
    assert view.say() is None
    report = ngs_report(tmp_path, outcomes=(ok("a", tmp_path),))
    view.show_ngs_report(report)
    first = view.say()
    assert first is not None and first.line_id == "egg-2"
    assert view.say() is first and view.say() == first  # 重複呼叫是同一句
    view.show_ngs_report(report)  # 下一次 show 才重選
    assert said(view).line_id.startswith("done-")
    assert emitted == [True, True]
    view.clear()
    assert view.say() is None and emitted == [True, True, True]


# --- 基本查詢 ---


def test_queries_before_and_after_a_report(
    app: QApplication, tmp_path: Path, _close_views: list[QWidget]
) -> None:
    view = ResultsView("ngs")
    _close_views.append(view)
    assert not view.has_content()
    assert view.sample_count() is None  # 沒有結果是 None, 不是 0
    assert view.header_fact() == ""
    assert view._stack.currentIndex() == PAGE_EMPTY
    view.show_ngs_report(ngs_report(tmp_path), 1112.0)
    assert view.has_content() and view.sample_count() == 5
    assert view.header_fact() == "用時 18:32"
    assert view._stack.currentIndex() == PAGE_REPORT
    view.show_ngs_report(ngs_report(tmp_path), None)
    assert view.header_fact() == ""  # 沒有時間就是空字串
    view.clear()
    assert not view.has_content() and view.sample_count() is None and view.header_fact() == ""
    assert view._stack.currentIndex() == PAGE_EMPTY


@pytest.mark.parametrize(
    ("seconds", "expected"),
    [(0, "0:00"), (59.4, "0:59"), (1112, "18:32"), (3599.6, "1:00:00"), (3725, "1:02:05")],
)
def test_format_elapsed(seconds: float, expected: str) -> None:
    assert format_elapsed(seconds) == expected


def test_error_state_counts_as_content_but_has_no_sample_count(
    app: QApplication, _close_views: list[QWidget]
) -> None:
    view = ResultsView("ngs")
    _close_views.append(view)
    view.show_error("boom")
    assert view.has_content() and view.sample_count() is None and view.header_fact() == ""
    assert view._stack.currentIndex() == PAGE_ERROR


def test_wrong_kind_is_rejected(app: QApplication, tmp_path: Path) -> None:
    with pytest.raises(ValueError):
        ResultsView("other")
    sanger = ResultsView("sanger")
    with pytest.raises(ValueError):
        sanger.show_ngs_report(ngs_report(tmp_path))


# --- 底部列 ---


def shown_bar(view: ResultsView, width: int = WIDE) -> QWidget:
    bar = view.bottom_bar()
    bar.setFixedSize(width, tokens.SIZE["bar_h"] - 1)
    bar.show()
    QApplication.processEvents()
    return bar


def test_ngs_bar_shows_the_result_path_and_actions(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path, result_dir=SHORT_DIR))
    bar = shown_bar(view)
    assert view.bottom_bar() is bar and view.bottom_bar() is view.bottom_bar()  # 永遠同一個元件
    assert view.path_label.full_text() == str(SHORT_DIR)
    assert view.path_label.toolTip() == ""  # 放得下就沒有 tooltip
    assert view.open_folder_button.isEnabled()
    assert (view.copy_button.text(), view.log_button.text()) == ("複製路徑", "Log")
    assert view.open_folder_button.text() == "開啟結果資料夾"
    assert view.can_open_folder()


def test_elided_path_gets_a_tooltip_only_when_elided(make: Factory, tmp_path: Path) -> None:
    deep = tmp_path / ("very_long_folder_name_" * 8)
    deep.mkdir()
    view = make(ngs_report(deep))
    shown_bar(view, WIDE)
    assert view.path_label.is_elided() and view.path_label.toolTip() == str(deep)
    view2 = make(ngs_report(tmp_path, result_dir=SHORT_DIR))
    shown_bar(view2, 2000)
    assert not view2.path_label.is_elided() and view2.path_label.toolTip() == ""


def test_open_folder_is_disabled_with_the_reason_when_nothing_is_done(
    make: Factory, tmp_path: Path
) -> None:
    view = make(ngs_report(tmp_path, outcomes=(failed("a"), empty("b"))))
    shown_bar(view)
    assert not view.open_folder_button.isEnabled() and not view.can_open_folder()
    assert view.path_label.full_text() == "沒有產生任何結果"  # 原因寫在底部列文字
    assert view.copy_button.isEnabled()
    ok_view = make(ngs_report(tmp_path))
    assert ok_view.open_folder_button.isEnabled()


def test_copy_path_puts_the_path_on_the_clipboard_and_shows_a_toast(
    make: Factory, tmp_path: Path
) -> None:
    view = make(ngs_report(tmp_path))
    shown_bar(view)
    view.copy_button.click()
    assert QApplication.clipboard().text() == str(tmp_path)
    assert view.report_host.toast.text() == "已複製"


def test_show_toast_goes_to_the_visible_bar(app: QApplication, _close_views: list[QWidget]) -> None:
    view = ResultsView("ngs")
    _close_views.append(view)
    view.show_error("boom")
    shown_bar(view)
    view.show_toast("hello")
    assert view.error_host.toast.text() == "hello"
    assert view.report_host.toast.text() == ""


def test_log_button_requests_the_log(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path))
    shown_bar(view)
    fired: list[bool] = []
    view.open_log_requested.connect(lambda: fired.append(True))
    view.log_button.click()
    assert fired == [True]


# --- 開檔 ---


def test_open_button_opens_that_samples_result_file(
    make: Factory, tmp_path: Path, recorder: Recorder
) -> None:
    view = make(ngs_report(tmp_path))
    view._activate(index_of(view, "site2"))
    assert recorder.opened == [tmp_path / "site2_zh_added.xlsx"]
    assert recorder.errors == []


def test_clicking_the_row_button_opens_the_file_and_double_click_on_it_does_not_repeat(
    make: Factory, tmp_path: Path, recorder: Recorder
) -> None:
    view = make(ngs_report(tmp_path))
    index = index_of(view, "site2", COL_ACTION)
    rect = view.table.button_rect(index)
    assert rect is not None
    QTest.mouseClick(view.table.viewport(), Qt.MouseButton.LeftButton, pos=rect.center())
    assert recorder.opened == [tmp_path / "site2_zh_added.xlsx"]
    recorder.opened.clear()
    double_click(view.table.viewport(), rect.center())
    assert len(recorder.opened) == 1  # 連按兩下 = 開一次 (第二下的雙擊事件被擋掉)


def test_double_click_on_a_row_opens_its_result(
    make: Factory, tmp_path: Path, recorder: Recorder
) -> None:
    view = make(ngs_report(tmp_path))
    index = index_of(view, "site1", COL_SAMPLE)
    double_click(view.table.viewport(), view.table.visualRect(index).center())
    assert recorder.opened == [tmp_path / "site1_zh_added.xlsx"]


def test_missing_result_file_shows_error_and_does_not_open(
    make: Factory, tmp_path: Path, recorder: Recorder
) -> None:
    view = make(ngs_report(tmp_path))
    (tmp_path / "site1_zh_added.xlsx").unlink()
    view._activate(index_of(view, "site1"))
    assert recorder.opened == []
    assert len(recorder.errors) == 1
    assert recorder.errors[0][0] == tmp_path / "site1_zh_added.xlsx"


def test_os_error_from_startfile_shows_error(
    make: Factory, tmp_path: Path, recorder: Recorder, monkeypatch: pytest.MonkeyPatch
) -> None:
    def boom(_path: object) -> None:
        raise OSError("no application associated")

    monkeypatch.setattr(results_view, "open_with_default_app", boom)
    view = make(ngs_report(tmp_path))
    view._activate(index_of(view, "site1"))
    assert len(recorder.errors) == 1
    assert "no application" in str(recorder.errors[0][1])


def test_open_error_box_carries_the_version_label(
    app: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    shown: list[str] = []
    monkeypatch.setattr(
        results_view.QMessageBox, "critical", staticmethod(lambda _p, _t, msg: shown.append(msg))
    )
    results_view.show_open_error(QWidget(), tmp_path / "x.xlsx", OSError("denied"))
    assert len(shown) == 1 and "denied" in shown[0]
    assert shown[0].rstrip().endswith(get_version_label())


def test_failed_row_requests_log_and_empty_row_does_nothing(
    make: Factory, tmp_path: Path, recorder: Recorder
) -> None:
    view = make(ngs_report(tmp_path))
    fired: list[bool] = []
    view.open_log_requested.connect(lambda: fired.append(True))
    view._activate(index_of(view, "site7"))
    assert fired == [True]
    view._activate(index_of(view, "site3"))
    assert fired == [True] and recorder.opened == []


def test_open_result_folder_opens_the_result_dir(
    make: Factory, tmp_path: Path, recorder: Recorder
) -> None:
    view = make(ngs_report(tmp_path))
    view.open_result_folder()
    view.open_folder_button.click()
    assert recorder.opened == [tmp_path, tmp_path]  # Ctrl+O 與按鈕共用同一條路


# --- Sanger ---


def test_sanger_lists_only_the_unmatched_samples(make: Factory, tmp_path: Path) -> None:
    view = make(sanger_report(tmp_path))
    assert view.summary.total == "10 個樣本"
    assert [t for _d, t in view.summary.parts] == ["有比對結果 8", "沒有結果 2"]
    assert rows(view) == ["A03_F", "B12_R"]
    assert rows(view, COL_STATUS) == ["沒有結果", "沒有結果"]
    assert rows(view, COL_REASON) == ["修剪後沒有序列，或 BLAST 沒有比對結果"] * 2
    assert view.body.currentWidget() is view.panel
    assert view.sample_count() == 10
    assert view.suffix_value.isHidden()  # Sanger 不省略名稱


def test_clicking_the_goby_on_results_swaps_lines_and_never_draws_the_egg(
    make: Factory, tmp_path: Path
) -> None:
    outcomes = (ok("a", tmp_path), ok("b", tmp_path))
    view = make(ngs_report(tmp_path, outcomes=outcomes), rng=EGG)
    assert said(view).line_id.startswith("egg-")
    view.reroll_say()  # 顯示彩蛋時點擊: 換回一般完成句 (EGG 的亂數一定會抽到彩蛋, 所以這證明點擊不抽彩蛋)
    assert said(view).line_id.startswith("done-") and said(view).mood.value == "done"
    seen = {said(view).line_id}
    for _ in range(30):
        before = said(view).line_id
        view.reroll_say()
        assert said(view).line_id != before and said(view).line_id.startswith("done-")
        seen.add(said(view).line_id)
    assert len(seen) >= 2
    partial = make(ngs_report(tmp_path), rng=FixedRng(0.5, 1))
    before = said(partial).line_id
    partial.reroll_say()
    assert said(partial).mood.value == "partial" and said(partial).line_id != before
    errored = ResultsView("ngs", rng=FixedRng(0.5, 0))
    errored.show_error("boom", "H · BLAST 比對")
    before = said(errored).line_id
    errored.reroll_say()
    assert said(errored).mood.value == "fail" and said(errored).line_id != before
    errored.deleteLater()


def test_flow_error_panel_has_a_plain_sentence_and_the_finished_steps(
    app: QApplication, _close_views: list[QWidget]
) -> None:
    view = ResultsView("ngs")
    _close_views.append(view)
    view.show_error("BLAST Database error: No alias or index file found", "H · BLAST 比對", 60.0)
    assert (
        view.error_sentence.text() == "blastn 讀不到資料庫。完成的步驟（A–G）結果還在輸出資料夾。"
    )
    view.show_error("some strange failure", "C · 品質控制")
    assert view.error_sentence.text() == "完成的步驟（A–B）結果還在輸出資料夾。"
    view.show_error("some strange failure", "A · 修剪 Primers")  # 第一步就停: 沒有完成的步驟可說
    assert view.error_sentence.text() == "下方是原始錯誤訊息，完整過程在 Log。"
    view.show_error("[Errno 28] No space left on device", None)
    assert view.error_sentence.text().startswith("磁碟空間不足。")


def test_report_without_a_path_has_no_copy_button(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path, outcomes=(failed("a"), failed("b"))))
    assert view.copy_button.isHidden()
    ok_view = make(ngs_report(tmp_path))
    assert not ok_view.copy_button.isHidden()


def test_number_columns_keep_their_width_when_everything_failed(
    make: Factory, tmp_path: Path
) -> None:
    """全部失敗時表頭不漂移: 數字欄寬取內容與範本文字中較寬的"""
    all_failed = make(ngs_report(tmp_path, outcomes=(failed("a"), failed("b"))))
    normal = make(ngs_report(tmp_path))
    for view in (all_failed, normal):
        view.resize(WIDE, 600)
        view._fit()
    for column in (COL_READS, COL_OTUS, COL_SPECIES, COL_NOHIT):
        index = all_failed.results_model.column_index(column)
        assert all_failed.table.columnWidth(index) >= normal.table.columnWidth(index) - 1, column


def test_sanger_all_matched_replaces_the_table_with_one_line(make: Factory, tmp_path: Path) -> None:
    view = make(sanger_report(tmp_path, unmatched=()))
    assert view.body.isHidden()  # 全部有結果: 沒有表格, 也沒有另一句重複的說明
    assert [t for _d, t in view.summary.parts] == [
        "有比對結果 10"
    ]  # 只列非 0, 與 NGS 同一個摘要元件


def test_sanger_bar_has_both_open_buttons(
    make: Factory, tmp_path: Path, recorder: Recorder
) -> None:
    view = make(sanger_report(tmp_path))
    shown_bar(view)
    assert view.path_label.full_text() == str(tmp_path / "result_zh.xlsx")
    assert view.open_file_button is not None
    assert view.open_file_button.text() == "開啟結果檔"
    assert view.open_folder_button.text() == "開啟資料夾"
    view.open_file_button.click()
    view.open_folder_button.click()
    assert recorder.opened == [tmp_path / "result_zh.xlsx", tmp_path]


def test_ngs_bar_opens_the_report_only_when_it_was_written(
    make: Factory, tmp_path: Path, recorder: Recorder
) -> None:
    html = tmp_path / "report.html"
    html.write_text("<!DOCTYPE html>", encoding="utf-8")
    view = make(ngs_report(tmp_path, report_html=html))
    shown_bar(view)
    assert view.report_button is not None and view.report_button.isVisible()
    assert view.report_button.text() == "報告"
    view.report_button.click()
    assert recorder.opened == [html]
    # 報告沒有產生 (原因在注意事項): 入口不顯示, 不留一顆按了會失敗的按鈕
    missing = make(ngs_report(tmp_path, warnings=("報告沒有產生：disk full",)))
    shown_bar(missing)
    assert missing.report_button is not None and not missing.report_button.isVisible()
    sanger = make(sanger_report(tmp_path))
    assert sanger.report_button is None  # Sanger 結果頁不動


def test_sanger_without_chinese_version_opens_the_plain_result(
    make: Factory, tmp_path: Path, recorder: Recorder
) -> None:
    view = make(sanger_report(tmp_path, zh=False))
    assert view.open_file_button is not None
    view.open_file_button.click()
    assert recorder.opened == [tmp_path / "result.xlsx"]
    assert view.path_label.full_text() == str(tmp_path / "result.xlsx")


# --- 流程錯誤 ---


def test_error_panel_and_bar(app: QApplication, _close_views: list[QWidget]) -> None:
    view = ResultsView("ngs")
    _close_views.append(view)
    view.resize(WIDE, 600)
    raw = "BLAST Database error\nExit code: 2"
    view.show_error(raw, "H · BLAST 比對")
    view.show()
    shown_bar(view)
    assert view.error_title.text() == "分析在 H · BLAST 比對 中斷"
    assert view.error_text.toPlainText() == raw
    assert view.error_text.isReadOnly()
    assert isinstance(view.error_text, QPlainTextEdit)
    assert view.error_text.textInteractionFlags() & Qt.TextInteractionFlag.TextSelectableByMouse
    assert set(view.error_text.font().families()) & {"Cascadia Mono", "Consolas"}
    assert view.error_status.parts == [
        ("strong", "已停止"),
        ("muted", "停在 H · BLAST 比對"),
    ]
    assert view._stack.currentIndex() == PAGE_ERROR
    view.show_error("x", None, 768.0)
    assert view.error_title.text() == "分析中斷"
    assert view.error_status.parts == [("strong", "已停止"), ("muted", "已執行 12:48")]
    assert view.header_fact() == "用時 12:48"  # 標頭右側也有用時


def test_error_buttons_emit_the_three_signals_and_copy_the_message(
    app: QApplication, _close_views: list[QWidget]
) -> None:
    view = ResultsView("ngs")
    _close_views.append(view)
    view.show_error("raw message", "H · BLAST 比對")
    view.show()
    shown_bar(view)
    fired: list[str] = []
    view.open_log_requested.connect(lambda: fired.append("log"))
    view.report_problem_requested.connect(lambda: fired.append("report"))
    view.back_requested.connect(lambda: fired.append("back"))
    view.error_log_button.click()
    view.error_report_button.click()
    view.back_button.click()
    view.error_bar_log.click()
    assert fired == ["log", "report", "back", "log"]
    view.error_copy_button.click()
    assert QApplication.clipboard().text() == "raw message"
    assert view.error_host.toast.text() == "已複製"


def test_error_box_height_stays_within_limits(
    app: QApplication, _close_views: list[QWidget]
) -> None:
    view = ResultsView("ngs")
    _close_views.append(view)
    view.show_error("one line")
    short = view.error_text.height()
    view.show_error("\n".join(f"line {i}" for i in range(50)))
    tall = view.error_text.height()
    assert (
        short
        < tall
        <= short + (RES["err_raw_max_lines"]) * view.error_text.fontMetrics().lineSpacing()
    )


# --- tooltip 允許清單 (只有被省略的文字、被縮寫的內容與純圖示鈕) ---


def test_every_tooltip_is_on_the_allowed_list(make: Factory, tmp_path: Path) -> None:
    long_name = "S" * 80
    outcomes = (
        ok(long_name, tmp_path),
        ok("site1", tmp_path),
        failed("site7", "x" * 300),
        empty("site3"),
    )
    allowed: set[str] = {long_name, "x" * 300, "開啟", "看 Log", str(SHORT_DIR)}
    allowed |= {results_view.species_tooltip(o) for o in outcomes}
    for width in (NARROW, WIDE, 1100):
        view = make(
            ngs_report(tmp_path, outcomes=outcomes, warnings=(), notes=(), result_dir=SHORT_DIR),
            width=width,
        )
        shown_bar(view, width)
        found = {w.toolTip() for w in [view, *view.findChildren(QWidget)] if w.toolTip()}
        proxy = view.table.model()
        for r in range(proxy.rowCount()):
            for c in range(proxy.columnCount()):
                tip = view.table.tooltip_for(proxy.index(r, c))
                if tip:
                    found.add(tip)
        assert found <= allowed, found - allowed


def test_no_tooltip_on_ordinary_cells_and_buttons(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path, warnings=(), notes=(), result_dir=SHORT_DIR), width=1100)
    shown_bar(view, 1100)
    proxy = view.table.model()
    columns = view.results_model.columns
    for r in range(proxy.rowCount()):
        for c, column in enumerate(columns):
            if column in (COL_STATUS, COL_OTUS, COL_SPECIES, COL_NOHIT, COL_ACTION):
                assert view.table.tooltip_for(proxy.index(r, c)) == ""
    for widget in view.bottom_bar().findChildren(QWidget):
        assert widget.toolTip() == ""


# --- 英文 ---


def test_english_interface_has_no_chinese(make: Factory, tmp_path: Path) -> None:
    i18n.set_language("en")
    outcomes = (
        ok("site1", tmp_path),
        failed("site7", "BLAST step failed"),
        empty("site3", "no reads merged"),
    )
    view = make(
        ngs_report(tmp_path, outcomes=outcomes, warnings=("w",), notes=("n",)), width=NARROW
    )
    shown_bar(view, NARROW)
    assert view.say() is not None and not CJK.search(said(view).text)
    assert not CJK.search(view.header_fact()) and view.header_fact() == "Took 18:32"
    found = texts(view) + texts(view.bottom_bar())
    assert not [t for t in found if CJK.search(t)], [t for t in found if CJK.search(t)]
    assert cell(view, "site1", COL_TOP).startswith("Planiliza macrolepis 41%")  # 英文一律學名
    # 「主要物種」欄放不下完整表頭時改用短版, 放不放得下取決於字型寬度 (Linux 的字型較寬)
    assert "Status" in found and {"Top species by reads", "Top species"} & set(found)
    sanger = make(sanger_report(tmp_path), width=NARROW)
    shown_bar(sanger, NARROW)
    assert not [t for t in texts(sanger) + texts(sanger.bottom_bar()) if CJK.search(t)]
    err = ResultsView("ngs")
    err.show_error("raw", "H · BLAST")
    assert not [t for t in texts(err) + texts(err.bottom_bar()) if CJK.search(t)]


def test_retranslate_keeps_the_report_and_the_same_line(make: Factory, tmp_path: Path) -> None:
    view = make(ngs_report(tmp_path))
    bar = view.bottom_bar()
    before = view.say()
    i18n.set_language("en")
    view.retranslate()
    after = view.say()
    assert after is not None and before is not None and after.line_id == before.line_id
    assert not CJK.search(after.text)
    assert view.summary.total == "5 samples" and view.has_content()
    assert rows(view)[0] == "site7"
    # 一開始就建好的字 (按鈕、說明) 也要跟著換, 底部列仍是同一個元件
    assert view.bottom_bar() is bar
    assert view.copy_button.text() == "Copy path"
    assert view.open_folder_button.text() == "Open results folder"
    assert view.suffix_caption.text() == "Common suffix"


def test_error_box_has_no_needless_scrollbar_for_a_few_lines(
    app: QApplication, _close_views: list[QWidget]
) -> None:
    view = ResultsView("ngs")
    _close_views.append(view)
    view.resize(NARROW, 500)
    raw = "BLAST Database error\n[12S_fish_v3] in search path\nCommand: blastn -query site1\nExit code: 2"
    view.show_error(raw, "H")
    view.show()
    QApplication.processEvents()
    assert view.error_text.verticalScrollBar().maximum() == 0
    view.show_error("\n".join(f"line {i}" for i in range(40)), "H")
    QApplication.processEvents()
    assert view.error_text.verticalScrollBar().maximum() > 0  # 超過上限的長原文才捲動
