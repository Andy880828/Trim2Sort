"""NGS 分析報告 (src/report.py): report.html

會悄悄出錯的地方: 報告的數字與 summary.xlsx 不同 (另算了一套)、堆疊圖漏掉一段 (比例看起來對但讀數消失)、
沒有結果的樣本在熱圖畫成「沒有」(把沒有資料當成 0)、報告引用外部資源 (離線打不開)、
報告失敗拖垮整批分析、上一次的報告殘留。
"""

from datetime import datetime
import html
from html.parser import HTMLParser
from itertools import pairwise
import math
from pathlib import Path
import re

import pandas as pd
import pytest

from src import ngs, report, summary
from src.primers import DEFAULT_SET
from src.utils.i18n import set_language, tr
from tests.test_summary import BLAST_S1, BLAST_S2, COUNTS, OTU_S1, OTU_S2, Run, _ngs_run, _reference

CJK = re.compile(r"[㐀-鿿]")


class Parsed(HTMLParser):
    """抽出表格 (依 class) 與帶 data-* 的圖形元素"""

    def __init__(self, text: str) -> None:
        super().__init__()
        self.tables: dict[str, list[list[str]]] = {}
        self.marks: list[dict[str, str]] = []
        self._table: str | None = None
        self._row: list[str] | None = None
        self._cell: str | None = None
        self.feed(text)

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        values = {key: value or "" for key, value in attrs}
        if tag == "table":
            self._table = values.get("class", "")
            self.tables[self._table] = []
        elif tag == "tr" and self._table is not None:
            self._row = []
        elif tag in ("td", "th") and self._row is not None:
            self._cell = ""
        elif any(key.startswith("data-") for key in values):
            self.marks.append({"tag": tag, **values})

    def handle_endtag(self, tag: str) -> None:
        if tag in ("td", "th") and self._row is not None and self._cell is not None:
            self._row.append(self._cell.strip())
            self._cell = None
        elif tag == "tr" and self._table is not None and self._row is not None:
            self.tables[self._table].append(self._row)
            self._row = None
        elif tag == "table":
            self._table = None

    def handle_data(self, data: str) -> None:
        if self._cell is not None:
            self._cell += data


def _render(data: summary.Summary) -> str:
    context = report.ReportContext(
        datetime(2026, 12, 13, 9, 0), datetime(2026, 12, 13, 9, 5), Path("out")
    )
    return report.render_report(data, context)


@pytest.fixture
def mixed(tmp_path: Path) -> summary.Summary:
    """四個樣本: 完成、失敗、沒有結果、完成 (與 test_summary 的 mixed 相同)"""
    run = Run(tmp_path, _reference())
    run.ok("S1", BLAST_S1, OTU_S1, COUNTS)
    run.stopped("S2-failed", ngs.SampleStatus.FAILED, "C_quality", COUNTS)
    run.stopped("S3-empty", ngs.SampleStatus.EMPTY, "E_uniques", {**COUNTS, "uniques": 0})
    run.ok("S4", BLAST_S2, OTU_S2, COUNTS)
    return run.write().data


def _number(text: str) -> int | str:
    return int(text.replace(",", "")) if text.replace(",", "").isdigit() else text


# ---------- 數字與 summary 相同 ----------


def test_tables_show_the_summary_numbers(mixed: summary.Summary) -> None:
    page = Parsed(_render(mixed))
    steps = page.tables["steps"][1:]
    assert [row[0] for row in steps] == mixed.sample_names
    for row, counts in zip(steps, mixed.steps, strict=True):
        assert [_number(cell) for cell in row[2:]] == [
            counts[column.key] for column in summary.STEP_COLUMNS
        ]
    samples = page.tables["samples"][1:]
    by_name = {row[0]: row for row in samples}
    assert by_name["S1"][2:5] == ["21", "5", "1"]  # 讀數、OTU (Zotu1–5)、物種 (Aus bus)
    assert by_name["S1"][6:] == ["1", "5%"]  # NO HIT 讀數與比例
    # 沒有結果的樣本: 數字是「—」(沒有算), 不是 0; 原因寫出來
    assert by_name["S2-failed"][2:5] == [summary.NOT_COUNTED] * 3
    assert "原因" in by_name["S2-failed"][5]
    assert by_name["S3-empty"][6:] == [summary.NOT_COUNTED] * 2


def _bars(page: Parsed) -> dict[str, list[dict[str, str]]]:
    bars: dict[str, list[dict[str, str]]] = {}
    for mark in page.marks:
        if mark["tag"] == "rect" and "data-total" in mark:
            bars.setdefault(mark["data-sample"], []).append(mark)
    return bars


def test_stacked_bars_account_for_every_read(mixed: summary.Summary) -> None:
    """每個樣本各段讀數加總 = 寬表該欄加總 (= 總讀數); 沒有結果的樣本是虛線框, 不是空白的長條"""
    bars = _bars(Parsed(_render(mixed)))
    assert list(bars) == mixed.sample_names
    for column, name in enumerate(mixed.sample_names):
        cells = [row[column] for row in mixed.species_reads] + [
            row[column] for _, row in mixed.totals
        ]
        if mixed.samples[column].table is None:
            assert [mark["data-total"] for mark in bars[name]] == [summary.NOT_COUNTED]
            continue
        expected = sum(value or 0 for value in cells)
        assert sum(int(mark["data-reads"]) for mark in bars[name]) == expected
        segments = {mark["data-segment"]: int(mark["data-reads"]) for mark in bars[name]}
        for label, row in mixed.totals:
            assert segments.get(label, 0) == (row[column] or 0)


def test_stack_colours_go_to_species_by_share_not_by_total_reads() -> None:
    """讀數少的樣本的主要物種也要有顏色: 依各樣本比例加總排, 不是依總讀數 (否則小樣本整條是「其他」)"""
    reads = (
        (90_000, 0),  # 大樣本的第一名: 比例 0.9
        (10_000, 0),  # 大樣本的第二名: 比例 0.1, 總讀數卻比小樣本的第一名多
        (0, 900),  # 小樣本的第一名: 比例 0.9
        (None, 100),  # 沒有值當成 0
    )
    assert report.share_order(reads, [100_000, 1_000]) == [0, 2, 1, 3]
    # 沒有結果的樣本 (總讀數 0) 不參與, 也不會除以 0
    assert report.share_order(reads, [100_000, 0]) == [0, 1, 2, 3]


def test_other_species_segment_sums_the_species_beyond_the_top(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(report, "STACK_TOP_SPECIES", 1)
    run = Run(tmp_path, None)
    run.ok("S1", BLAST_S1, OTU_S1, COUNTS)
    run.ok("S4", BLAST_S2, OTU_S2, COUNTS)
    data = run.write().data
    comp = report.composition(data)
    assert comp.other_count == len(data.species) - 1
    top = data.species.index(comp.segments[0].key)
    other = [segment.key for segment in comp.segments].index(report.OTHER_KEY)
    for column, values in enumerate(comp.values):
        assert values is not None
        rest = [row for index, row in enumerate(data.species_reads) if index != top]
        assert values[other] == sum(row[column] or 0 for row in rest)
    assert tr("其他物種（{count} 個）", count=comp.other_count) in _render(data)


def test_heatmap_marks_missing_samples_as_no_data_not_absent(mixed: summary.Summary) -> None:
    cells = [mark for mark in Parsed(_render(mixed)).marks if "data-state" in mark]
    assert cells
    names = mixed.sample_names
    for mark in cells:
        column = names.index(mark["data-sample"])
        row = mixed.species.index(mark["data-species"])
        value = mixed.species_reads[row][column]
        expected = "nodata" if value is None else "present" if value > 0 else "absent"
        assert mark["data-state"] == expected, mark
    states = {(m["data-sample"], m["data-state"]) for m in cells}
    assert ("S2-failed", "nodata") in states and ("S2-failed", "absent") not in states
    assert ("S1", "absent") in states  # Bus cus 只在 S4


def test_heatmap_row_order_and_limit(monkeypatch: pytest.MonkeyPatch) -> None:
    data = _synthetic(samples=5, species=80)
    order = report.presence_order(data)

    def present(index: int) -> int:
        return sum(1 for value in data.species_reads[index] if value)

    assert [present(i) for i in order] == sorted((present(i) for i in order), reverse=True)
    svg, omitted = report.heatmap_chart(data)
    assert omitted == 80 - report.HEATMAP_MAX_SPECIES
    drawn = {mark["data-species"] for mark in Parsed(svg).marks if "data-state" in mark}
    assert drawn == {data.species[i] for i in order[: report.HEATMAP_MAX_SPECIES]}
    page = _render(data)
    assert f"省略 {omitted} 個" in page and "summary.xlsx" in page


# ---------- 累積曲線 ----------


def test_accumulation_curve_counts_distinct_species_of_finished_samples(
    mixed: summary.Summary,
) -> None:
    acc = report.accumulation(mixed)
    assert acc.samples == ("S1", "S4")  # 失敗與沒有結果的樣本不計
    assert acc.in_order == (1, 2)  # S1: Aus bus; S4 多了 Bus cus
    assert acc.mean[-1] == 2  # 全部樣本都加進來時, 不論順序都是全部的物種
    assert report.accumulation(mixed) == acc  # 固定種子: 結果可重現
    polylines = {
        m["data-series"]: m["data-values"]
        for m in Parsed(_render(mixed)).marks
        if "data-series" in m
    }
    assert polylines["order"] == "1,2"


def test_single_sample_has_no_accumulation_curve(tmp_path: Path) -> None:
    run = Run(tmp_path, None)
    run.ok("only", BLAST_S1, OTU_S1, COUNTS)
    page = _render(run.write().data)
    assert "data-series" not in page
    assert "累積曲線至少要兩個樣本" in page
    assert 'data-segment="Aus bus"' in page  # 堆疊圖與熱圖照畫


def test_all_failed_still_gives_a_report_without_figures(tmp_path: Path) -> None:
    run = Run(tmp_path, None)
    for name in ("A", "B"):
        run.stopped(name, ngs.SampleStatus.FAILED, "A_primer_trimming", COUNTS)
    page = _render(run.write().data)
    assert "<svg" not in page
    assert page.count("沒有任何完成的樣本，沒有畫圖。") == 2
    assert "累積曲線至少要兩個樣本" in page
    rows = Parsed(page).tables["samples"][1:]
    assert [row[1] for row in rows] == ["失敗", "失敗"]


# ---------- 版面: 長名稱、很多樣本 ----------


def test_long_names_are_shortened_with_the_full_name_kept() -> None:
    long_name = "Station-01_" + "very-long-sample-name-" * 4
    assert report.fit_text("3CH", 100) == "3CH"
    short = report.fit_text(long_name, 120)
    assert short.endswith("…") and report.text_width(short) <= 120
    assert report.fit_text("大斑裸胸鯙 Gymnothorax favagineus", 60).endswith("…")
    data = _synthetic(samples=3, species=4, long_names=True)
    page = _render(data)
    for name in data.sample_names:
        assert f"<title>{name}</title>" in page  # 被省略的名稱完整留在 title


def test_slanted_sample_names_stay_inside_the_chart() -> None:
    """斜放的樣本名不可超出圖的左緣 (實測: 12 個長名稱的樣本, 第一條的名稱被截掉前半)"""
    data = _synthetic(samples=12, species=20, long_names=True)
    svg = report.stacked_chart(data)
    slanted = re.findall(
        r'<text transform="translate\(([\d.]+),[\d.]+\) rotate\(-45\)"[^>]*>'
        r"<title>[^<]*</title>([^<]*)</text>",
        svg,
    )
    assert len(slanted) == 12
    for anchor, shown in slanted:
        left = float(anchor) - report.text_width(html.unescape(shown)) * report._SLANT_COS
        assert left >= 0, (shown, left)
    assert any(shown.endswith("…") for _, shown in slanted)


def test_many_samples_switch_to_horizontal_bars() -> None:
    data = _synthetic(samples=report.HORIZONTAL_FROM, species=200)
    svg = report.stacked_chart(data)
    widths = [float(m["width"]) for m in Parsed(svg).marks if m.get("data-segment")]
    heights = [float(m["height"]) for m in Parsed(svg).marks if m.get("data-segment")]
    assert max(heights) < 12 < max(widths)  # 橫向: 每列一個樣本
    match = re.search(r'height="([\d.]+)"', svg)
    assert match is not None
    height = float(match.group(1))
    assert height > report.HORIZONTAL_FROM * 15  # 圖跟著樣本數變高
    assert len(report.composition(data).segments) <= report.STACK_TOP_SPECIES + 4


# ---------- 離線、語言 ----------


def test_report_loads_no_external_resource(mixed: summary.Summary) -> None:
    page = _render(mixed)
    assert not re.search(r"https?://", page)
    assert not re.search(r'\b(?:src|href)\s*=\s*"(?!#)', page)
    assert not re.search(r"url\((?!#)", page)
    assert not re.search(r"<(?:script|link|img|iframe|object)\b", page, re.IGNORECASE)
    assert re.search(r"@import", page) is None


def test_english_interface_gives_an_english_report(tmp_path: Path) -> None:
    set_language("en")
    try:
        run = Run(tmp_path, None)
        run.ok("S", BLAST_S1, OTU_S1, COUNTS)
        run.stopped("F", ngs.SampleStatus.FAILED, "B_merged", COUNTS, detail="vsearch failed")
        run.ok("T", BLAST_S2, OTU_S2, COUNTS)
        page = _render(run.write().data)
    finally:
        set_language("zh")
    assert '<html lang="en">' in page
    # 方法段落刻意中英各一段; 其他地方不可夾中文
    without_zh_methods = re.sub(r'<p lang="zh-Hant">.*?</p>', "", page, flags=re.S)
    without_zh_methods = without_zh_methods.replace("中文", "")  # 語言名稱原文
    assert not CJK.search(without_zh_methods), CJK.findall(without_zh_methods)[:10]


# ---------- 色盤 (黑白列印與色覺辨認障礙) ----------

# Machado, Oliveira & Fernandes 2009, severity 1.0 (線性 RGB)
_CVD = {
    "protan": (
        (0.152286, 1.052583, -0.204868),
        (0.114503, 0.786281, 0.099216),
        (-0.003882, -0.048116, 1.051998),
    ),
    "deutan": (
        (0.367322, 0.860646, -0.227968),
        (0.280085, 0.672501, 0.047413),
        (-0.011820, 0.042940, 0.968881),
    ),
}


def _linear(color: str) -> tuple[float, float, float]:
    channels = [int(color[i : i + 2], 16) / 255 for i in (1, 3, 5)]
    r, g, b = (c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4 for c in channels)
    return r, g, b


def _oklab(rgb: tuple[float, float, float]) -> tuple[float, float, float]:
    r, g, b = rgb
    l_ = math.cbrt(0.4122214708 * r + 0.5363325363 * g + 0.0514459929 * b)
    m_ = math.cbrt(0.2119034982 * r + 0.6806995451 * g + 0.1073969566 * b)
    s_ = math.cbrt(0.0883024619 * r + 0.2817188376 * g + 0.6299787005 * b)
    return (
        0.2104542553 * l_ + 0.7936177850 * m_ - 0.0040720468 * s_,
        1.9779984951 * l_ - 2.4285922050 * m_ + 0.4505937099 * s_,
        0.0259040371 * l_ + 0.7827717662 * m_ - 0.8086757660 * s_,
    )


def _simulate(color: str, kind: str) -> tuple[float, float, float]:
    rgb = _linear(color)
    matrix = _CVD[kind]
    r, g, b = (
        min(1.0, max(0.0, sum(m * c for m, c in zip(row, rgb, strict=True)))) for row in matrix
    )
    return r, g, b


def test_adjacent_species_colours_stay_apart_in_grey_and_colour_blindness() -> None:
    colors = report.SPECIES_COLORS
    assert len(set(colors)) == len(colors) == report.STACK_TOP_SPECIES
    for a, b in pairwise(colors):
        grey = abs(_oklab(_linear(a))[0] - _oklab(_linear(b))[0]) * 100
        assert grey >= 20, (a, b, grey)  # 黑白列印: 相鄰兩段的明度差
        for kind in _CVD:
            delta = math.dist(_oklab(_simulate(a, kind)), _oklab(_simulate(b, kind))) * 100
            assert delta >= 20, (a, b, kind, delta)


# ---------- 掛接點 ----------


def test_run_attaches_the_report(tmp_path: Path) -> None:
    result = _ngs_run(
        tmp_path, ngs.AnalysisReport(outcomes=(), warnings=(), result_dir=tmp_path)
    ).run()
    assert result.report_html is not None and result.report_html.name == ngs.REPORT_HTML
    assert result.report_html.read_text(encoding="utf-8").startswith("<!DOCTYPE html>")
    assert result.warnings == ()


def test_report_failure_is_a_warning_and_keeps_the_summary(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def broken(*_args: object) -> Path:
        raise PermissionError("disk is read-only")

    monkeypatch.setattr(report, "write_ngs_report", broken)
    outcome = ngs.SampleOutcome("S", ngs.SampleStatus.OK, reads=3)
    base = ngs.AnalysisReport(outcomes=(outcome,), warnings=(), result_dir=tmp_path)
    result = _ngs_run(tmp_path, base).run()
    assert result.outcomes == (outcome,)
    assert result.summary_xlsx is not None and result.summary_xlsx.is_file()
    assert result.report_html is None
    assert len(result.warnings) == 1
    assert "報告沒有產生" in result.warnings[0] and "read-only" in result.warnings[0]


def test_summary_failure_also_says_the_report_was_not_written(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def broken(*_args: object) -> summary.SummaryFiles:
        raise PermissionError("disk is read-only")

    monkeypatch.setattr(summary, "write_summary", broken)
    base = ngs.AnalysisReport(outcomes=(), warnings=(), result_dir=tmp_path)
    result = _ngs_run(tmp_path, base).run()
    assert result.report_html is None and not (tmp_path / "out" / ngs.REPORT_HTML).exists()
    assert "彙整表沒有產生" in result.warnings[0]
    assert result.warnings[1] == "報告沒有產生：彙整表沒有產生"


def test_new_run_clears_the_previous_report(tmp_path: Path) -> None:
    assert ngs.REPORT_HTML in ngs.SUMMARY_FILES
    (tmp_path / ngs.REPORT_HTML).write_text("上一次", encoding="utf-8")
    ngs.prepare_output_folders(tmp_path)
    assert not (tmp_path / ngs.REPORT_HTML).exists()


# ---------- 合成資料 ----------


def _synthetic(samples: int, species: int, long_names: bool = False) -> summary.Summary:
    """直接組 Summary: 每個樣本有固定一組物種; 第 2 個樣本 (索引 1) 沒有結果"""
    folders = {name: Path("out") / name for name in ngs.OUTPUT_FOLDERS}
    names = [
        f"S{i:02d}_" + ("very-long-sample-name-BXA66618-1231_L1" * 2 if long_names else "x")
        for i in range(samples)
    ]
    species_names = [f"Genus{i:03d} species{i:03d}" for i in range(species)]
    data_samples = []
    columns: list[dict[int, int] | None] = []
    for index, name in enumerate(names):
        files = ngs.SampleFiles.plan(ngs.Sample(name, Path("r1"), Path("r2")), folders)
        if index == 1:
            outcome = ngs.SampleOutcome(name, ngs.SampleStatus.FAILED, "x", stopped_at="B_merged")
            data_samples.append(summary.SampleData(files, outcome, None))
            columns.append(None)
            continue
        column = {i: 10 + (i * 7 + index) % 50 for i in range(species) if (i + index) % 3}
        outcome = ngs.SampleOutcome(name, ngs.SampleStatus.OK, reads=sum(column.values()))
        data_samples.append(summary.SampleData(files, outcome, pd.DataFrame()))
        columns.append(column)
    reads = [[None if c is None else c.get(i, 0) for c in columns] for i in range(species)]
    order = sorted(range(species), key=lambda i: (-sum(v or 0 for v in reads[i]), species_names[i]))
    empty = tuple(None if c is None else 0 for c in columns)
    steps = tuple(
        {column.key: summary.NOT_COUNTED for column in summary.STEP_COLUMNS} for _ in names
    )
    facts = summary.MethodFacts(samples, DEFAULT_SET, 20, 150, "DB", {}, None, None)
    return summary.Summary(
        samples=tuple(data_samples),
        species=tuple(species_names[i] for i in order),
        species_reads=tuple(tuple(reads[i]) for i in order),
        totals=((summary.UNNAMED_LABEL, empty), ("*FILTERED*", empty), ("*NO HIT*", empty)),
        steps=steps,
        long=pd.DataFrame(columns=pd.Index(summary.LONG_COLUMNS)),
        lookup={},
        dupes=(),
        facts=facts,
        has_reference=False,
        problems=(),
    )
