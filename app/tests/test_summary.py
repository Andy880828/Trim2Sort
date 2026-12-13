"""跨樣本彙整 (src/summary.py): summary.xlsx 與 summary_long.csv

會悄悄出錯的地方: 寬表的讀數被重複計算或漏掉 (每欄加總 ≠ 樣本總讀數)、沒有算到的格子寫成 0、
失敗的樣本整欄消失、彙整失敗拖垮整批分析、上一次的彙整檔殘留。
"""

import dataclasses
import json
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
import pandas as pd
import pytest

from src import ngs, summary
from src.primers import DEFAULT_SET
from src.utils.excel_utils import STAT_DUPE, STAT_FILTERED, STAT_NO_HIT, Reference
from src.utils.i18n import set_language, tr
from src.utils.tools import ToolOrigin, ToolStatus
from tests.test_ngs_flow import _undeletable

# 樣本 → (BLAST 輸出, OTU 表); 讀數設計成每種 Stat 都有, 且有 N/A 與 DUPE
BLAST_S1 = (
    "Zotu1\t99.0\t100\tAus bus\tA1\n"
    "Zotu1\t98.0\t100\tAus cus\tA2\n"  # 同屬的 *DUPE*
    "Zotu2\t99.0\t100\tAus bus\tA1\n"
    "Zotu3\t90.0\t100\tDus eus\tA3\n"  # *FILTERED* (帶讀數)
    "Zotu4\t99.0\t100\tN/A\tA4\n"  # 學名查不到的代表列
)
OTU_S1 = "#OTU ID\tS\nZotu1\t10\nZotu2\t5\nZotu3\t3\nZotu4\t2\nZotu5\t1\n"  # Zotu5: *NO HIT*
BLAST_S2 = (
    "Zotu1\t100.0\t100\tBus cus\tB1\n"
    "Zotu1\t99.0\t100\tCus dus\tB2\n"  # 不同屬、對照表同科的 *DUPE*
    "Zotu1\t90.0\t100\tEus fus\tB3\n"  # 已有代表列的 *FILTERED*: 沒有讀數
    "Zotu2\t99.0\t100\tAus bus\tA1\n"
)
OTU_S2 = "#OTU ID\tS\nZotu1\t50\nZotu2\t4\n"


def _reference() -> Reference:
    species = pd.DataFrame(
        {
            "Family": ["Aidae", "Bidae", "Bidae"],
            "Family_cn": ["甲科", "乙科", "乙科"],
            "Scientific_name": ["Aus bus", "Bus cus", "Cus dus"],
            "Scientific_name_cn": ["甲魚", "乙魚", None],
        }
    )
    return Reference(path=Path("ref_test.xlsx"), species=species, genera=None, generated_at=None)


def _fastq(path: Path, count: int) -> None:
    path.write_text("".join(f"@r{i}\nACGT\n+\nIIII\n" for i in range(count)), encoding="utf-8")


def _fasta(path: Path, count: int) -> None:
    path.write_text("".join(f">s{i};size=1\nACGT\n" for i in range(count)), encoding="utf-8")


class Run:
    """在 tmp_path 底下擺出各樣本各步驟的輸出檔, 結果檔用真正的 _write_result 寫"""

    def __init__(self, tmp_path: Path, reference: Reference | None) -> None:
        config = ngs.NGSConfig()
        config.ref_path = ""
        self.outputs = tmp_path / "out"
        self.processor = ngs.NGSProcessor(
            cutadapt_path="",
            vsearch_path="",
            blastn_path="",
            database_path="",
            database_selector="(Combined) MyDB",
            config=config,
            folders={name: tmp_path / "out" / name for name in ngs.OUTPUT_FOLDERS},
        )
        for folder in self.processor.folders.values():
            folder.mkdir(parents=True, exist_ok=True)
        self.processor.reference = reference
        self.planned: list[ngs.SampleFiles] = []
        self.outcomes: list[ngs.SampleOutcome] = []

    def files(self, name: str) -> ngs.SampleFiles:
        sample = ngs.Sample(name, Path(f"{name}_R1.fastq"), Path(f"{name}_R2.fastq"))
        files = ngs.SampleFiles.plan(sample, self.processor.folders)
        self.planned.append(files)
        return files

    def through(self, files: ngs.SampleFiles, last: str, counts: dict[str, int]) -> None:
        """寫出 A 到 last (含) 各步的輸出檔"""
        writers = {
            "A_primer_trimming": lambda: (
                files.trim_report.parent.mkdir(exist_ok=True),
                files.trim_report.write_text(
                    json.dumps({"read_counts": {"input": counts["input"]}}), encoding="utf-8"
                ),
                _fastq(files.trimmed_r1, counts["trimmed"]),
                _fastq(files.trimmed_r2, counts["trimmed"]),
            ),
            "B_merged": lambda: _fastq(files.merged, counts["merged"]),
            "C_quality": lambda: _fastq(files.quality, counts["quality"]),
            "D_length": lambda: _fasta(files.length, counts["length"]),
            "E_uniques": lambda: _fasta(files.uniques, counts["uniques"]),
            "F_OTUs": lambda: _fasta(files.zotus, counts["zotus"]),
        }
        for folder in ngs.OUTPUT_FOLDERS:
            if folder in writers:
                writers[folder]()
            if folder == last:
                return

    def ok(self, name: str, blast: str, otu: str, counts: dict[str, int]) -> ngs.SampleOutcome:
        files = self.files(name)
        self.through(files, "F_OTUs", counts)
        files.otu_table.write_text(otu, encoding="utf-8")
        files.blast.write_text(blast, encoding="utf-8")
        self.processor._write_result(files)
        outcome = self.processor._results[name]
        self.outcomes.append(outcome)
        return outcome

    def stopped(
        self,
        name: str,
        status: ngs.SampleStatus,
        at: str,
        counts: dict[str, int],
        detail: str = "原因",
    ) -> None:
        files = self.files(name)
        self.through(files, at, counts)
        self.outcomes.append(ngs.SampleOutcome(name, status, detail, stopped_at=at))

    def write(self, **changes: object) -> summary.SummaryFiles:
        facts = summary.MethodFacts(
            sample_count=len(self.planned),
            primer_set=DEFAULT_SET,
            quality_threshold=20,
            length_threshold=150,
            database_name="MyDB",
            tool_versions={"cutadapt": "5.2", "vsearch": "v2.32.0", "blastn": None},
            app_version="9.9.9",
            reference_name="ref_test.xlsx" if self.processor.reference else None,
        )
        facts = dataclasses.replace(facts, **changes)  # type: ignore[arg-type]
        return summary.write_summary(
            self.outputs, self.planned, self.outcomes, self.processor.reference, facts
        )


COUNTS = {
    "input": 100,
    "trimmed": 90,
    "merged": 80,
    "quality": 79,
    "length": 70,
    "uniques": 30,
    "zotus": 5,
}


def _sheet(path: Path, title: str) -> list[list[Any]]:
    workbook = load_workbook(path, read_only=True)
    try:
        return [list(row) for row in workbook[title].iter_rows(values_only=True)]
    finally:
        workbook.close()


@pytest.fixture
def mixed(tmp_path: Path) -> tuple[Run, summary.SummaryFiles]:
    """四個樣本: 完成、失敗 (C 步)、沒有結果 (F 步沒有寫出檔案)、完成"""
    run = Run(tmp_path, _reference())
    run.ok("S1", BLAST_S1, OTU_S1, COUNTS)
    run.stopped("S2-failed", ngs.SampleStatus.FAILED, "C_quality", COUNTS)
    run.stopped("S3-empty", ngs.SampleStatus.EMPTY, "E_uniques", {**COUNTS, "uniques": 0})
    run.ok("S4", BLAST_S2, OTU_S2, COUNTS)
    return run, run.write()


def test_wide_table_columns_sum_to_each_sample_total(
    mixed: tuple[Run, summary.SummaryFiles],
) -> None:
    run, files = mixed
    rows = _sheet(files.xlsx, tr(summary._SHEET_WIDE))
    header, body = rows[0], rows[1:]
    assert header == [
        "Family",
        "Family_cn",
        "Scientific_name_cn",
        "Scientific_name",
        "S1",
        "S2-failed",
        "S3-empty",
        "S4",
    ]
    by_name = {row[3]: row for row in body}
    # 物種依全部樣本的總讀數由大到小; 合計列在後
    assert [row[3] for row in body] == [
        "Bus cus",
        "Aus bus",
        "N/A",
        STAT_FILTERED,
        STAT_NO_HIT,
    ]
    assert by_name["Aus bus"][:3] == ["Aidae", "甲科", "甲魚"]
    assert by_name["Aus bus"][4:] == [15, None, None, 4]
    assert by_name["Bus cus"][4:] == [0, None, None, 50]  # 有結果但沒有這個物種: 0
    assert by_name["N/A"][4:] == [2, None, None, 0]
    assert by_name[STAT_FILTERED][4:] == [3, None, None, 0]  # 沒有讀數的 *FILTERED* 列不算
    assert by_name[STAT_NO_HIT][4:] == [1, None, None, 0]
    # 每欄加總 = 該樣本結果檔 Reads 欄總和 = 結果頁的讀數
    outcomes = {o.sample: o for o in run.outcomes}
    for index, sample in enumerate(header[4:], start=4):
        column = [row[index] for row in body]
        if outcomes[sample].status is ngs.SampleStatus.OK:
            assert sum(column) == outcomes[sample].reads
        else:
            assert column == [None] * len(body)  # 沒有結果: 空白, 不是 0
    assert STAT_DUPE not in by_name  # *DUPE* 列沒有讀數 (讀數在代表列), 不另列


def test_steps_sheet_counts_files_and_marks_uncounted_steps(
    mixed: tuple[Run, summary.SummaryFiles],
) -> None:
    _, files = mixed
    rows = _sheet(files.xlsx, tr("各步讀數"))
    assert rows[0][:3] == [tr("樣本"), tr("狀態"), tr("原因")]
    assert rows[0][3:] == [tr(column.title) for column in summary.STEP_COLUMNS]
    body = {row[0]: row[3:] for row in rows[1:]}
    assert list(body) == ["S1", "S2-failed", "S3-empty", "S4"]
    #                    輸入 A   B   C   D   E   F  G   I   NO HIT
    assert body["S1"] == [100, 90, 80, 79, 70, 30, 5, 21, 21, 1]
    assert body["S4"] == [100, 90, 80, 79, 70, 30, 5, 54, 54, 0]
    dash = summary.NOT_COUNTED
    # 失敗在 C: 從 C 起是「—」(那一步的輸出不可信), 不是 0
    assert body["S2-failed"] == [100, 90, 80, *[dash] * 7]
    # 沒有結果停在 E: E 照數 (量出來是 0), 之後是「—」
    assert body["S3-empty"] == [100, 90, 80, 79, 70, 0, *[dash] * 4]
    assert rows[1][1] == tr("完成") and rows[1][2] is None
    assert rows[2][1] == tr("失敗") and rows[2][2] == "原因"


def test_empty_sample_whose_step_wrote_no_file_is_not_counted_as_zero(tmp_path: Path) -> None:
    """F 步去噪後沒有序列時不會寫出 ZOTU 檔: 那一格是「—」"""
    run = Run(tmp_path, None)
    run.stopped("S", ngs.SampleStatus.EMPTY, "F_OTUs", COUNTS)
    run.planned[0].zotus.unlink()
    row = _sheet(run.write().xlsx, tr("各步讀數"))[1][3:]
    assert row[:6] == [100, 90, 80, 79, 70, 30]
    assert row[6:] == [summary.NOT_COUNTED] * 4


def test_unreadable_step_file_is_reported_not_written_as_zero(tmp_path: Path) -> None:
    run = Run(tmp_path, None)
    run.ok("S", BLAST_S1, OTU_S1, COUNTS)
    run.planned[0].merged.write_text("@r\nACGT\n+\n", encoding="utf-8")  # 截斷的 FASTQ
    files = run.write()
    row = _sheet(files.xlsx, tr("各步讀數"))[1][3:]
    assert row[2] == summary.NOT_COUNTED and row[1] == 90 and row[3] == 79
    assert len(files.problems) == 1 and run.planned[0].merged.name in files.problems[0]
    notes = [row[1] for row in _sheet(files.xlsx, tr("說明"))]
    assert files.problems[0] in notes


def test_long_table_and_csv_are_the_result_files_stacked(
    mixed: tuple[Run, summary.SummaryFiles],
) -> None:
    run, files = mixed
    rows = _sheet(files.xlsx, tr("長表"))
    assert rows[0] == [*summary.LONG_COLUMNS, *summary.REFERENCE_COLUMNS]
    stacked = []
    for planned, outcome in zip(run.planned, run.outcomes, strict=True):
        if outcome.status is ngs.SampleStatus.OK:
            table = summary.read_result_table(planned.xlsx)
            stacked += [
                (planned.sample.name, r["OTU"], r["Scientific_name"], r["Stat"], r["Reads"])
                for r in table.to_dict("records")
            ]
    assert [(r[0], r[1], r[2] or "", r[3] or "", r[4]) for r in rows[1:]] == stacked
    csv = pd.read_csv(files.csv, encoding="utf-8", keep_default_na=False)
    assert files.csv.read_bytes().startswith(b"\xef\xbb\xbf")  # UTF-8 with BOM (Excel 才認得中文)
    assert list(csv.columns) == [*summary.LONG_COLUMNS, *summary.REFERENCE_COLUMNS]
    assert len(csv) == len(rows) - 1
    assert list(csv["Scientific_name"]).count("N/A") == 1  # N/A 原樣保留, 不變成缺值
    assert set(csv.loc[csv["Scientific_name"] == "Aus bus", "Scientific_name_cn"]) == {"甲魚"}


def test_dupe_sheet_lists_tied_names_and_their_shared_taxon(
    mixed: tuple[Run, summary.SummaryFiles],
) -> None:
    _, files = mixed
    rows = _sheet(files.xlsx, tr("DUPE 同分物種"))
    assert rows[1:] == [
        ["S1", "Zotu1", "Aus bus", "Aus cus", "Aus", 10, 99],  # 同屬: 屬名
        ["S4", "Zotu1", "Bus cus", "Cus dus", "Bidae", 50, 100],  # 不同屬、同科: 科名
    ]


def test_common_taxon_is_blank_without_shared_genus_or_known_family() -> None:
    families = {"Aus bus": "Aidae"}
    assert summary._common_taxon(["Aus bus", "Bus cus"], families) == ""  # 一個查不到科
    assert summary._common_taxon(["Aus bus", "N/A"], families) == ""
    assert summary._common_taxon(["Aus bus", "Aus cus"], {}) == "Aus"
    # 雜交種的另一個親本不同屬: 不能寫成同屬
    assert summary._common_taxon(["Aus bus x Bus cus", "Aus dus"], {}) == ""
    assert summary._common_taxon(["Aus bus x Aus cus", "Aus dus"], {}) == "Aus"


def test_methods_text_uses_the_run_values_in_both_languages(
    mixed: tuple[Run, summary.SummaryFiles],
) -> None:
    _, files = mixed
    rows = _sheet(files.xlsx, tr("方法"))
    zh, en = rows[1][1], rows[2][1]
    assert isinstance(zh, str) and isinstance(en, str)
    for text in (zh, en):
        for fact in (
            DEFAULT_SET.forward,
            DEFAULT_SET.reverse,
            "5.2",
            "v2.32.0",
            "MyDB",
            "9.9.9",
            "ref_test.xlsx",
            f"{ngs.IDENTITY_THRESHOLD}%",
            "minsize 8",
            "alpha 2.0",
        ):
            assert fact in text, (fact, text)
    assert "4 個樣本" in zh and "of 4 samples" in en
    assert "（版本未取得）" in zh and "(version not recorded)" in en
    assert not any("一" <= ch <= "鿿" for ch in en)


def test_methods_text_follows_changed_parameters() -> None:
    facts = summary.MethodFacts(
        sample_count=1,
        primer_set=DEFAULT_SET,
        quality_threshold=25,
        length_threshold=120,
        database_name="X",
        tool_versions={},
        app_version=None,
        reference_name=None,
    )
    text = summary.methods_text(facts, "zh")
    assert "不高於 25" in text and "至少 120 bp" in text and "對照表" not in text


def test_all_failed_single_and_many_samples_still_give_a_workbook(tmp_path: Path) -> None:
    failed = Run(tmp_path / "failed", None)
    for name in ("A", "B"):
        failed.stopped(name, ngs.SampleStatus.FAILED, "A_primer_trimming", COUNTS)
    files = failed.write()
    wide = _sheet(files.xlsx, tr(summary._SHEET_WIDE))
    assert wide[0] == ["Scientific_name", "A", "B"]  # 沒有對照表: 不帶科與中文名欄
    assert [row[0] for row in wide[1:]] == ["N/A", STAT_FILTERED, STAT_NO_HIT]
    assert all(row[1:] == [None, None] for row in wide[1:])
    assert _sheet(files.xlsx, tr("長表")) == [list(summary.LONG_COLUMNS)]
    notes = [row[1] for row in _sheet(files.xlsx, tr("說明"))]
    assert any(str(note).startswith("A（失敗）") for note in notes)

    many = Run(tmp_path / "many", None)
    names = [f"Station-{i:02d}_" + "very-long-sample-name-" * 3 for i in range(35)]
    for name in names:
        many.ok(name, BLAST_S1, OTU_S1, COUNTS)
    wide = _sheet(many.write().xlsx, tr(summary._SHEET_WIDE))
    assert wide[0] == ["Scientific_name", *names]  # 欄序 = 流程的樣本順序
    assert all(sum(row[i] for row in wide[1:]) == 21 for i in range(1, 36))

    single = Run(tmp_path / "single", None)
    single.ok("only", BLAST_S1, OTU_S1, COUNTS)
    assert _sheet(single.write().xlsx, tr(summary._SHEET_WIDE))[0] == ["Scientific_name", "only"]


def test_english_interface_gives_an_english_workbook(tmp_path: Path) -> None:
    set_language("en")
    try:
        run = Run(tmp_path, None)
        run.ok("S", BLAST_S1, OTU_S1, COUNTS)
        run.stopped("F", ngs.SampleStatus.FAILED, "B_merged", COUNTS, detail="vsearch failed")
        workbook = load_workbook(run.write().xlsx, read_only=True)
        try:
            assert workbook.sheetnames == [
                "Species x sample",
                "Reads per step",
                "Long table",
                "DUPE ties",
                "Methods",
                "Notes",
            ]
            for sheet in workbook.worksheets:
                if sheet.title == "Methods":
                    continue  # 方法表刻意中英各一段
                for row in sheet.iter_rows(values_only=True):
                    for value in row:
                        text = str(value or "")
                        assert not any("一" <= ch <= "鿿" for ch in text), (
                            sheet.title,
                            text,
                        )
        finally:
            workbook.close()
    finally:
        set_language("zh")


# ---------- 掛接點: NGSRun.run 與清除舊檔 ----------


def _ngs_run(tmp_path: Path, report: ngs.AnalysisReport) -> ngs.NGSRun:
    run = Run(tmp_path, None)
    run.processor.run_analysis = lambda *_args, **_kwargs: report  # type: ignore[method-assign]
    return ngs.NGSRun(
        samples=[],
        outputs_dir=run.outputs,
        processor=run.processor,
        tool_statuses=(ToolStatus("vsearch", Path("v.exe"), ToolOrigin.PATH, "v2.32.0", None),),
    )


def test_run_attaches_summary_paths(tmp_path: Path) -> None:
    report = ngs.AnalysisReport(outcomes=(), warnings=(), result_dir=tmp_path)
    result = _ngs_run(tmp_path, report).run()
    assert result.summary_xlsx is not None and result.summary_xlsx.is_file()
    assert result.summary_csv is not None and result.summary_csv.is_file()
    assert result.warnings == ()


def test_summary_failure_is_a_warning_not_a_failed_run(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    outcome = ngs.SampleOutcome("S", ngs.SampleStatus.OK, reads=3)
    report = ngs.AnalysisReport(outcomes=(outcome,), warnings=("既有",), result_dir=tmp_path)

    def broken(*_args: object) -> summary.SummaryFiles:
        raise PermissionError("disk is read-only")

    monkeypatch.setattr(summary, "write_summary", broken)
    result = _ngs_run(tmp_path, report).run()
    assert result.outcomes == (outcome,)  # 各樣本結果不受影響
    assert result.summary_xlsx is None and result.summary_csv is None
    assert result.warnings[0] == "既有"
    assert "彙整表沒有產生" in result.warnings[1] and "read-only" in result.warnings[1]


def test_new_run_clears_previous_summary_files(tmp_path: Path) -> None:
    for name in ngs.SUMMARY_FILES:
        (tmp_path / name).write_text("上一次", encoding="utf-8")
    ngs.prepare_output_folders(tmp_path)
    assert not any((tmp_path / name).exists() for name in ngs.SUMMARY_FILES)


def test_locked_previous_summary_stops_the_new_run(tmp_path: Path) -> None:
    """上一次的 summary.xlsx 還開在 Excel 裡: 與步驟資料夾同樣停下來說明, 不可留著舊檔繼續"""
    locked = tmp_path / ngs.SUMMARY_XLSX
    locked.write_text("x", encoding="utf-8")
    with _undeletable(locked), pytest.raises(ngs.OutputFolderError, match=r"summary\.xlsx"):
        ngs.prepare_output_folders(tmp_path)
    assert locked.exists()
