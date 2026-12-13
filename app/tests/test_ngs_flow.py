"""NGS 流程中「不呼叫外部工具」的部分: 樣本配對、輸出資料夾、逐樣本結果、結果表

這些都是結果會不會悄悄出錯的地方: 配錯樣本、殘留舊檔、失敗卻顯示成功、讀數憑空消失。
"""

from collections.abc import Generator
from contextlib import contextmanager
from datetime import datetime
import os
from pathlib import Path
import random
import threading
from typing import Any

import pandas as pd
import pytest

from src import ngs
from src.utils.background import PreflightError, TaskCancelled
from src.utils.excel_utils import (
    REF_COLUMNS,
    REF_STALE_AFTER_DAYS,
    STAT_DUPE,
    STAT_FILTERED,
    STAT_NO_HIT,
    Reference,
    apply_supplement,
    ensure_supplement_file,
    load_reference,
    read_reference_date,
)
from src.utils.tools import ToolOrigin, ToolStatus


def _paths(*names: str) -> list[Path]:
    return [Path("samples") / name for name in names]


# ---------- 樣本配對 ----------


def test_pairing_uses_names_not_folder_order() -> None:
    files = _paths(
        "SXT-3aL-1_BXA66618-1231_L1_R2.fastq",
        "3CH.R1.clean.fastq",
        "ZB_1.fq.gz",
        "SXT-3aL-1_BXA66618-1231_L1_R1.fastq",
        "ZB_2.fq.gz",
        "3CH.R2.clean.fastq",
    )
    random.Random(0).shuffle(files)
    samples = ngs.pair_samples(files)

    assert [(s.name, s.r1.name, s.r2.name) for s in samples] == [
        ("3CH", "3CH.R1.clean.fastq", "3CH.R2.clean.fastq"),
        (
            "SXT-3aL-1_BXA66618-1231_L1",
            "SXT-3aL-1_BXA66618-1231_L1_R1.fastq",
            "SXT-3aL-1_BXA66618-1231_L1_R2.fastq",
        ),
        ("ZB", "ZB_1.fq.gz", "ZB_2.fq.gz"),
    ]


def test_sample_names_with_dots_stay_distinct() -> None:
    """原本取第一個句點之前當樣本名, Site.1 與 Site.2 會寫成同一個 xlsx"""
    samples = ngs.pair_samples(
        _paths("Site.1_R1.fastq", "Site.1_R2.fastq", "Site.2_R1.fastq", "Site.2_R2.fastq")
    )
    assert [s.name for s in samples] == ["Site.1", "Site.2"]


def test_unpaired_and_unrecognized_files_are_rejected() -> None:
    """多一個檔案時不可照排序硬配: 原本會讓後面所有樣本的 R1 / R2 錯位"""
    with pytest.raises(ngs.SamplePairingError) as error:
        ngs.pair_samples(
            _paths("A_R1.fastq", "A_R2.fastq", "B_R1.fastq", "Undetermined.fastq", "C_R2.fastq")
        )
    message = str(error.value)
    assert "B_R1.fastq：找不到對應的 R2 檔" in message
    assert "C_R2.fastq：找不到對應的 R1 檔" in message
    assert "Undetermined.fastq" in message


def test_duplicate_sample_names_are_rejected() -> None:
    with pytest.raises(ngs.SamplePairingError, match="樣本名稱都是「3CH」"):
        ngs.pair_samples(
            _paths(
                "3CH.R1.clean.fastq", "3CH.R2.clean.fastq", "3CH.R1.raw.fastq", "3CH.R2.raw.fastq"
            )
        )


def test_empty_folder_is_rejected() -> None:
    with pytest.raises(ngs.SamplePairingError, match="沒有序列檔"):
        ngs.pair_samples([])


def test_sample_files_are_derived_from_the_sample(tmp_path: Path) -> None:
    folders = {name: tmp_path / name for name in ngs.OUTPUT_FOLDERS}
    a, b = ngs.pair_samples(_paths("A_R1.fastq", "A_R2.fastq", "B_R1.fastq", "B_R2.fastq"))
    files_a, files_b = ngs.SampleFiles.plan(a, folders), ngs.SampleFiles.plan(b, folders)
    assert files_a.xlsx.name == "A.xlsx"
    assert files_a.otu_table.name.startswith("A_R1.fastq")
    assert files_a.blast.name.startswith("A_R1.fastq")
    # 兩個樣本的任何一個輸出檔都不可相同
    fields = [f for f in vars(files_a) if f != "sample"]
    assert all(getattr(files_a, f) != getattr(files_b, f) for f in fields)


# ---------- 輸出資料夾 ----------


def test_prepare_output_folders_removes_previous_results(tmp_path: Path) -> None:
    old = tmp_path / "I_sorted_blasts" / "old.xlsx"
    old.parent.mkdir()
    old.write_text("上一次的結果")
    folders = ngs.prepare_output_folders(tmp_path)
    assert not old.exists()
    assert set(folders) == set(ngs.OUTPUT_FOLDERS)
    assert all(folder.is_dir() for folder in folders.values())


@contextmanager
def _undeletable(path: Path) -> Generator[None]:
    """讓 path 在區塊內刪不掉 (模擬檔案還開在 Excel 裡)

    Windows: 檔案開著就刪不掉, 直接用真實的檔案鎖。
    macOS 與 Linux: 開著的檔案照樣能刪, 改讓 os.unlink 對這個檔名失敗。
    """
    if os.name == "nt":
        with path.open("rb"):
            yield
        return
    real_unlink = os.unlink

    def unlink(target: Any, *args: Any, **kwargs: Any) -> None:
        if Path(os.fsdecode(target)).name == path.name:
            raise PermissionError(13, "simulated lock", os.fsdecode(target))
        real_unlink(target, *args, **kwargs)

    with pytest.MonkeyPatch.context() as patcher:
        patcher.setattr(os, "unlink", unlink)
        yield


def test_prepare_output_folders_reports_files_it_cannot_remove(tmp_path: Path) -> None:
    """舊結果刪不掉 (例如還開在 Excel 裡) 時要停下來說明, 不可吞掉錯誤繼續分析"""
    locked = tmp_path / "I_sorted_blasts" / "open_in_excel.xlsx"
    locked.parent.mkdir()
    locked.write_text("x")
    with _undeletable(locked), pytest.raises(ngs.OutputFolderError, match=r"open_in_excel\.xlsx"):
        ngs.prepare_output_folders(tmp_path)
    assert locked.exists()


# ---------- 逐樣本結果 ----------


def _processor(tmp_path: Path) -> ngs.NGSProcessor:
    config = ngs.NGSConfig()
    config.ref_path = ""
    return ngs.NGSProcessor(
        cutadapt_path="",
        vsearch_path="",
        blastn_path="",
        database_path="",
        database_selector="db",
        config=config,
        folders={name: tmp_path / name for name in ngs.OUTPUT_FOLDERS},
    )


def test_one_bad_sample_does_not_stop_or_hide_behind_the_others(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """一個樣本失敗、一個沒有資料、一個正常: 三種結果都要分別回報, 且只有正常的走完全程"""
    processor = _processor(tmp_path)
    calls: list[tuple[str, str]] = []

    def step(label: str):
        def run(files: ngs.SampleFiles) -> None:
            name = files.sample.name
            calls.append((label, name))
            if label == "_merge_pairs" and name == "empty":
                raise ngs.EmptyResultError("沒有任何 read 對合併成功")
            if label == "_cluster" and name == "broken":
                raise RuntimeError("vsearch 崩潰\n第二行不該出現在總結")

        return run

    for label in (
        "_trim_primers",
        "_merge_pairs",
        "_quality_control",
        "_filter_length",
        "_cluster",
        "_create_otu",
        "_create_otu_table",
        "_run_blast",
        "_write_result",
    ):
        monkeypatch.setattr(processor, label, step(label))

    samples = [
        ngs.Sample(n, Path(f"{n}_R1.fastq"), Path(f"{n}_R2.fastq"))
        for n in ("ok", "empty", "broken")
    ]
    report = processor.run_analysis(samples)

    by_name = {o.sample: o for o in report.outcomes}
    assert by_name["ok"].status is ngs.SampleStatus.OK
    assert by_name["empty"].status is ngs.SampleStatus.EMPTY
    assert by_name["broken"].status is ngs.SampleStatus.FAILED
    assert "序列去重" in by_name["broken"].detail and "第二行" not in by_name["broken"].detail
    assert not report.all_ok
    summary = report.summary()
    assert "完成 1" in summary and "沒有結果 1" in summary and "失敗 1" in summary
    # 停下來的樣本不可再被後面的步驟處理
    assert ("_quality_control", "empty") not in calls
    assert ("_create_otu", "broken") not in calls
    assert ("_write_result", "ok") in calls


def test_missing_ref_is_reported_not_silently_skipped(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """沒有 ref 檔時原本整批不產生任何 Excel 卻顯示 Success; 現在照常分析並明講少了中文名版本"""
    processor = _processor(tmp_path)
    for label in (
        "_trim_primers",
        "_merge_pairs",
        "_quality_control",
        "_filter_length",
        "_cluster",
        "_create_otu",
        "_create_otu_table",
        "_run_blast",
        "_write_result",
    ):
        monkeypatch.setattr(processor, label, lambda _files: None)
    report = processor.run_analysis([ngs.Sample("s", Path("s_R1.fastq"), Path("s_R2.fastq"))])
    assert report.outcomes[0].status is ngs.SampleStatus.OK
    assert any("不會產生含中文名的版本" in warning for warning in report.warnings)
    assert not report.all_ok


def test_cancel_stops_before_the_next_step(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    processor = _processor(tmp_path)
    cancel = threading.Event()
    monkeypatch.setattr(processor, "_trim_primers", lambda _files: cancel.set())
    monkeypatch.setattr(processor, "_merge_pairs", lambda _files: pytest.fail("取消後不應再執行"))
    with pytest.raises(TaskCancelled):
        processor.run_analysis(
            [ngs.Sample("s", Path("s_R1.fastq"), Path("s_R2.fastq"))], cancel=cancel
        )


def test_ref_with_duplicate_names_does_not_duplicate_rows(tmp_path: Path) -> None:
    ref = tmp_path / "ref.xlsx"
    pd.DataFrame(
        {"Scientific_name": ["Aus bus", "Aus bus", "Cus dus"], "Chinese_name": ["甲", "甲二", "丙"]}
    ).to_excel(ref, index=False)
    reference, notes = load_reference(ref)
    assert reference is not None
    assert list(reference.species["Chinese_name"]) == ["甲", "丙"]
    assert any("1 筆重複" in note for note in notes)


def test_unreadable_ref_returns_note_instead_of_raising(tmp_path: Path) -> None:
    broken = tmp_path / "ref.xlsx"
    broken.write_text("not an excel file")
    reference, notes = load_reference(broken)
    assert reference is None and len(notes) == 1 and "讀取失敗" in notes[0]


# ---------- 結果表 ----------


def _blast_file(tmp_path: Path, rows: list[tuple[str, float, int, str, str]]) -> Path:
    path = tmp_path / "blast.txt"
    path.write_text("".join("\t".join(map(str, row)) + "\n" for row in rows), encoding="utf-8")
    return path


def _reads(counts: dict[str, int]) -> pd.DataFrame:
    return pd.DataFrame({"OTU": list(counts), "Reads": list(counts.values())})


def test_result_table_marks_dupe_filtered_and_no_hit(tmp_path: Path) -> None:
    blast = ngs.read_blast_table(
        _blast_file(
            tmp_path,
            [
                ("Zotu1", 100.0, 100, "Aus bus", "AB1"),
                ("Zotu1", 99.0, 100, "Aus cus", "AB2"),
                ("Zotu1", 98.0, 100, "Aus bus", "AB3"),
                ("Zotu1", 90.0, 95, "Gus hus", "AB7"),
                ("Zotu2", 95.0, 100, "Cus dus", "AB4"),
                ("Zotu2", 90.0, 98, "Eus fus", "AB5"),
                ("Zotu4", 100.0, 100, "N/A", "AB6"),
            ],
        )
    )
    table = ngs.build_result_table(
        blast, _reads({"Zotu1": 60, "Zotu2": 30, "Zotu3": 5, "Zotu4": 5})
    )

    assert list(table.columns) == ngs.RESULT_COLUMNS
    rows = {(r["OTU"], r["Scientific_name"]): r for r in table.to_dict("records")}
    assert set(rows) == {
        ("Zotu1", "Aus bus"),
        ("Zotu1", "Aus cus"),
        ("Zotu2", "Cus dus"),
        ("Zotu1", "Gus hus"),
        ("Zotu3", ""),
        ("Zotu4", "N/A"),
    }
    assert rows["Zotu1", "Aus bus"]["Reads"] == 60 and rows["Zotu1", "Aus bus"]["Stat"] == ""
    assert rows["Zotu1", "Aus cus"]["Stat"] == STAT_DUPE and pd.isna(
        rows["Zotu1", "Aus cus"]["Reads"]
    )
    assert (
        rows["Zotu2", "Cus dus"]["Stat"] == STAT_FILTERED
        and rows["Zotu2", "Cus dus"]["Reads"] == 30
    )
    # 已有達標比對的 ZOTU, 未達標的其他比對列為 *FILTERED* 但不帶讀數
    assert rows["Zotu1", "Gus hus"]["Stat"] == STAT_FILTERED
    assert pd.isna(rows["Zotu1", "Gus hus"]["Reads"])
    # 整條都未達標的 ZOTU 只保留第一筆比對 (Eus fus 不列出)
    # 有讀數但沒有任何比對的 ZOTU 要列出來, 否則它的 5% 讀數會憑空消失
    assert rows["Zotu3", ""]["Stat"] == STAT_NO_HIT and rows["Zotu3", ""]["Reads"] == 5
    # BLAST 查不到物種名時的 "N/A" 要原樣保留, 不可變成 nan
    assert rows["Zotu4", "N/A"]["Reads"] == 5
    assert table["Reads"].sum() == 100
    assert table["Ratio"].sum() == pytest.approx(1.0)


def test_result_table_when_blast_found_nothing(tmp_path: Path) -> None:
    """BLAST 完全沒有比對時原本會因讀不到空檔而整個樣本沒有 Excel"""
    empty = tmp_path / "blast.txt"
    empty.write_text("")
    table = ngs.build_result_table(ngs.read_blast_table(empty), _reads({"Zotu1": 7, "Zotu2": 3}))
    assert list(table["Stat"]) == [STAT_NO_HIT, STAT_NO_HIT]
    assert list(table["Reads"]) == [7, 3]
    assert table["Ratio"].sum() == pytest.approx(1.0)


def test_describe_error_shows_the_tool_message_not_the_command_line() -> None:
    import subprocess

    from src.utils.subprocess_utils import describe_error

    error = subprocess.CalledProcessError(
        1,
        [str(Path("tools") / "vsearch.exe"), "--fastq_mergepairs", "a" * 300],
        output="",
        stderr="vsearch v2.32.0\n\nFatal error: Unable to open file for reading\n",
    )
    text = describe_error(error)
    assert text == "vsearch.exe 執行失敗（結束碼 1）：Fatal error: Unable to open file for reading"
    assert describe_error(ValueError("第一行\n第二行")) == "第一行"
    assert describe_error(RuntimeError()) == "RuntimeError"


# ---------- 設定值與序列工具 ----------


def test_reverse_complement_handles_degenerate_bases() -> None:
    from src.utils.sequence_utils import reverse_complement

    assert reverse_complement("GTCGGTAAAACTCGTGCCAGC") == "GCTGGCACGAGTTTTACCGAC"
    # 簡併鹼基要取互補 (R↔Y、K↔M、B↔V、D↔H), 原本會原樣保留而得到錯的序列
    assert reverse_complement("ACRYKMBDHVN") == "NBDHVKMRYGT"
    assert reverse_complement("acgt") == "ACGT"
    with pytest.raises(ValueError, match="無法辨識"):
        reverse_complement("ACGTX")


def test_config_values_are_validated_not_silently_defaulted() -> None:
    assert ngs.validate_config_values(" gtcg gta ", "CAAR", "25", " 120 ") == (
        "GTCGGTA",
        "CAAR",
        25,
        120,
    )
    for bad in (
        ("GTCG", "CAAA", "二十", "150"),  # 原本會悄悄改回 20
        ("GTCG", "CAAA", "20", "1.5e2"),
        ("GTCG", "CAAA", "-1", "150"),
        ("GTCG", "CA-AA", "20", "150"),
        ("", "CAAA", "20", "150"),
    ):
        with pytest.raises(ValueError):
            ngs.validate_config_values(*bad)


def test_log_file_is_rotated(tmp_path: Path) -> None:
    import logging
    from logging.handlers import RotatingFileHandler

    from src.utils import logger_utils

    root = logging.getLogger()
    previous = list(root.handlers), root.level
    try:
        logger_utils.init_logger(log_file=tmp_path / "app.log", use_color=False)
        rotating = [h for h in root.handlers if isinstance(h, RotatingFileHandler)]
        assert len(rotating) == 1
        assert rotating[0].maxBytes == logger_utils.LOG_MAX_BYTES > 0
        assert rotating[0].backupCount == logger_utils.LOG_BACKUP_COUNT > 0
    finally:
        for handler in root.handlers:
            handler.close()
        root.handlers[:] = previous[0]
        root.setLevel(previous[1])


def test_pairing_error_exposes_each_problem() -> None:
    """介面的提示文字只放得下一行: 要能直接取得「哪個檔案、什麼原因」, 而不是只有通用的開頭句"""
    with pytest.raises(ngs.SamplePairingError) as error:
        ngs.pair_samples(_paths("A_R1.fastq", "A_R2.fastq", "B_R1.fastq", "Undetermined.fastq"))
    assert len(error.value.problems) == 2
    assert error.value.problems[0].startswith("Undetermined.fastq")
    assert any(problem.startswith("B_R1.fastq") for problem in error.value.problems)
    with pytest.raises(ngs.SamplePairingError) as empty:
        ngs.pair_samples([])
    assert len(empty.value.problems) == 1


# ---------- 中文名對照表: 屬對科的後備與過期提醒 ----------


def _reference(generated_at=None, with_genera=True) -> Reference:
    species = pd.DataFrame(
        {
            "Family": ["Carangidae"],
            "Family_cn": ["鰺科"],
            "Scientific_name": ["Seriola rivoliana"],
            "Scientific_name_cn": ["長鰭鰤"],
        }
    )
    genera = pd.DataFrame(
        {
            "Genus": ["Seriola", "Gadus"],
            "Family": ["Carangidae", "Gadidae"],
            "Family_cn": ["鰺科", None],
        }
    )
    return Reference(Path("ref.xlsx"), species, genera if with_genera else None, generated_at)


def test_unknown_species_falls_back_to_family_by_genus() -> None:
    """對照表沒有的物種: 用屬名補上科, 但絕不可以套上別種的中文名"""
    table = pd.DataFrame(
        {
            "Scientific_name": [
                "Seriola rivoliana",
                "Seriola dumerili",
                "Gadus morhua",
                "N/A",
                "Xus yus",
            ]
        }
    )
    result = _reference().annotate(table).set_index("Scientific_name")
    assert result.loc["Seriola rivoliana", "Scientific_name_cn"] == "長鰭鰤"
    # 同屬的另一種: 只有科, 沒有物種中文名
    assert result.loc["Seriola dumerili", "Family_cn"] == "鰺科"
    assert pd.isna(result.loc["Seriola dumerili", "Scientific_name_cn"])
    # 科沒有中文名時只填科的學名
    assert result.loc["Gadus morhua", "Family"] == "Gadidae"
    assert pd.isna(result.loc["Gadus morhua", "Family_cn"])
    # 屬也查不到: 維持空白
    assert pd.isna(result.loc["Xus yus", "Family"]) and pd.isna(result.loc["N/A", "Family"])
    assert len(result) == len(table)


def test_old_format_reference_still_works_without_genus_sheet() -> None:
    table = pd.DataFrame({"Scientific_name": ["Seriola rivoliana", "Seriola dumerili"]})
    result = _reference(with_genera=False).annotate(table)
    assert list(result["Family_cn"].fillna("")) == ["鰺科", ""]


def test_staleness_note_distinguishes_fresh_old_and_unknown() -> None:
    """產生日期查不到 (舊格式) 不等於「很新」: 也要提醒"""
    from datetime import datetime, timedelta

    today = datetime(2026, 12, 12)
    fresh = _reference(today - timedelta(days=REF_STALE_AFTER_DAYS))
    old = _reference(today - timedelta(days=REF_STALE_AFTER_DAYS + 1))
    assert fresh.staleness_note(today) is None
    assert "天未更新" in (old.staleness_note(today) or "")
    assert "無法判斷是否過期" in (_reference(None).staleness_note(today) or "")


def test_reference_reads_genus_and_about_sheets(tmp_path: Path) -> None:
    path = tmp_path / "ref_new.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        source = _reference()
        assert source.genera is not None
        source.species.to_excel(writer, sheet_name="ref", index=False)
        source.genera.to_excel(writer, sheet_name="genus", index=False)
        pd.DataFrame({"key": ["generated_at"], "value": ["2026-12-12T10:00:00"]}).to_excel(
            writer, sheet_name="about", index=False
        )
    reference, notes = load_reference(path)
    assert reference is not None and not notes
    assert reference.genera is not None and len(reference.genera) == 2
    assert reference.generated_at is not None and reference.generated_at.year == 2026


def test_stale_reference_is_a_note_not_a_warning(tmp_path: Path) -> None:
    """對照表該更新只是提醒: 要出現在總結裡, 但不可把「全部完成」變成警告"""
    report = ngs.AnalysisReport(
        outcomes=(ngs.SampleOutcome("s", ngs.SampleStatus.OK),),
        warnings=(),
        result_dir=tmp_path,
        notes=("對照表該更新了",),
    )
    assert report.all_ok
    assert "對照表該更新了" in report.summary()


# ---------- 使用者的補充表 ----------


def _write_supplement(path: Path, rows: dict[str, list[str | None]]) -> Path:
    pd.DataFrame(rows).to_excel(path, index=False)
    return path


def test_supplement_overrides_filled_cells_and_adds_new_species(tmp_path: Path) -> None:
    """補充表有填的格子蓋過內建的值; 留空的沿用內建; 內建沒有的學名整列加入"""
    supplement = _write_supplement(
        tmp_path / "custom_ref.xlsx",
        {
            "Scientific_name": [" Seriola rivoliana ", "Gadus morhua"],
            "Scientific_name_cn": ["我的名字", "大西洋鱈"],
            "Family_cn": [None, "鱈科"],
        },
    )
    species, applied, warnings_ = apply_supplement(_reference().species, supplement)
    rows = species.set_index("Scientific_name")
    assert applied == 2 and not warnings_
    assert rows.loc["Seriola rivoliana", "Scientific_name_cn"] == "我的名字"
    assert rows.loc["Seriola rivoliana", "Family_cn"] == "鰺科"  # 留空: 沿用內建
    assert rows.loc["Gadus morhua", "Scientific_name_cn"] == "大西洋鱈"
    assert pd.isna(rows.loc["Gadus morhua", "Family"])
    assert not species["Scientific_name"].duplicated().any()


def test_broken_supplement_is_reported_not_silently_skipped(tmp_path: Path) -> None:
    """使用者以為自己的修改有生效: 讀不到或格式不對都要講出來"""
    built_in = _reference().species
    no_key = _write_supplement(tmp_path / "a.xlsx", {"Chinese": ["甲"]})
    species, applied, warnings_ = apply_supplement(built_in, no_key)
    assert applied == 0 and "Scientific_name" in warnings_[0] and species.equals(built_in)

    garbage = tmp_path / "b.xlsx"
    garbage.write_text("not an xlsx", encoding="utf-8")
    species, applied, warnings_ = apply_supplement(built_in, garbage)
    assert applied == 0 and "讀取失敗" in warnings_[0] and species.equals(built_in)

    extra = _write_supplement(
        tmp_path / "c.xlsx",
        {"Scientific_name": ["A b", "A b"], "Scientific_name_cn": ["一", "二"], "Note": ["x", "y"]},
    )
    species, applied, warnings_ = apply_supplement(built_in, extra)
    assert applied == 1 and len(warnings_) == 2  # 重複、多餘欄位各一則
    assert species.set_index("Scientific_name").loc["A b", "Scientific_name_cn"] == "一"
    assert "Note" not in species.columns


def test_load_reference_applies_supplement_and_reports_it(tmp_path: Path) -> None:
    ref = tmp_path / "ref.xlsx"
    _reference().species.to_excel(ref, index=False)
    supplement = _write_supplement(
        tmp_path / "custom_ref.xlsx",
        {"Scientific_name": ["Seriola rivoliana"], "Scientific_name_cn": ["我的名字"]},
    )
    reference, notes = load_reference(ref, supplement)
    assert reference is not None and not notes
    assert reference.supplement_rows == 1
    assert "補充表套用 1 筆" in reference.info_notes()
    table = reference.annotate(pd.DataFrame({"Scientific_name": ["Seriola rivoliana"]}))
    assert table.loc[0, "Scientific_name_cn"] == "我的名字"

    # 沒有補充表 (檔案不存在) 時不套用, 也不提醒
    plain, notes = load_reference(ref, tmp_path / "missing.xlsx")
    assert plain is not None and plain.supplement_rows == 0 and not notes


# ---------- 資料庫掃描與輸出資料夾 ----------


def test_scan_databases_names_combined_and_plain_and_skips_volumes(tmp_path: Path) -> None:
    for name in ("mix.nal", "plain.ndb", "plain.00.ndb", "plain.01.ndb", "other.nsq", "x.txt"):
        (tmp_path / name).write_bytes(b"")
    (tmp_path / "sub.nal").mkdir()  # 資料夾不算
    assert sorted(ngs.scan_databases(tmp_path)) == ["(Combined) mix", "plain"]
    assert ngs.get_database_name("(Combined) mix") == "mix"


def test_scan_databases_lists_old_format_databases_once(tmp_path: Path) -> None:
    """舊格式 (第 4 版, 沒有 .ndb) 以 .nin 辨識; 新格式也有 .nin, 不可因此列兩次; 分卷由 .nal 代表"""
    for name in (
        "old.nin",
        "old.nsq",
        "old.nhr",
        "new.ndb",
        "new.nin",
        "big.00.nin",
        "big.01.nin",
        "big.nal",
    ):
        (tmp_path / name).write_bytes(b"")
    assert sorted(ngs.scan_databases(tmp_path)) == ["(Combined) big", "new", "old"]
    assert ngs.blast_database_problem(tmp_path, "old") is None
    problem = ngs.blast_database_problem(tmp_path, "absent")
    assert problem is not None and problem[0] == "找不到 BLAST 資料庫"


def test_scan_databases_raises_oserror_when_unreadable(tmp_path: Path) -> None:
    with pytest.raises(OSError):
        ngs.scan_databases(tmp_path / "missing")


def _make_db_files(folder: Path, *names: str, size: int = 10) -> None:
    for name in names:
        (folder / name).write_bytes(b"x" * size)


def test_database_files_single_database_includes_volumes_and_taxdb(tmp_path: Path) -> None:
    _make_db_files(
        tmp_path, "a.nsq", "a.nin", "a.nhr", "a.00.nsq", "b.nsq", "a.njs", "taxdb.btd", "taxdb.bti"
    )
    names = [p.name for p in ngs.database_files(tmp_path, "a")]
    # 只有 a 的檔案 (副檔名在清單內) 與 taxdb; b 與 .njs 不算
    assert names == ["a.00.nsq", "a.nhr", "a.nin", "a.nsq", "taxdb.btd", "taxdb.bti"]


def test_database_files_alias_reads_each_member(tmp_path: Path) -> None:
    (tmp_path / "mix.nal").write_text('TITLE mix\nDBLIST "a" "b"\n')
    _make_db_files(tmp_path, "a.nsq", "b.nsq", "c.nsq")
    assert [p.name for p in ngs.database_files(tmp_path, "(Combined) mix")] == ["a.nsq", "b.nsq"]


def test_database_files_nested_alias_and_cycle(tmp_path: Path) -> None:
    (tmp_path / "top.nal").write_text("DBLIST mid c\n")
    (tmp_path / "mid.nal").write_text("DBLIST a.00 a.01 top\n")  # 指回 top: 循環
    _make_db_files(tmp_path, "a.00.nsq", "a.01.nsq", "c.nsq", "a.nsq")
    names = [p.name for p in ngs.database_files(tmp_path, "(Combined) top")]
    assert names == ["a.00.nsq", "a.01.nsq", "c.nsq"]


def test_database_files_not_found_returns_empty(tmp_path: Path) -> None:
    _make_db_files(tmp_path, "a.nsq", "taxdb.btd")
    assert ngs.database_files(tmp_path, "missing") == []
    assert ngs.database_files(tmp_path, "(Combined) missing") == []
    with pytest.raises(OSError):
        ngs.database_files(tmp_path / "nope", "a")


def test_warm_database_reads_every_byte_and_reports(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(ngs, "WARM_CHUNK_BYTES", 4)
    monkeypatch.setattr(ngs, "WARM_REPORT_INTERVAL", 0)
    _make_db_files(tmp_path, "a.nsq", size=10)
    _make_db_files(tmp_path, "b.nsq", size=7)
    calls: list[tuple[int, int]] = []
    done = ngs.warm_database(
        [tmp_path / "a.nsq", tmp_path / "b.nsq"], report=lambda d, t: calls.append((d, t))
    )
    assert done == 17
    assert calls and calls[-1] == (17, 17) and all(t == 17 for _, t in calls)
    assert [d for d, _ in calls] == sorted(d for d, _ in calls)


def test_warm_database_throttles_reports_but_always_reports_the_end(tmp_path: Path) -> None:
    _make_db_files(tmp_path, "a.nsq", size=100)
    calls: list[tuple[int, int]] = []
    ngs.warm_database([tmp_path / "a.nsq"], report=lambda d, t: calls.append((d, t)))
    assert calls == [(100, 100)]  # 一個區塊在 100 ms 內讀完: 只有結束時的那一次


def test_warm_database_stops_when_cancelled(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(ngs, "WARM_CHUNK_BYTES", 4)
    _make_db_files(tmp_path, "a.nsq", "b.nsq", size=10)
    cancel = threading.Event()

    def stop_after_first_chunk(done: int, _total: int) -> None:
        if done >= 4:
            cancel.set()

    monkeypatch.setattr(ngs, "WARM_REPORT_INTERVAL", 0)
    done = ngs.warm_database(
        [tmp_path / "a.nsq", tmp_path / "b.nsq"], cancel=cancel, report=stop_after_first_chunk
    )
    assert done == 4  # 取消後不再讀下一個區塊, 也不開下一個檔案
    assert ngs.warm_database([tmp_path / "a.nsq"], cancel=cancel) == 0


def test_warm_database_continues_after_a_file_fails(tmp_path: Path) -> None:
    _make_db_files(tmp_path, "a.nsq", size=10)
    folder = tmp_path / "dir.nsq"
    folder.mkdir()  # 開啟資料夾會失敗
    done = ngs.warm_database([tmp_path / "gone.nsq", folder, tmp_path / "a.nsq"])
    assert done == 10


def test_has_taxdb_needs_both_files(tmp_path: Path) -> None:
    assert not ngs.has_taxdb(tmp_path)
    (tmp_path / "taxdb.btd").write_bytes(b"")
    assert not ngs.has_taxdb(tmp_path)
    (tmp_path / "taxdb.bti").write_bytes(b"")
    assert ngs.has_taxdb(tmp_path)


def test_find_previous_outputs_lists_existing_step_folders_in_order(tmp_path: Path) -> None:
    assert ngs.find_previous_outputs(tmp_path) == []
    (tmp_path / "I_sorted_blasts").mkdir()
    (tmp_path / "B_merged").mkdir()
    (tmp_path / "keep_me").mkdir()
    assert ngs.find_previous_outputs(tmp_path) == ["B_merged", "I_sorted_blasts"]


def test_find_previous_outputs_covers_everything_a_new_run_deletes(tmp_path: Path) -> None:
    """只剩彙整表或報告的資料夾也算有舊結果: 提醒的範圍 = prepare_output_folders 實際刪的範圍"""
    for name in ngs.SUMMARY_FILES:
        (tmp_path / name).write_text("old", encoding="utf-8")
    (tmp_path / "notes.txt").write_text("mine", encoding="utf-8")
    assert ngs.find_previous_outputs(tmp_path) == list(ngs.SUMMARY_FILES)
    ngs.prepare_output_folders(tmp_path)
    assert ngs.find_previous_outputs(tmp_path) == list(ngs.OUTPUT_FOLDERS)  # 新建的空步驟資料夾
    assert not any((tmp_path / name).exists() for name in ngs.SUMMARY_FILES)
    assert (tmp_path / "notes.txt").read_text(encoding="utf-8") == "mine"


def test_steps_are_derived_from_output_folders() -> None:
    assert [step.folder for step in ngs.NGS_STEPS] == list(ngs.OUTPUT_FOLDERS)
    assert [step.letter for step in ngs.NGS_STEPS] == list("ABCDEFGHI")
    assert all(step.label for step in ngs.NGS_STEPS)


# ---------- 開始前的檢查 ----------


def _tool_statuses(ok: bool = True):
    def fake(names, explicit=None):
        return [
            ToolStatus(
                name,
                Path(f"C:/fake/{name}.exe") if ok else None,
                ToolOrigin.PATH if ok else None,
                "1.0" if ok else None,
                None if ok else f"{name} 找不到",
            )
            for name in names
        ]

    return fake


def _request(tmp_path: Path, **changes) -> ngs.NGSRequest:
    samples = tmp_path / "samples"
    outputs = tmp_path / "outputs"
    database = tmp_path / "db"
    for folder in (samples, outputs, database):
        folder.mkdir(exist_ok=True)
    (samples / "S1_R1.fastq").write_text("@a\nA\n+\nI\n")
    (samples / "S1_R2.fastq").write_text("@a\nA\n+\nI\n")
    (database / "mydb.ndb").write_bytes(b"")
    config = ngs.NGSConfig()
    config.ref_path = ""
    values: dict[str, Any] = {
        "database_dir": database,
        "database_selector": "mydb",
        "samples_dir": samples,
        "outputs_dir": outputs,
        "config": config,
    }
    values.update(changes)
    return ngs.NGSRequest(**values)


@pytest.fixture
def tools_ok(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(ngs, "check_tools", _tool_statuses(True))


def _preflight_field(request: ngs.NGSRequest) -> str:
    with pytest.raises(PreflightError) as excinfo:
        ngs.prepare_ngs_run(request)
    assert excinfo.value.title and excinfo.value.message
    return excinfo.value.field


def test_prepare_ngs_run_succeeds_and_writes_versions(tmp_path: Path, tools_ok: None) -> None:
    request = _request(tmp_path)
    (request.outputs_dir / "A_primer_trimming").mkdir()
    (request.outputs_dir / "A_primer_trimming" / "old.txt").write_text("舊結果")
    run = ngs.prepare_ngs_run(request)
    assert [s.name for s in run.samples] == ["S1"] and run.outputs_dir == request.outputs_dir
    assert (request.outputs_dir / "versions.txt").is_file()
    assert not (request.outputs_dir / "A_primer_trimming" / "old.txt").exists()
    assert all((request.outputs_dir / name).is_dir() for name in ngs.OUTPUT_FOLDERS)
    # 設定複製一份: 之後改原本的設定不影響這次分析
    request.config.length_threshold = 999
    assert run.processor.config.length_threshold != 999


def test_prepare_ngs_run_missing_folders(tmp_path: Path, tools_ok: None) -> None:
    assert _preflight_field(_request(tmp_path, samples_dir=tmp_path / "nope")) == "samples"
    assert _preflight_field(_request(tmp_path, outputs_dir=tmp_path / "nope")) == "outputs"


def test_prepare_ngs_run_refuses_outputs_equal_to_samples_before_clearing(
    tmp_path: Path, tools_ok: None
) -> None:
    """輸出等於樣本資料夾: 清空輸出會刪到原始資料, 必須在動手之前擋下"""
    request = _request(tmp_path)
    samples = request.samples_dir
    (samples / "A_primer_trimming").mkdir()  # 樣本資料夾裡剛好有同名的子資料夾
    keep = samples / "A_primer_trimming" / "precious.txt"
    keep.write_text("原始資料")
    bad = _request(tmp_path, outputs_dir=samples)
    assert _preflight_field(bad) == "outputs"
    assert keep.read_text() == "原始資料"
    assert (samples / "S1_R1.fastq").is_file() and not (samples / "versions.txt").exists()


def test_prepare_ngs_run_refuses_samples_inside_a_cleared_subfolder(
    tmp_path: Path, tools_ok: None
) -> None:
    request = _request(tmp_path)
    inside = request.outputs_dir / "B_merged"
    inside.mkdir()
    (inside / "S1_R1.fastq").write_text("x")
    (inside / "S1_R2.fastq").write_text("x")
    assert _preflight_field(_request(tmp_path, samples_dir=inside)) == "outputs"
    assert (inside / "S1_R1.fastq").is_file()


def test_prepare_ngs_run_unpaired_samples_keep_previous_outputs(
    tmp_path: Path, tools_ok: None
) -> None:
    request = _request(tmp_path)
    (request.samples_dir / "S1_R2.fastq").unlink()
    old = request.outputs_dir / "C_quality"
    old.mkdir()
    assert _preflight_field(request) == "samples"
    assert old.is_dir()


def test_prepare_ngs_run_tool_and_database_problems(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    request = _request(tmp_path)
    monkeypatch.setattr(ngs, "check_tools", _tool_statuses(False))
    assert _preflight_field(request) == "tools"
    monkeypatch.setattr(ngs, "check_tools", _tool_statuses(True))
    assert _preflight_field(_request(tmp_path, database_selector="(Combined) absent")) == "database"


def test_prepare_ngs_run_refuses_a_database_path_blast_cannot_read(
    tmp_path: Path, tools_ok: None, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Windows 上 BLAST 讀不到路徑含中文的資料庫 (實測): 開始前就擋下, 不清掉上一次的結果"""
    request = _request(tmp_path)
    database = tmp_path / "資料庫"
    database.mkdir()
    (database / "mydb.ndb").write_bytes(b"")
    old = request.outputs_dir / "C_quality"
    old.mkdir()
    blocked = _request(tmp_path, database_dir=database)
    monkeypatch.setattr("src.utils.path_utils.is_windows", lambda: True)
    assert _preflight_field(blocked) == "database"
    assert old.is_dir()
    monkeypatch.setattr("src.utils.path_utils.is_windows", lambda: False)
    ngs.prepare_ngs_run(blocked)  # 其他平台沒有實測到問題, 不擋


def test_prepare_ngs_run_ignores_empty_tool_overrides(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    seen: dict[str, str] = {}

    def fake(names, explicit=None):
        seen.update(explicit or {})
        return _tool_statuses(True)(names)

    monkeypatch.setattr(ngs, "check_tools", fake)
    ngs.prepare_ngs_run(_request(tmp_path, tool_overrides={"cutadapt": "", "vsearch": "C:/v.exe"}))
    assert seen == {"vsearch": "C:/v.exe"}


def test_prepare_ngs_run_reports_files_it_cannot_clear(tmp_path: Path, tools_ok: None) -> None:
    request = _request(tmp_path)
    folder = request.outputs_dir / "A_primer_trimming"
    folder.mkdir()
    locked = folder / "open_in_excel.xlsx"
    locked.write_text("x")
    with _undeletable(locked):
        assert _preflight_field(request) == "outputs"


# ---------- 樣本結果摘要 ----------


def test_outcome_fields_are_none_unless_the_sample_completed(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    processor = _processor(tmp_path)

    def step(files: ngs.SampleFiles) -> None:
        if files.sample.name == "empty":
            raise ngs.EmptyResultError("空")
        if files.sample.name == "broken":
            raise RuntimeError("壞掉")

    for label in (
        "_trim_primers",
        "_merge_pairs",
        "_quality_control",
        "_filter_length",
        "_cluster",
        "_create_otu",
        "_create_otu_table",
        "_run_blast",
    ):
        monkeypatch.setattr(processor, label, step)
    monkeypatch.setattr(processor, "_write_result", lambda _files: None)
    samples = [
        ngs.Sample(n, Path(f"{n}_R1.fastq"), Path(f"{n}_R2.fastq"))
        for n in ("ok", "empty", "broken")
    ]
    report = processor.run_analysis(samples)
    assert [o.status for o in report.outcomes] == [
        ngs.SampleStatus.OK,
        ngs.SampleStatus.EMPTY,
        ngs.SampleStatus.FAILED,
    ]
    for outcome in report.outcomes:  # 沒有算就是 None, 不是 0
        assert (
            outcome.otus,
            outcome.species,
            outcome.reads,
            outcome.result_file,
            outcome.no_hit_reads,
            outcome.top_species,
        ) == (None,) * 6


def test_write_result_fills_outcome_for_completed_sample(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """結果摘要要和寫出的 xlsx 一致: 代表列才算物種, N/A 與 FILTERED / DUPE / NO HIT 不算"""
    _, files, outcome = _run_with_blast_rows(tmp_path, monkeypatch, with_ref=False)
    table = pd.read_excel(files.xlsx)
    assert len(table) == 6  # Zotu1 佔兩列 (代表列 + *DUPE*)
    assert outcome.otus == 5 == table["OTU"].nunique()  # OTU 數 = ZOTU 數, 不是列數
    assert outcome.species == 1  # 只有 Aus bus
    assert outcome.reads == 21 == int(table["Reads"].sum())
    assert outcome.result_file == files.xlsx  # 沒有 ref: 指向不含中文名的版本
    assert outcome.status is ngs.SampleStatus.OK


def test_outcome_result_file_points_to_the_chinese_name_version(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _, files, outcome = _run_with_blast_rows(tmp_path, monkeypatch, with_ref=True)
    assert outcome.result_file == files.xlsx_zh and files.xlsx_zh.is_file()


def _run_with_blast_rows(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    with_ref: bool,
    ref_data: dict[str, list[str]] | None = None,
):
    processor = _processor(tmp_path)
    if with_ref:
        ref = tmp_path / "ref.xlsx"
        pd.DataFrame(ref_data or {"Scientific_name": ["Aus bus"], "Family": ["F"]}).to_excel(
            ref, index=False
        )
        processor.config.ref_path = str(ref)
    folders = processor.folders
    for folder in folders.values():
        folder.mkdir(parents=True)
    sample = ngs.Sample("S", Path("S_R1.fastq"), Path("S_R2.fastq"))
    files = ngs.SampleFiles.plan(sample, folders)
    files.blast.write_text(
        "Zotu1\t99.0\t100\tAus bus\tA1\n"
        "Zotu1\t98.0\t100\tAus cus\tA2\n"  # 同一條 ZOTU 的另一個物種: *DUPE*
        "Zotu2\t99.0\t100\tAus bus\tA1\n"  # 同一物種第二條 ZOTU: 物種數不重複算
        "Zotu3\t90.0\t100\tDus eus\tA3\n"  # 低於門檻: *FILTERED*
        "Zotu4\t99.0\t100\tN/A\tA4\n"  # 查不到物種名: 不算物種
    )
    files.otu_table.write_text("#OTU ID\tS\nZotu1\t10\nZotu2\t5\nZotu3\t3\nZotu4\t2\nZotu5\t1\n")
    for label in (
        "_trim_primers",
        "_merge_pairs",
        "_quality_control",
        "_filter_length",
        "_cluster",
        "_create_otu",
        "_create_otu_table",
        "_run_blast",
    ):
        monkeypatch.setattr(processor, label, lambda _files: None)
    (outcome,) = processor.run_analysis([sample]).outcomes
    return processor, files, outcome


# ---------- 重點摘要 (NO HIT 讀數與前幾名物種) ----------


def test_count_zotus_counts_each_zotu_once_whatever_its_rows() -> None:
    """同一條 ZOTU 的代表列、*DUPE* 只算一次; *NO HIT*、*FILTERED* 的 ZOTU 也是存在的序列, 都算"""
    table = pd.DataFrame(
        {
            "OTU": ["Zotu1", "Zotu1", "Zotu1", "Zotu2", "Zotu3", "Zotu4"],
            "Stat": [None, "*DUPE*", "*DUPE*", "*FILTERED*", "*NO HIT*", None],
            "Scientific_name": ["A b", "C d", "E f", "G h", "N/A", "A b"],
            "Reads": [10, 10, 10, 3, 2, 5],
        }
    )
    assert ngs.count_zotus(table) == 4 != len(table)
    # 與 species、reads 的既有定義互不影響
    no_hit, top = ngs.summarize_result(table)
    assert no_hit == 2 and [s.scientific_name for s in top] == ["A b"]
    assert int(table["Reads"].sum()) == 40
    assert ngs.count_zotus(table.iloc[:0]) == 0  # 空表是 0 (量出來的 0)


def _summary_table(rows: list[tuple[str, str, float]]) -> pd.DataFrame:
    """(Stat, 學名, 讀數) 轉成結果表; 讀數 nan 代表沒有讀數"""
    stat, name, reads = ([row[i] for row in rows] for i in range(3))
    return pd.DataFrame({"Stat": stat, "Scientific_name": name, "Reads": reads})


def test_top_species_counts_only_representative_rows_and_adds_same_names() -> None:
    table = _summary_table(
        [
            ("", "Aus bus", 10),
            ("", "Aus bus", 5),  # 另一條 ZOTU, 同名相加
            (STAT_DUPE, "Aus bus", float("nan")),
            (STAT_DUPE, "Cus dus", 99),  # 不是代表列
            (STAT_FILTERED, "Eus fus", 50),
            (STAT_NO_HIT, "", 7),
            ("", "N/A", 40),
            ("", "", 40),
            ("", "Gus hus", 2),
        ]
    )
    _, top = ngs.summarize_result(table)
    assert [(s.scientific_name, s.reads) for s in top] == [("Aus bus", 15), ("Gus hus", 2)]
    assert all(isinstance(s.reads, int) for s in top)


def test_top_species_keeps_five_and_breaks_ties_by_name() -> None:
    names = ["G", "F", "E", "D", "C", "B", "A"]
    table = _summary_table([("", f"Sp {n}", 3) for n in names] + [("", "Sp Z", 9)])
    _, top = ngs.summarize_result(table)
    assert [s.scientific_name for s in top] == ["Sp Z", "Sp A", "Sp B", "Sp C", "Sp D"]


def test_top_species_chinese_name_is_none_when_unknown() -> None:
    table = _summary_table([("", "Aus bus", 3), ("", "Cus dus", 2), ("", "Eus fus", 1)])
    assert [s.chinese_name for s in ngs.summarize_result(table)[1]] == [None, None, None]
    zh = table.assign(Scientific_name_cn=["甲", None, ""])  # 查不到: NaN 或空字串都是 None
    assert [s.chinese_name for s in ngs.summarize_result(table, zh)[1]] == ["甲", None, None]
    no_column = table.assign(Family="F")  # 對照表沒有物種中文名欄
    assert [s.chinese_name for s in ngs.summarize_result(table, no_column)[1]] == [None] * 3


def test_no_hit_reads_distinguishes_zero_from_present() -> None:
    with_hits = _summary_table([("", "Aus bus", 10), (STAT_NO_HIT, "", 4), (STAT_NO_HIT, "", 3)])
    assert ngs.summarize_result(with_hits)[0] == 7
    without = _summary_table([("", "Aus bus", 10)])
    assert ngs.summarize_result(without)[0] == 0
    assert ngs.summarize_result(_summary_table([]))[1] == ()


def test_write_result_fills_no_hit_and_top_species(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _, _, outcome = _run_with_blast_rows(tmp_path, monkeypatch, with_ref=False)
    assert outcome.no_hit_reads == 1  # Zotu5
    assert outcome.top_species == (ngs.SpeciesShare("Aus bus", None, 15),)


def test_top_species_uses_chinese_names_of_the_reference_in_use(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """補充表的中文名優先: 中文名要和 _zh_added.xlsx 裡的一致"""
    ref_data = {"Scientific_name": ["Aus bus"], "Scientific_name_cn": ["內建名"]}
    supplement = tmp_path / "supplement.xlsx"
    pd.DataFrame({"Scientific_name": ["Aus bus"], "Scientific_name_cn": ["補充名"]}).to_excel(
        supplement, index=False
    )
    monkeypatch.setattr(ngs, "get_user_ref_path", lambda: supplement)
    _, files, outcome = _run_with_blast_rows(
        tmp_path, monkeypatch, with_ref=True, ref_data=ref_data
    )
    assert outcome.top_species == (ngs.SpeciesShare("Aus bus", "補充名", 15),)
    zh = pd.read_excel(files.xlsx_zh)
    assert set(zh.loc[zh["Scientific_name"] == "Aus bus", "Scientific_name_cn"]) == {"補充名"}


# ---------- 對照表工具 ----------


def test_read_reference_date_reads_only_generated_at(tmp_path: Path) -> None:
    ref = tmp_path / "ref.xlsx"
    with pd.ExcelWriter(ref) as writer:
        pd.DataFrame({"Scientific_name": ["Aus bus"]}).to_excel(
            writer, sheet_name="ref", index=False
        )
        pd.DataFrame({"key": ["generated_at"], "value": ["2026-12-01T08:30:00"]}).to_excel(
            writer, sheet_name="about", index=False
        )
    assert read_reference_date(ref) == datetime(2026, 12, 1, 8, 30)


def test_read_reference_date_returns_none_when_unknown(tmp_path: Path) -> None:
    old = tmp_path / "old.xlsx"  # 舊格式: 沒有 about
    pd.DataFrame({"Scientific_name": ["Aus bus"]}).to_excel(old, index=False)
    assert read_reference_date(old) is None
    assert read_reference_date(tmp_path / "missing.xlsx") is None
    bad = tmp_path / "bad.xlsx"
    with pd.ExcelWriter(bad) as writer:
        pd.DataFrame({"key": ["generated_at"], "value": ["不是日期"]}).to_excel(
            writer, sheet_name="about", index=False
        )
    assert read_reference_date(bad) is None


def test_ensure_supplement_file_creates_header_only_once(tmp_path: Path) -> None:
    path = tmp_path / "sub" / "supplement.xlsx"
    assert ensure_supplement_file(path) is True
    table = pd.read_excel(path)
    assert list(table.columns) == list(REF_COLUMNS) and table.empty
    path.write_bytes(b"user data")  # 已存在的檔案不可被覆蓋
    assert ensure_supplement_file(path) is False
    assert path.read_bytes() == b"user data"


def test_ensure_supplement_file_raises_oserror_when_it_cannot_create(tmp_path: Path) -> None:
    blocker = tmp_path / "file"
    blocker.write_text("x")
    with pytest.raises(OSError):
        ensure_supplement_file(blocker / "supplement.xlsx")


# ---------- 預讀前先看記憶體夠不夠 ----------

GIB = 1024**3


def test_should_warm_only_when_the_database_fits_in_memory() -> None:
    assert ngs.WARM_MEMORY_RATIO == 0.5
    assert ngs.should_warm(7 * GIB, 16 * GIB)  # 小於門檻 (8 GB): 預讀
    assert ngs.should_warm(8 * GIB, 16 * GIB)  # 剛好等於門檻: 預讀
    assert not ngs.should_warm(9 * GIB, 16 * GIB)  # 大於門檻: 快取放不下, 不預讀
    assert not ngs.should_warm(40 * GIB, 8 * GIB)
    assert ngs.should_warm(40 * GIB, None)  # 取不到記憶體資訊: 照常預讀 (不當成 0)


def test_total_physical_memory_is_read_on_this_platform() -> None:
    """Windows、macOS、Linux 都要取得到: 回 None 的話「資料庫太大就不預讀」的保護不會生效"""
    memory = ngs.total_physical_memory()
    assert memory is not None and memory > GIB


def test_total_physical_memory_on_posix_uses_sysconf(monkeypatch: pytest.MonkeyPatch) -> None:
    values = {"SC_PHYS_PAGES": 4 * 1024 * 1024, "SC_PAGE_SIZE": 4096}
    monkeypatch.setattr(ngs, "is_windows", lambda: False)
    monkeypatch.setattr(os, "sysconf", lambda name: values[name], raising=False)
    assert ngs.total_physical_memory() == 16 * GIB
    values["SC_PHYS_PAGES"] = -1  # sysconf 取不到時回 -1: 不可當成有效數字
    assert ngs.total_physical_memory() is None

    def unsupported(name: str) -> int:
        raise ValueError(name)

    monkeypatch.setattr(os, "sysconf", unsupported, raising=False)
    assert ngs.total_physical_memory() is None


def test_warm_worker_skips_reading_when_the_database_is_bigger_than_memory(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    from src.ui import ngs_page

    files = [tmp_path / "db.nsq"]
    files[0].write_bytes(b"x" * 1000)
    monkeypatch.setattr(ngs_page, "total_physical_memory", lambda: 1500)  # 1000 > 1500 * 0.5
    assert not ngs_page.NgsPage._worth_warming(files, "db")
    monkeypatch.setattr(ngs_page, "total_physical_memory", lambda: 2000)  # 1000 <= 2000 * 0.5
    assert ngs_page.NgsPage._worth_warming(files, "db")
    monkeypatch.setattr(ngs_page, "total_physical_memory", lambda: None)
    assert ngs_page.NgsPage._worth_warming(files, "db")
