"""NGS 流程中「不呼叫外部工具」的部分: 樣本配對、輸出資料夾、逐樣本結果、結果表

這些都是結果會不會悄悄出錯的地方: 配錯樣本、殘留舊檔、失敗卻顯示成功、讀數憑空消失。
"""

from pathlib import Path
import random
import threading
import tkinter as tk

import pandas as pd
import pytest

from src import ngs
from src.utils.background import BackgroundTask, TaskCancelled
from src.utils.excel_utils import (
    REF_STALE_AFTER_DAYS,
    STAT_DUPE,
    STAT_FILTERED,
    STAT_NO_HIT,
    Reference,
    apply_supplement,
    load_reference,
)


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
    assert "B_R1.fastq: 找不到對應的 R2 檔" in message
    assert "C_R2.fastq: 找不到對應的 R1 檔" in message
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


def test_prepare_output_folders_reports_files_it_cannot_remove(tmp_path: Path) -> None:
    """舊結果刪不掉 (例如還開在 Excel 裡) 時要停下來說明, 不可吞掉錯誤繼續分析"""
    locked = tmp_path / "I_sorted_blasts" / "open_in_excel.xlsx"
    locked.parent.mkdir()
    locked.write_text("x")
    with locked.open("rb"), pytest.raises(ngs.OutputFolderError, match=r"open_in_excel\.xlsx"):
        ngs.prepare_output_folders(tmp_path)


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


# ---------- 背景工作 ----------


# 整個模組共用一個 Tk: 同一個行程內反覆建立 / 銷毀 Tk 在 Windows 上會隨機失敗
@pytest.fixture(scope="module")
def tk_root():
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("沒有可用的顯示環境")
    root.withdraw()
    yield root
    root.destroy()


def _run_task(root: tk.Tk, work) -> dict[str, list]:
    events: dict[str, list] = {"progress": [], "done": [], "error": [], "cancelled": []}
    task = BackgroundTask(
        root,
        work=work,
        on_progress=lambda text, fraction: events["progress"].append((text, fraction)),
        on_done=events["done"].append,
        on_error=events["error"].append,
        on_cancelled=lambda: events["cancelled"].append(True),
    )
    task.start()
    deadline = threading.Event()
    timer = threading.Timer(10, deadline.set)
    timer.start()
    while task.running and not deadline.is_set():
        root.update()
    timer.cancel()
    assert not task.running, "背景工作逾時未結束"
    return events


def test_background_task_reports_progress_and_result(tk_root: tk.Tk) -> None:
    def work(report, _cancel):
        report("步驟 1", 0.0)
        report("步驟 2")
        return 42

    events = _run_task(tk_root, work)
    assert events["progress"] == [("步驟 1", 0.0), ("步驟 2", None)]
    assert events["done"] == [42]
    assert not events["error"] and not events["cancelled"]


def test_background_task_stops_when_its_window_is_closed(tk_root: tk.Tk) -> None:
    """視窗在分析途中被關閉: 不可再呼叫 callback (元件已銷毀), 並且要求工作停止;
    工作真正結束前 any_running() 要是 True, 才擋得住另一個分析同時讀寫輸出資料夾"""
    import customtkinter

    # 用 customtkinter 的元件: 它的 bind() 會改綁到內部 canvas, 是實際踩過的坑
    top = tk.Toplevel(tk_root)
    window = customtkinter.CTkFrame(top)
    started, release = threading.Event(), threading.Event()
    seen_cancel: list[bool] = []
    called: list[str] = []

    def work(_report, cancel):
        started.set()
        release.wait(10)
        seen_cancel.append(cancel.is_set())
        return "done"

    task = BackgroundTask(
        window,
        work=work,
        on_progress=lambda _text, _fraction: called.append("progress"),
        on_done=lambda _result: called.append("done"),
        on_error=lambda _error: called.append("error"),
        on_cancelled=lambda: called.append("cancelled"),
    )
    task.start()
    assert started.wait(10)
    top.destroy()
    deadline = threading.Event()
    timer = threading.Timer(10, deadline.set)
    timer.start()
    while task.running and not deadline.is_set():
        tk_root.update()
    assert not task.running
    assert BackgroundTask.any_running()  # 執行緒還在收尾
    release.set()
    task._thread.join(10)
    timer.cancel()
    tk_root.update()
    assert seen_cancel == [True]
    assert called == []
    assert not BackgroundTask.any_running()


def test_describe_error_shows_the_tool_message_not_the_command_line() -> None:
    import subprocess

    from src.utils.subprocess_utils import describe_error

    error = subprocess.CalledProcessError(
        1,
        [r"C:\tools\vsearch.exe", "--fastq_mergepairs", "a" * 300],
        output="",
        stderr="vsearch v2.32.0\n\nFatal error: Unable to open file for reading\n",
    )
    text = describe_error(error)
    assert text == "vsearch.exe 執行失敗 (結束碼 1): Fatal error: Unable to open file for reading"
    assert describe_error(ValueError("第一行\n第二行")) == "第一行"
    assert describe_error(RuntimeError()) == "RuntimeError"


def test_background_task_delivers_errors_and_cancellation(tk_root: tk.Tk) -> None:
    def failing(_report, _cancel):
        raise RuntimeError("壞掉了")

    events = _run_task(tk_root, failing)
    assert [str(e) for e in events["error"]] == ["壞掉了"] and not events["done"]

    def cancelled(_report, _cancel):
        raise TaskCancelled

    events = _run_task(tk_root, cancelled)
    assert events["cancelled"] == [True] and not events["done"] and not events["error"]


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
