"""Sanger 流程中不呼叫外部工具的部分: 樣本編號、輸出檔名、結果表、BLAST 資料庫與設定的檢查"""

from datetime import datetime
from pathlib import Path
import threading

import pytest

from src import ngs, sanger
from src.primers import COI_F1R1, MIFISH_U
from src.utils.background import PreflightError, TaskCancelled
from src.utils.tools import ToolOrigin, ToolStatus


def test_sample_id_strips_vendor_suffix_and_whitespace() -> None:
    assert sanger.sanger_sample_id(Path("A01_Primer-Added.ab1")) == "A01"
    # 檔名含空白時 read 名稱會在空白處被截斷, BLAST 結果對不回樣本: 一律換成底線
    assert sanger.sanger_sample_id(Path("fish 12 A_Primer-Added.ab1")) == "fish_12_A"
    # _Primer-Added 之後還有內容 (例如 F / R) 時要保留, 否則同一樣本的兩個方向會撞名
    assert sanger.sanger_sample_id(Path("A01_Primer-Added_F.ab1")) == "A01_F"


def test_list_ab1_files_rejects_duplicate_ids_and_empty_folder(tmp_path: Path) -> None:
    with pytest.raises(sanger.SangerInputError, match=r"沒有 \.ab1 檔"):
        sanger.list_ab1_files(tmp_path)
    (tmp_path / "A 1.ab1").write_bytes(b"")
    (tmp_path / "A_1.ab1").write_bytes(b"")
    with pytest.raises(sanger.SangerInputError, match="A_1"):
        sanger.list_ab1_files(tmp_path)


def test_output_prefix_does_not_overwrite_a_previous_run(tmp_path: Path) -> None:
    """同一天、同樣本數跑第二次: 原本會直接蓋掉前一次的結果"""
    now = datetime(2026, 12, 12, 9, 5, 7)
    first = sanger.choose_output_prefix(tmp_path, 8, now)
    assert first.name == "12.12_N=8"
    Path(f"{first}.xlsx").write_text("第一次的結果")
    second = sanger.choose_output_prefix(tmp_path, 8, now)
    assert second.name == "12.12_N=8_090507"
    # 樣本數不同就不會衝突, 不需要加時間
    assert sanger.choose_output_prefix(tmp_path, 9, now).name == "12.12_N=9"


def test_result_lists_samples_without_hits(tmp_path: Path) -> None:
    blast = tmp_path / "blast.txt"
    blast.write_text("S2\t99.5\t100\tAus bus\tAB1\t170\nS3\t98.0\t97\tN/A\tAB2\t168\n")
    table, unmatched = sanger.build_sanger_result(blast, ["S1", "S2", "S3", "S4"])
    assert unmatched == ["S1", "S4"]
    assert list(table["No"]) == ["S1", "S4", "S2", "S3"]
    assert list(table.columns) == list(sanger.SANGER_BLAST_COLUMNS)
    # BLAST 查不到物種名的 "N/A" 原樣保留; 沒有結果的樣本其餘欄位是空的
    assert table.loc[table["No"] == "S3", "Scientific_name"].item() == "N/A"
    assert table.loc[table["No"] == "S1", "Scientific_name"].isna().item()


def test_result_when_blast_found_nothing(tmp_path: Path) -> None:
    """BLAST 完全沒有比對時原本會因讀不到空檔而整個失敗"""
    blast = tmp_path / "blast.txt"
    blast.write_text("")
    table, unmatched = sanger.build_sanger_result(blast, ["S1", "S2"])
    assert unmatched == ["S1", "S2"]
    assert list(table["No"]) == ["S1", "S2"]


def test_legacy_database_folder_is_found_only_where_5_0_put_it(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """5.0 以前 Sanger 的資料庫固定在 Trim2Sort 資料夾底下: 只用來預先帶入, 依 db-12S、db-CO1 的順序"""
    monkeypatch.setattr(sanger, "get_workspace_root", lambda: tmp_path)
    assert sanger.legacy_database_dir() is None
    (tmp_path / "db-CO1").mkdir()
    assert sanger.legacy_database_dir() == tmp_path / "db-CO1"
    (tmp_path / "db-12S").mkdir()
    assert sanger.legacy_database_dir() == tmp_path / "db-12S"


def test_database_path_blast_cannot_read_is_reported_before_analysis(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Windows 上 BLAST 讀不到路徑含中文的資料庫 (實測): 開始前就擋, 不等到 BLAST 步驟"""
    db_dir = tmp_path / "資料庫"
    db_dir.mkdir()
    (db_dir / "12S.ndb").write_bytes(b"")
    monkeypatch.setattr("src.utils.path_utils.is_windows", lambda: True)
    problem = ngs.blast_database_problem(db_dir, "12S")
    assert problem is not None and problem[0] == "路徑含非英文字元"
    monkeypatch.setattr("src.utils.path_utils.is_windows", lambda: False)
    assert ngs.blast_database_problem(db_dir, "12S") is None
    assert ngs.blast_database_problem(db_dir, "16S") is not None  # 資料夾裡沒有這個資料庫


def test_blastn_finds_the_database_by_name_from_its_folder(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """-db 只給名稱、靠 cwd: 給完整路徑時, 路徑有空白就會被 BLAST 拆成兩個資料庫 (實測)"""
    calls: list[tuple[list[str], Path]] = []
    monkeypatch.setattr(sanger, "run_command", lambda cmd, cwd: calls.append((cmd, cwd)))
    db_dir = tmp_path / "db with space"
    sanger.run_sanger_blast(
        tmp_path / "blastn", tmp_path / "q.fasta", tmp_path / "o.txt", db_dir, "12S"
    )
    ((command, cwd),) = calls
    assert command[command.index("-db") + 1] == "12S"
    assert cwd == db_dir


def test_report_summary_distinguishes_clean_and_partial_runs(tmp_path: Path) -> None:
    clean = sanger.SangerReport(3, 3, (), tmp_path / "r.xlsx", tmp_path / "r_zh.xlsx", ())
    partial = sanger.SangerReport(
        3, 2, ("S1",), tmp_path / "r.xlsx", None, ("沒有設定中文名對照表",)
    )
    assert clean.all_ok and not partial.all_ok
    assert "沒有結果 1" in partial.summary() and "S1" in partial.summary()


def test_numeric_sample_ids_stay_text(tmp_path: Path) -> None:
    """檔名是純數字 (001.ab1) 時編號不可被讀成整數

    實測: 讀成整數後 "001" 對不上 1, 該樣本被誤列為沒有結果, 結果表同時出現 001 與 1 兩列;
    之後依 No 排序時字串與整數混在一起還會直接出錯。
    """
    blast = tmp_path / "blast.txt"
    blast.write_text("001\t99.5\t100\tAus bus\tAB1\t170\n310\t98.0\t97\tCus dus\tAB2\t168\n")
    table, unmatched = sanger.build_sanger_result(blast, ["001", "310", "312"])
    assert unmatched == ["312"]
    assert list(table["No"]) == ["312", "001", "310"]
    assert all(isinstance(value, str) for value in table["No"])
    assert list(table.sort_values(by="No")["No"]) == ["001", "310", "312"]


def test_both_result_files_list_samples_in_the_same_order(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """含中文名的 _zh 版與 .xlsx 同一個順序 (沒有結果的樣本在最前面); 原本 _zh 版另外依編號排序"""
    import pandas as pd

    from src.utils.path_utils import find_latest_ref_file

    monkeypatch.setattr(sanger, "merge_ab1_to_fastq", lambda _files, _fastq: None)
    monkeypatch.setattr(sanger, "trim_with_cutadapt", lambda *_a: None)
    monkeypatch.setattr(sanger, "primer_found_note", lambda *_a: "")
    monkeypatch.setattr(
        sanger, "convert_fastq_to_fasta", lambda _q, fasta: fasta.write_text(">x\nA\n")
    )
    monkeypatch.setattr(
        sanger,
        "run_sanger_blast",
        lambda _exe, _query, out, _dir, _name: out.write_text(
            "310\t98.0\t97\tCus dus\tAB2\t168\n001\t99.5\t100\tAus bus\tAB1\t170\n"
        ),
    )
    prefix = tmp_path / "out"
    report = sanger.run_sanger_analysis(
        [Path("312.ab1"), Path("001.ab1"), Path("310.ab1")],
        sanger.SangerConfig(),
        tmp_path,
        "12S",
        prefix,
        {"cutadapt": Path("c"), "blastn": Path("b")},
        ref_path=find_latest_ref_file(),
    )
    assert report.zh_file is not None
    plain = pd.read_excel(report.result_file, dtype=str)["No"].tolist()
    assert plain[0] == "312" and set(plain) == {"312", "001", "310"}
    assert pd.read_excel(report.zh_file, dtype=str)["No"].tolist() == plain


def test_output_prefix_ignores_other_sample_counts(tmp_path: Path) -> None:
    now = datetime(2026, 12, 12, 9, 5, 7)
    (tmp_path / "12.12_N=10.xlsx").write_text("另一批 10 個樣本的結果")
    assert sanger.choose_output_prefix(tmp_path, 1, now).name == "12.12_N=1"


# ---------- 開始前的檢查與取消 ----------


def _fake_tools(ok: bool = True):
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


@pytest.fixture
def ready(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> sanger.SangerRequest:
    """資料庫、工具、ab1 都齊全的請求; 各測試再破壞其中一項"""
    db_dir = tmp_path / "shared db"  # 與 NGS 共用的資料夾; 路徑有空白也要能用
    db_dir.mkdir()
    (db_dir / "12S_fish.ndb").write_bytes(b"")
    monkeypatch.setattr(sanger, "check_tools", _fake_tools(True))
    samples, outputs = tmp_path / "samples", tmp_path / "outputs"
    samples.mkdir()
    outputs.mkdir()
    (samples / "A01.ab1").write_bytes(b"")
    return sanger.SangerRequest(db_dir, "12S_fish", samples, outputs, ref_path="C:/ref/ref_x.xlsx")


def _preflight_field(request: sanger.SangerRequest) -> str:
    with pytest.raises(PreflightError) as excinfo:
        sanger.prepare_sanger_run(request)
    assert excinfo.value.title and excinfo.value.message
    return excinfo.value.field


def test_prepare_sanger_run_succeeds_and_records_the_ref_used(
    ready: sanger.SangerRequest,
) -> None:
    run = sanger.prepare_sanger_run(ready)
    assert run.sample_count == 1
    versions = Path(f"{run.output_prefix}_versions.txt").read_text(encoding="utf-8")
    assert "C:/ref/ref_x.xlsx" in versions


def test_versions_file_records_the_chosen_primer_set_cutoff_and_database(
    ready: sanger.SangerRequest,
) -> None:
    """Primer 組合與門檻改成可調之後, versions.txt 要記下這次實際用的值 (不是預設值)"""
    from dataclasses import replace

    config = sanger.SangerConfig(primer_set=COI_F1R1, quality_cutoff=20)
    run = sanger.prepare_sanger_run(replace(ready, config=config))
    versions = Path(f"{run.output_prefix}_versions.txt").read_text(encoding="utf-8")
    for expected in (
        "Primer 組合: COI F1/R1",
        f"正向 Primer（5'→3'）: {COI_F1R1.forward}",
        f"反向 Primer（5'→3'）: {COI_F1R1.reverse}",
        "品質修剪門檻: 20",
        f"BLAST 資料庫: 12S_fish ({ready.database_dir})",
    ):
        assert expected in versions
    # 分析期間改設定不影響這次執行
    config.quality_cutoff = 5
    assert run.config.quality_cutoff == 20 and run.config.primer_set is COI_F1R1
    assert sanger.SangerConfig().primer_set is MIFISH_U


def test_tool_overrides_reach_the_tool_check(
    ready: sanger.SangerRequest, monkeypatch: pytest.MonkeyPatch
) -> None:
    from dataclasses import replace

    seen: list[dict[str, str] | None] = []

    def fake(names, explicit=None):
        seen.append(explicit)
        return _fake_tools(True)(names, explicit)

    monkeypatch.setattr(sanger, "check_tools", fake)
    sanger.prepare_sanger_run(replace(ready, tool_overrides={"cutadapt": "", "blastn": "C:/b.exe"}))
    assert seen == [{"blastn": "C:/b.exe"}]


def test_prepare_sanger_run_each_failure_names_its_field(
    ready: sanger.SangerRequest, monkeypatch: pytest.MonkeyPatch
) -> None:
    from dataclasses import replace

    assert _preflight_field(replace(ready, samples_dir=ready.samples_dir / "no")) == "samples"
    assert _preflight_field(replace(ready, outputs_dir=ready.outputs_dir / "no")) == "outputs"
    assert _preflight_field(replace(ready, database_selector="不存在")) == "database"
    (ready.samples_dir / "A01.ab1").unlink()
    assert _preflight_field(ready) == "samples"  # 沒有 ab1
    (ready.samples_dir / "A01.ab1").write_bytes(b"")
    elsewhere = replace(ready, database_dir=ready.outputs_dir / "elsewhere")
    assert _preflight_field(elsewhere) == "database"  # 資料庫檔不在
    monkeypatch.setattr("src.utils.path_utils.is_windows", lambda: True)
    chinese = ready.database_dir.parent / "中文"
    chinese.mkdir()
    (chinese / "12S_fish.ndb").write_bytes(b"")
    assert _preflight_field(replace(ready, database_dir=chinese)) == "database"


def test_prepare_sanger_run_tool_problem_and_same_folder(
    ready: sanger.SangerRequest, monkeypatch: pytest.MonkeyPatch
) -> None:
    from dataclasses import replace

    same = replace(ready, outputs_dir=ready.samples_dir)
    assert _preflight_field(same) == "outputs"
    assert not list(ready.samples_dir.glob("*versions*"))  # 擋下前沒有寫任何檔
    monkeypatch.setattr(sanger, "check_tools", _fake_tools(False))
    assert _preflight_field(ready) == "tools"


def test_sanger_cancel_stops_before_the_next_step(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    cancel = threading.Event()
    calls: list[str] = []

    def read(_files, _fastq):
        calls.append("read")
        cancel.set()

    monkeypatch.setattr(sanger, "merge_ab1_to_fastq", read)
    monkeypatch.setattr(
        sanger, "trim_with_cutadapt", lambda *_a: pytest.fail("取消後不應再執行下一步")
    )
    steps: list[str] = []

    def report(text: str, fraction: float | None = None) -> None:
        steps.append(text)

    with pytest.raises(TaskCancelled):
        sanger.run_sanger_analysis(
            [Path("A.ab1")],
            sanger.SangerConfig(),
            tmp_path,
            "12S",
            tmp_path / "out",
            {"cutadapt": Path("c"), "blastn": Path("b")},
            report=report,
            cancel=cancel,
        )
    assert calls == ["read"] and len(steps) == 1
    assert len(sanger.SANGER_STEPS) == 4


def test_sanger_cancelled_before_the_first_step_does_nothing(tmp_path: Path) -> None:
    cancel = threading.Event()
    cancel.set()
    with pytest.raises(TaskCancelled):
        sanger.run_sanger_analysis(
            [Path("A.ab1")],
            sanger.SangerConfig(),
            tmp_path,
            "12S",
            tmp_path / "out",
            {},
            cancel=cancel,
        )
    assert not list(tmp_path.glob("out*"))
