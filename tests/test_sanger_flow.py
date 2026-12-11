"""Sanger 流程中不呼叫外部工具的部分: 樣本編號、輸出檔名、結果表、資料庫檢查"""

from datetime import datetime
from pathlib import Path

import pytest

from src import sanger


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


def test_missing_database_is_reported_before_analysis(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(sanger, "get_project_root", lambda: tmp_path)
    database = sanger.SANGER_DATABASES["Teleostei-12S"]
    with pytest.raises(sanger.SangerInputError, match="db-12S"):
        sanger.check_sanger_database(database)
    db_dir = tmp_path / database.folder
    db_dir.mkdir()
    (db_dir / f"{database.name}.ndb").write_bytes(b"")
    assert sanger.check_sanger_database(database) == db_dir


def test_report_summary_distinguishes_clean_and_partial_runs(tmp_path: Path) -> None:
    clean = sanger.SangerReport(3, 3, (), tmp_path / "r.xlsx", tmp_path / "r_zh.xlsx", ())
    partial = sanger.SangerReport(
        3, 2, ("S1",), tmp_path / "r.xlsx", None, ("沒有設定中文名對照表",)
    )
    assert clean.all_ok and not partial.all_ok
    assert "沒有結果 1" in partial.summary() and "S1" in partial.summary()


def test_every_database_option_has_an_existing_primer_file() -> None:
    from src.utils.path_utils import get_primer_path

    for label, database in sanger.SANGER_DATABASES.items():
        assert get_primer_path(database.primer_file).is_file(), label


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


def test_output_prefix_ignores_other_sample_counts(tmp_path: Path) -> None:
    now = datetime(2026, 12, 12, 9, 5, 7)
    (tmp_path / "12.12_N=10.xlsx").write_text("另一批 10 個樣本的結果")
    assert sanger.choose_output_prefix(tmp_path, 1, now).name == "12.12_N=1"
