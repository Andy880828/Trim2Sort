"""中文名對照表更新腳本 (scripts/update_ref.py) 的規則測試

只用很小的合成資料: 不連網 (對外請求一律換成假的 urlopen)、不讀真實名錄。
R1-R8 (見 update_ref.py 檔頭) 每條規則都有正例與反例; 守門 (audit_output) 每一項都有會紅的例子。
"""

from collections import Counter
from datetime import UTC, datetime, timedelta
from email.message import Message
import importlib.util
import io
import json
from pathlib import Path
import urllib.error
import urllib.parse

import pandas as pd
import pytest

from src.utils.path_utils import get_app_root

_path = get_app_root() / "scripts" / "update_ref.py"
_spec = importlib.util.spec_from_file_location("update_ref", _path)
assert _spec is not None and _spec.loader is not None
ur = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(ur)

DATE = "2026-12-12"


def old_row(name: str, **cells: str) -> dict[str, str]:
    row = dict.fromkeys(ur.REF_COLUMNS, "")
    row["Scientific_name"] = name
    row.update(cells)
    return row


def dwca(
    taxon_id: str,
    name: str,
    status: str = "accepted",
    *,
    cn: str = "",
    family: str = "Fam",
    accepted_id: str = "",
    accepted_name: str = "",
    cls: str = "Actinopteri",
    phylum: str = "Chordata",
) -> dict[str, str]:
    return {
        "taxonID": taxon_id,
        "scientificName": name,
        "taxonomicStatus": status,
        "vernacularName": cn,
        "family": family,
        "acceptedNameUsageID": accepted_id or taxon_id,
        "acceptedNameUsage": accepted_name or name,
        "class": cls,
        "phylum": phylum,
    }


def lookup_of(*rows: dict[str, str]):
    return ur.build_taicol_lookup(rows)


def synonym_lookup():
    return lookup_of(
        dwca("1", "New name", cn="新名", family="FamB"),
        dwca("2", "Old name", "homotypic synonym", accepted_id="1", accepted_name="New name"),
    )


def merge(old: list[dict[str, str]], lookup=None, **sources):
    """沒給的來源一律不使用 (該步驟沒有判定)"""
    if lookup is not None:
        sources["lookup"] = lookup
    return ur.merge_reference(old, ur.Sources(**sources))


def cell(result, name: str, column: str) -> str:
    (row,) = [r for r in result.rows if r["Scientific_name"] == name]
    return row[column]


def reviewed(result, kind: str) -> dict[str, ur.ReviewItem]:
    return {r.name: r for r in result.review if r.kind == kind}


def ecof_rec(
    epithet: str,
    genus: str,
    status: str,
    current: str,
    family: str = "Ecofidae",
    *,
    habitat: str = "",
    distribution: str = "",
) -> dict[str, str]:
    return {
        "epithet": epithet,
        "genus": genus,
        "status": status,
        "current": current,
        "family": family,
        "subfamily": "",
        "habitat": habitat,
        "distribution": distribution,
    }


def ecof_for(cache: dict[str, list[dict[str, str]]]):
    """假的 ECoF 快取: 只回傳快取裡有的名稱 (與 ecof_records 相同)"""
    return lambda names: {n: (DATE, cache[n]) for n in names if n in cache}


def fishbase(
    species: tuple[tuple[int, str, str], ...] = (),
    synonyms: tuple[tuple[str, str, int], ...] = (),
    genera: tuple[tuple[str, str, str], ...] = (),
):
    """species: (SpecCode, 學名, 科); synonyms: (學名, 狀態, SpecCode); genera: (屬, 科, GenStatus)"""
    families = sorted({f for _, _, f in species} | {f for _, f, _ in genera})
    code = {family: index for index, family in enumerate(families, 1)}
    return ur.build_fishbase_index(
        [
            {"SpecCode": c, "Genus": n.split()[0], "Species": n.split()[1], "FamCode": code[f]}
            for c, n, f in species
        ],
        [{"FamCode": i, "Family": f} for f, i in code.items()],
        [
            {"SynGenus": n.split()[0], "SynSpecies": n.split()[1], "SpecCode": c, "Status": s}
            for n, s, c in synonyms
        ],
        [{"GenName": g, "FamCode": code[f], "GenStatus": s} for g, f, s in genera],
    )


def fb_species(*items: tuple[int, str, str]):
    """每個物種都有一筆 accepted name 的 synonyms 紀錄 (FishBase 的實際格式)"""
    return fishbase(items, tuple((n, "accepted name", c) for c, n, _ in items))


def fishdb_of(*items: tuple[str, str, str, str]) -> dict[str, ur.FishdbEntry]:
    """(學名, 中文名, 科, 科中文名)"""
    return {name: ur.FishdbEntry(cn, family, family_cn) for name, cn, family, family_cn in items}


def worms(verdicts: dict[str, ur.Verdict], asked: list[str] | None = None):
    def lookup(names: list[str]) -> dict[str, ur.Verdict]:
        if asked is not None:
            asked.extend(names)
        return {n: verdicts[n] for n in names if n in verdicts}

    return lookup


def worms_verdict(status: str, valid: str = "") -> ur.Verdict:
    return ur.Verdict(status, valid, ur.SOURCE_WORMS, DATE)


# --- 正規化 ---


def test_normalize_name_handles_nbsp_trailing_and_repeated_spaces() -> None:
    assert ur.normalize_name(" Sphyraena\xa0guachancho \t") == "Sphyraena guachancho"
    assert ur.normalize_name("A   b　c") == "A b c"


def test_normalized_duplicate_keeps_the_more_complete_row_and_logs_it() -> None:
    poor = old_row("Sphyraena\xa0guachancho", Family="Sphyraenidae")
    rich = old_row(
        "Sphyraena guachancho", Family="Sphyraenidae", Habitat="marine", Distribution="x"
    )
    result = merge([poor, rich], ur.Lookup())
    assert [r["Scientific_name"] for r in result.rows] == ["Sphyraena guachancho"]
    assert result.rows[0]["Habitat"] == "marine"
    assert result.stats["dup_dropped"] == 1
    assert any(c.reason == ur.REASON_DUP_DROPPED for c in result.changes)


def test_name_normalization_is_logged_and_applied() -> None:
    result = merge([old_row("Sphyraena\xa0guachancho ")], ur.Lookup())
    assert result.rows[0]["Scientific_name"] == "Sphyraena guachancho"
    (change,) = [c for c in result.changes if c.column == "Scientific_name"]
    assert "\\u00a0" in change.old  # 報告裡看得見被換掉的字元


def test_family_whitespace_and_notes_are_stripped() -> None:
    result = merge([old_row("Only old", Family="Chaetodontidae\t")], ur.Lookup())
    assert cell(result, "Only old", "Family") == "Chaetodontidae"


def test_rows_sorted_by_family_then_name_and_merge_is_deterministic() -> None:
    lookup = lookup_of(
        dwca("1", "B b", family="Zed"),
        dwca("2", "A a", family="Zed"),
        dwca("3", "C c", family="Alp"),
    )
    old = [old_row("Z z", Family="Mid")]
    first, second = merge(old, lookup), merge(old, lookup)
    assert [r["Scientific_name"] for r in first.rows] == ["C c", "Z z", "A a", "B b"]
    assert first.rows == second.rows and first.changes == second.changes
    assert first.review == second.review


# --- R1 有效名: ECoF → FishBase → WoRMS → 保留原值 ---


def test_r1_ecof_valid_as_itself_is_accepted_and_an_original_combination_is_a_synonym() -> None:
    accepted = ur.interpret_ecof("Aa bb", [ecof_rec("bb", "Xx", "Valid as", "Aa bb")], DATE)
    assert (accepted.status, accepted.valid_name, accepted.family) == (
        ur.VERDICT_ACCEPTED,
        "",
        "Ecofidae",
    )
    # 「Valid as X」而 X 不是 N: N 是 X 的原始組合 (換了屬), 與「Synonym of X」同樣是異名
    for status in ("Synonym of", "Valid as"):
        records = [ecof_rec("bb", "Xx", status, "Aa bb", "Newidae")]
        verdict = ur.interpret_ecof("Xx bb", records, DATE)
        assert (verdict.status, verdict.valid_name, verdict.family) == (
            ur.VERDICT_SYNONYM,
            "Aa bb",
            "Newidae",
        )
        assert (verdict.source, verdict.date) == (ur.SOURCE_ECOF, DATE)


@pytest.mark.parametrize(
    ("name", "records"),
    [
        ("Xx bb", [ecof_rec("bb", "Xx", "Uncertain as", "Aa bb")]),
        ("Xx bb", [ecof_rec("bb", "Xx", "Uncertain. Acanthuridae. Habitat: marine.", "")]),
        ("Xx bb", [ecof_rec("bb", "Xx", "Unknown. Atherinidae.", "")]),
        # 雜交種之類的特殊處置: current 只有屬名
        (
            "Apolemichthys armitagei",
            [ecof_rec("armitagei", "Apolemichthys", "Valid as", "Apolemichthys")],
        ),
        # 同名多筆而處置不同
        (
            "Xx bb",
            [
                ecof_rec("bb", "Xx", "Synonym of", "Aa bb"),
                ecof_rec("bb", "Xx", "Synonym of", "Cc dd"),
            ],
        ),
        # 只有別的原始組合 (查有效名時帶回的異名紀錄), 沒有 N 自己的
        ("Xx bb", [ecof_rec("cc", "Yy", "Synonym of", "Aa bb")]),
        ("Xx bb", []),
    ],
)
def test_r1_ecof_has_no_verdict_for_uncertain_special_conflicting_or_missing_records(
    name: str, records: list[dict[str, str]]
) -> None:
    verdict = ur.interpret_ecof(name, records, DATE)
    assert verdict.status == ur.VERDICT_NONE and "ECoF" in verdict.note


def test_r1_fishbase_accepted_synonym_and_undecidable_names() -> None:
    fb = fishbase(
        species=((1, "Aa bb", "Aidae"), (2, "Cc dd", "Cidae"), (3, "Ee ff", "Eidae")),
        synonyms=(
            ("Aa bb", "accepted name", 1),
            ("Cc dd", "provisionally accepted name", 2),
            ("Old aa", "synonym", 1),
            ("Two way", "synonym", 1),
            ("Two way", "ambiguous synonym", 2),
            ("Mis app", "misapplied name", 3),
            ("Mixed one", "misapplied name", 3),
            ("Mixed one", "synonym", 1),
            ("Lost xx", "synonym", 99),
        ),
    )

    def v(name: str):
        return ur.interpret_fishbase(name, fb)

    assert (v("Aa bb").status, v("Aa bb").family) == (ur.VERDICT_ACCEPTED, "Aidae")
    assert v("Cc dd").status == ur.VERDICT_ACCEPTED
    assert (v("Old aa").status, v("Old aa").valid_name, v("Old aa").family) == (
        ur.VERDICT_SYNONYM,
        "Aa bb",
        "Aidae",
    )
    assert v("Old aa").date == ur.FISHBASE_VERSION
    assert v("Mixed one").valid_name == "Aa bb"  # 誤用名的紀錄不算
    for name in (
        "Two way",
        "Mis app",
        "Lost xx",
        "Not there",
    ):  # 多個物種、只有誤用名、資料不全、查無
        assert v(name).status == ur.VERDICT_NONE and "FishBase" in v(name).note


def test_r1_order_is_ecof_then_fishbase_then_worms_and_worms_gets_only_the_rest() -> None:
    asked: list[str] = []
    fb = fishbase(
        species=((1, "Zz bb", "Fbidae"), (2, "Zz yy", "Fbidae")),
        synonyms=(("Aa bb", "synonym", 1), ("Cc dd", "synonym", 2)),
    )
    result = merge(
        [old_row(n) for n in ("Aa bb", "Cc dd", "Ee ff", "Gg hh")],
        ecof_for=ecof_for({"Aa bb": [ecof_rec("bb", "Aa", "Valid as", "Aa bb")]}),
        fishbase=fb,
        worms_for=worms({"Ee ff": worms_verdict(ur.VERDICT_SYNONYM, "Ww vv")}, asked),
    )
    assert cell(result, "Aa bb", "Valid_name") == ""  # ECoF 有判定: FishBase 的異名判定不用
    assert cell(result, "Cc dd", "Valid_name") == "Zz yy"
    assert cell(result, "Ee ff", "Valid_name") == "Ww vv"
    assert cell(result, "Gg hh", "Valid_name") == ""
    assert asked == ["Ee ff", "Gg hh"]
    stats = result.stats
    assert (
        stats["valid_src_ecof"],
        stats["valid_src_fishbase"],
        stats["valid_src_worms"],
        stats["valid_src_kept"],
    ) == (1, 1, 1, 1)
    sources = {c.name: c.source for c in result.changes if c.column == "Valid_name"}
    assert sources["Cc dd"] == f"FishBase {ur.FISHBASE_VERSION}"
    assert "WoRMS" in sources["Ee ff"] and DATE in sources["Ee ff"]
    assert set(reviewed(result, ur.DIFF_VALID_UNDECIDED)) == {"Gg hh"}


def test_r1_without_any_verdict_keeps_the_old_value_and_reviews_with_each_sources_reason() -> None:
    result = merge(
        [old_row("Aa bb", Valid_name="Cc dd"), old_row("Ee ff", Valid_name="Ee ff")],
        worms_for=worms({}),
    )
    assert cell(result, "Aa bb", "Valid_name") == "Cc dd"  # 查不到不等於有效名: 不清空
    assert cell(result, "Ee ff", "Valid_name") == ""  # 與學名相同: 依舊表慣例留空
    items = reviewed(result, ur.DIFF_VALID_UNDECIDED)
    assert set(items) == {"Aa bb", "Ee ff"}
    assert all(source in items["Aa bb"].note for source in ("ECoF", "FishBase", "WoRMS"))


def test_gbif_is_no_longer_a_source() -> None:
    assert not [name for name in dir(ur) if "gbif" in name.lower()]


# --- R2 科: ECoF (覆蓋完整時) → FishBase → 屬表 → 保留原值 ---


def test_family_mode_is_ecof_only_when_every_binomial_in_the_table_is_cached() -> None:
    full = ur.choose_family_mode(["Aa bb", "Cc dd", "Aa sp.", "Ee ff gg"], ["Aa bb", "Cc dd"])
    assert (full.ecof_first, full.binomials, full.covered) == (True, 2, 2)
    partial = ur.choose_family_mode(["Aa bb", "Cc dd"], ["Aa bb"])
    assert (partial.ecof_first, partial.binomials, partial.covered) == (False, 2, 1)
    assert not ur.choose_family_mode([], []).ecof_first


def test_family_comes_from_ecof_when_coverage_is_complete_and_from_fishbase_otherwise() -> None:
    """ECoF 與 FishBase 的科差異是成批的 (例 Oxudercidae 對 Gobiidae): 覆蓋不完整時全表用 FishBase"""
    ecof = {
        "Aa bb": [ecof_rec("bb", "Aa", "Valid as", "Aa bb", "Oxudercidae")],
        "Cc dd": [ecof_rec("dd", "Cc", "Valid as", "Cc dd", "Oxudercidae")],
    }
    fb = fb_species((1, "Aa bb", "Gobiidae"), (2, "Cc dd", "Gobiidae"))
    old = [old_row("Aa bb"), old_row("Cc dd")]

    complete = merge(old, ecof_for=ecof_for(ecof), fishbase=fb)
    assert complete.mode.ecof_first
    assert {r["Family"] for r in complete.rows} == {"Oxudercidae"}
    assert complete.stats["family_src_ecof"] == 2
    assert not reviewed(complete, ur.DIFF_FAMILY_ECOF)

    partial = merge(old, ecof_for=ecof_for({"Aa bb": ecof["Aa bb"]}), fishbase=fb)
    assert not partial.mode.ecof_first
    assert {r["Family"] for r in partial.rows} == {"Gobiidae"}  # 不是一列 ECoF、一列 FishBase
    assert partial.stats["family_src_fishbase"] == 2
    item = reviewed(partial, ur.DIFF_FAMILY_ECOF)["Aa bb"]
    assert (item.current, item.other) == ("Gobiidae", "Oxudercidae")
    # 有效名是逐列的事: ECoF 有判定的列仍依 ECoF
    assert partial.verdicts["Aa bb"].chosen.source == ur.SOURCE_ECOF


def test_family_falls_back_to_the_genus_table_by_valid_name_then_keeps_the_old_value() -> None:
    old = [
        old_row("Aa bb", Family="Old1", Valid_name="Cc dd"),  # 有效名的屬 Cc 在屬表
        old_row("Ee ff", Family="Old2"),  # 屬不在屬表
    ]
    result = merge(old, ncbi_genera=[{"Genus": "Cc", "Family": "Ncbiidae"}])
    assert cell(result, "Aa bb", "Family") == "Ncbiidae"
    assert cell(result, "Ee ff", "Family") == "Old2"
    assert set(reviewed(result, ur.DIFF_FAMILY_UNDECIDED)) == {"Ee ff"}
    assert (result.stats["family_src_genus"], result.stats["family_src_kept"]) == (1, 1)


# --- R3 屬表: 物種表有效名列的多數 → FishBase 的屬 → NCBI ---


def test_genus_table_takes_the_majority_of_valid_rows_then_fishbase_then_ncbi() -> None:
    fb = fishbase(
        species=(
            (1, "Aa bb", "Fam1"),
            (2, "Aa cc", "Fam1"),
            (3, "Aa dd", "Fam2"),
            (4, "Zz yy", "Fam3"),
        ),
        synonyms=(
            ("Aa bb", "accepted name", 1),
            ("Aa cc", "accepted name", 2),
            ("Aa dd", "accepted name", 3),
            ("Aa old", "synonym", 4),  # 異名列不投票
        ),
        genera=(("Bb", "FbGen", "valid"), ("Aa", "Fam9", "valid"), ("Inv", "Fam8", "synonym")),
    )
    ncbi = [{"Genus": g, "Family": "Ncbi"} for g in ("Aa", "Bb", "Cc", "Inv")]
    result = merge(
        [old_row(n) for n in ("Aa bb", "Aa cc", "Aa dd", "Aa old")], fishbase=fb, ncbi_genera=ncbi
    )
    genus = {g["Genus"]: g["Family"] for g in result.genus_rows}
    assert genus == {"Aa": "Fam1", "Bb": "FbGen", "Cc": "Ncbi", "Inv": "Ncbi"}
    assert set(reviewed(result, ur.DIFF_GENUS_SPLIT)) == {"Aa"}
    assert set(reviewed(result, ur.DIFF_GENUS_MINORITY)) == {"Aa dd"}
    assert set(reviewed(result, ur.DIFF_GENUS_NCBI)) == {"Cc", "Inv"}
    assert cell(result, "Aa dd", "Family") == "Fam2"  # 少數列不改, 列入 review 並豁免守門
    assert result.problems == []


def test_ncbi_family_notes_are_stripped_from_every_family_name() -> None:
    assert ur.clean_family("Cepolidae (in: ray-finned fishes)") == "Cepolidae"
    result = merge(
        [old_row("Aa bb", Family="Xidae (in: fishes) ")],
        ncbi_genera=[{"Genus": "Cc", "Family": "Cepolidae (in: ray-finned fishes)"}],
    )
    assert cell(result, "Aa bb", "Family") == "Xidae"
    assert result.genus_rows[0]["Family"] == "Cepolidae"


# --- R4 科中文名: 魚類名錄 → 舊表最常見 → TaiCOL → 留空 ---


def test_family_cn_order_is_fishdb_then_old_table_then_taicol_and_never_invented() -> None:
    asked: list[str] = []

    def taicol(families: list[str]) -> dict[str, str]:
        asked.extend(families)
        return {"Cidae": "丙科", "Didae": ""}

    old = [
        old_row("Aa bb", Family="Aidae", Family_cn="舊甲科"),
        old_row("Bb cc", Family="Bidae", Family_cn="乙科"),
        old_row("Bb dd", Family="Bidae", Family_cn="乙科"),
        old_row("Bb ee", Family="Bidae", Family_cn="少數科"),
        old_row("Cc dd", Family="Cidae"),
        old_row("Dd ee", Family="Didae"),
        old_row("Ee ff", Family="Weird name!"),
    ]
    result = merge(old, fishdb_family_cn={"Aidae": "甲科"}, taicol_family_cn_for=taicol)
    got = {r["Scientific_name"]: r["Family_cn"] for r in result.rows}
    assert got == {
        "Aa bb": "甲科",
        "Bb cc": "乙科",
        "Bb dd": "乙科",
        "Bb ee": "乙科",  # 同一個科只有一個中文名
        "Cc dd": "丙科",
        "Dd ee": "",
        "Ee ff": "",
    }
    assert asked == ["Cidae", "Didae"]  # 前兩步有中文名的科不查; 科名格式不對的不送
    assert set(reviewed(result, ur.DIFF_FAMILY_CN_MISSING)) == {"Didae", "Weird name!"}
    assert result.family_cn.source_of == {
        "Aidae": ur.FAMILY_CN_FROM_FISHDB,
        "Bidae": ur.FAMILY_CN_FROM_OLD,
        "Cidae": ur.FAMILY_CN_FROM_TAICOL,
    }
    assert result.stats["family_cn_missing_rows"] == 2


def test_old_family_cn_also_comes_from_the_base_tables_genus_sheet() -> None:
    """只出現在屬表的科: 以輸出為舊表重跑時, 中文名要從舊表的 genus 工作表找得到"""
    sources = ur.Sources(ncbi_genera=[{"Genus": "Aa", "Family": "Aidae"}])
    old_genus = [{"Genus": "Aa", "Family": "Aidae", "Family_cn": "甲科"}]
    with_sheet = ur.merge_reference([], sources, old_genus=old_genus)
    assert with_sheet.genus_rows == [{"Genus": "Aa", "Family": "Aidae", "Family_cn": "甲科"}]
    assert ur.merge_reference([], sources).genus_rows[0]["Family_cn"] == ""


# --- R5 物種中文名: 魚類名錄 → 名錄 (有效名) → 舊表 → TaiCOL → 空白 ---


def test_species_cn_order_fishdb_then_valid_names_entry_then_old_then_taicol() -> None:
    fishdb = fishdb_of(("Aa bb", "名錄甲", "Aidae", "甲科"), ("Vv ww", "名錄有效", "Aidae", "甲科"))
    lookup = lookup_of(
        dwca("1", "Aa bb", cn="臺甲"),
        dwca("2", "Cc dd", cn="臺丙"),
        dwca("3", "Ee ff", cn="臺戊"),
        dwca("4", "Gg hh", cn=""),
    )
    old = [
        old_row("Aa bb", Scientific_name_cn="舊甲"),
        old_row("Syn xx", Scientific_name_cn="舊異", Valid_name="Vv ww"),
        old_row("Cc dd", Scientific_name_cn="舊丙"),
        old_row("Ee ff"),
        old_row("Gg hh"),
    ]
    result = merge(old, lookup, fishdb=fishdb)
    got = {r["Scientific_name"]: r["Scientific_name_cn"] for r in result.rows}
    assert got == {
        "Aa bb": "名錄甲",
        "Syn xx": "名錄有效",
        "Cc dd": "舊丙",
        "Ee ff": "臺戊",
        "Gg hh": "",
        "Vv ww": "名錄有效",  # R8: 名錄有、表裡沒有的學名補成新列
    }
    # 舊表與 TaiCOL 不同而名錄沒有這個物種: 保留舊表, 列入 review; 名錄有的不列
    items = reviewed(result, ur.DIFF_CN_OLD_VS_TAICOL)
    assert set(items) == {"Cc dd"} and items["Cc dd"].other == "臺丙"
    stats = result.stats
    assert (stats["cn_src_fishdb_valid"], stats["cn_src_old"], stats["cn_src_taicol"]) == (1, 1, 1)
    assert (stats["cn_src_fishdb"], stats["cn_src_none"]) == (2, 1)


def test_private_use_values_are_skipped_and_characters_beyond_the_bmp_are_kept() -> None:
    lookup = lookup_of(dwca("1", "Aa bb", cn="臺甲"), dwca("2", "Cc dd", cn=""))
    fishdb = fishdb_of(("Gg hh", "\ue000", "Gidae", "庚科"))
    old = [
        old_row("Aa bb", Scientific_name_cn="壞\ue000字"),
        old_row("Cc dd", Scientific_name_cn="壞\ue123"),
        old_row("Ee ff", Scientific_name_cn="臺灣石𩼧"),
        old_row("Gg hh", Scientific_name_cn="舊庚"),
    ]
    result = merge(old, lookup, fishdb=fishdb)
    assert cell(result, "Aa bb", "Scientific_name_cn") == "臺甲"
    assert cell(result, "Cc dd", "Scientific_name_cn") == ""  # 壞字不留, 也不編造
    assert cell(result, "Ee ff", "Scientific_name_cn") == "臺灣石𩼧"
    assert cell(result, "Gg hh", "Scientific_name_cn") == "舊庚"
    (cleared,) = [
        c for c in result.changes if c.name == "Cc dd" and c.column == "Scientific_name_cn"
    ]
    assert cleared.reason == ur.REASON_CN_CLEARED and "\\ue123" in cleared.old


# --- R6 用字更正 ---


def test_blenny_character_and_simplified_forms_are_fixed_in_every_chinese_column() -> None:
    fishdb = fishdb_of(("Aa bb", "鳚魚", "Blenniidae", "鳚科"))
    lookup = lookup_of(dwca("1", "Cc dd", cn="黒鳗"))
    old = [old_row("Ee ff", Family="Tidae", Family_cn="鲉科", Scientific_name_cn=" 短額鲆 ")]
    result = merge(
        old,
        lookup,
        fishdb=fishdb,
        fishdb_family_cn={"Blenniidae": "鳚科"},
        ncbi_genera=[{"Genus": "Aa", "Family": "Blenniidae"}],
    )
    assert cell(result, "Aa bb", "Scientific_name_cn") == "䲁魚"
    assert cell(result, "Aa bb", "Family_cn") == "䲁科"
    assert cell(result, "Cc dd", "Scientific_name_cn") == "黑鰻"
    assert cell(result, "Ee ff", "Family_cn") == "鮋科"
    assert cell(result, "Ee ff", "Scientific_name_cn") == "短額鮃"
    assert result.genus_rows == [{"Genus": "Aa", "Family": "Blenniidae", "Family_cn": "䲁科"}]
    assert result.problems == []


def test_typo_list_matches_whole_values_only_and_also_fixes_the_fish_database() -> None:
    fishdb = fishdb_of(("Aa bb", "中間巨齒天鯛", "Apogonidae", "天竺鯛科"))
    old = [
        old_row("Cc dd", Scientific_name_cn="英式裸胸鯙"),
        old_row("Ee ff", Scientific_name_cn="英式裸胸鯙乙"),
    ]
    result = merge(old, fishdb=fishdb)
    assert cell(result, "Aa bb", "Scientific_name_cn") == "中間巨齒天竺鯛"
    assert cell(result, "Cc dd", "Scientific_name_cn") == "英氏裸胸鯙"
    assert cell(result, "Ee ff", "Scientific_name_cn") == "英式裸胸鯙乙"  # 不做模糊比對
    (change,) = [
        c for c in result.changes if c.name == "Cc dd" and c.column == "Scientific_name_cn"
    ]
    assert change.reason == ur.REASON_CN_FIXED and ur.tr(ur.REASON_TYPO_SHI) in change.source


def test_fix_tables_are_consistent() -> None:
    for key, (new, reason) in ur.CN_VALUE_FIXES.items():
        assert not any(char in key for char in ur.CN_CHAR_FIXES)  # 鍵是字元更正之後的寫法
        assert key != new and reason
    for char, (new, reason) in ur.CN_CHAR_FIXES.items():
        assert len(char) == 1 and new != char and reason
        assert not ur.CN_FORBIDDEN.search(new)
    assert ur.CN_CHAR_FIXES["鳚"][0] == "䲁"


def test_dead_fix_entries_are_reported() -> None:
    fixer = ur.CnFixer(values={**ur.CN_VALUE_FIXES, "不存在的錯字": ("不存在", "探針")})
    fixer.fix("英式裸胸鯙")
    fixer.fix("鳚科")
    dead = fixer.dead_entries()
    assert "不存在的錯字" in dead
    assert "英式裸胸鯙" not in dead and "鳚" not in dead


def test_a_typo_seen_in_any_source_of_a_row_counts_as_used() -> None:
    """名錄的值優先而 TaiCOL 有同一個錯字: TaiCOL 的條目仍然有用, 不是死條目"""
    fishdb = fishdb_of(("Mm xx", "黏皮鯔鰕虎", "Gobiidae", "鰕虎科"))
    lookup = lookup_of(dwca("1", "Mm xx", cn="黏皮輜鰕虎"))
    result = merge([old_row("Mm xx")], lookup, fishdb=fishdb)
    assert cell(result, "Mm xx", "Scientific_name_cn") == "黏皮鯔鰕虎"
    assert "黏皮輜鰕虎" not in result.fixer.dead_entries()


# --- R7 棲地與分布 ---


def test_habitat_and_distribution_are_filled_from_ecof_only_when_blank() -> None:
    ecof = {
        "Aa bb": [
            ecof_rec("bb", "Aa", "Valid as", "Aa bb", habitat="marine", distribution="Taiwan.")
        ],
        "Old aa": [ecof_rec("aa", "Old", "Synonym of", "Aa bb")],
    }
    old = [
        old_row("Aa bb", Habitat="brackish"),  # 有值的不動, 空白的分布填入
        old_row("Old aa"),  # 異名: 用有效物種 Aa bb 的紀錄
        old_row("Zz yy"),  # ECoF 沒有: 留空
    ]
    result = merge(old, ecof_for=ecof_for(ecof))
    assert (cell(result, "Aa bb", "Habitat"), cell(result, "Aa bb", "Distribution")) == (
        "brackish",
        "Taiwan.",
    )
    assert (cell(result, "Old aa", "Habitat"), cell(result, "Old aa", "Distribution")) == (
        "marine",
        "Taiwan.",
    )
    assert cell(result, "Zz yy", "Habitat") == cell(result, "Zz yy", "Distribution") == ""
    assert (result.stats["habitat_filled"], result.stats["distribution_filled"]) == (1, 2)
    sources = {c.source for c in result.changes if c.column in ("Habitat", "Distribution")}
    assert sources == {ur.tr("{source}（{date} 取得）", source="ECoF", date=DATE)}


# --- R8 列的範圍 ---


def test_base_rows_are_all_kept_and_fish_database_species_missing_from_the_table_are_added() -> (
    None
):
    fishdb = fishdb_of(("Aa bb", "甲", "Aidae", "甲科"), ("Nn ew", "新", "Nidae", "新科"))
    result = merge(
        [old_row("Aa bb"), old_row("Only old", Habitat="marine")],
        fishdb=fishdb,
        fishdb_family_cn={"Nidae": "新科"},
    )
    assert {r["Scientific_name"] for r in result.rows} == {"Aa bb", "Only old", "Nn ew"}
    assert result.stats["added_fishdb"] == 1
    assert (
        cell(result, "Nn ew", "Scientific_name_cn"),
        cell(result, "Nn ew", "Family"),
        cell(result, "Nn ew", "Family_cn"),
    ) == ("新", "Nidae", "新科")
    assert cell(result, "Only old", "Habitat") == "marine"
    assert any(c.reason == ur.REASON_ADDED_FISHDB for c in result.changes)


def test_taicol_rows_are_still_added_but_their_values_go_through_the_rules() -> None:
    fb = fishbase(
        ((1, "New name", "Fbidae"),), (("New name", "accepted name", 1), ("Old name", "synonym", 1))
    )
    result = merge([], synonym_lookup(), fishbase=fb)
    assert cell(result, "New name", "Valid_name") == ""
    assert cell(result, "Old name", "Valid_name") == "New name"
    assert cell(result, "Old name", "Scientific_name_cn") == "新名"  # TaiCOL (有效名的中文名)
    assert cell(result, "Old name", "Family") == "Fbidae"  # 科依 FishBase, 不是 TaiCOL 的 FamB
    assert result.stats["added_accepted"] == result.stats["added_synonym"] == 1


def test_merging_the_output_again_changes_nothing() -> None:
    """以輸出為舊表重跑, 輸出逐格相同 (含屬表)"""
    sources = {
        "lookup": synonym_lookup(),
        "fishdb": fishdb_of(("New name", "新名魚", "Fbidae", "新科")),
        "fishdb_family_cn": {"Fbidae": "新科"},
        "fishbase": fishbase(
            ((1, "New name", "Fbidae"), (2, "Ww vv", "Widae")),
            (
                ("New name", "accepted name", 1),
                ("Old name", "synonym", 1),
                ("Ww vv", "accepted name", 2),
            ),
        ),
        "ncbi_genera": [
            {"Genus": "New", "Family": "Fbidae"},
            {"Genus": "Zz", "Family": "Zidae"},
            {"Genus": "Yy", "Family": "Yidae"},
        ],
    }
    old = [
        old_row("Old name", Scientific_name_cn="英式裸胸鯙", Family="Xidae", Family_cn="鳚科"),
        old_row("Zz yy", Family="Zidae", Family_cn="乙科", Scientific_name_cn="鲉魚"),
        old_row("Ww vv", Family="Yidae", Family_cn="丙科"),  # 科改為 Widae, Yidae 只剩屬表有
    ]
    first = merge(old, **sources)
    assert first.problems == []
    assert {"Genus": "Yy", "Family": "Yidae", "Family_cn": "丙科"} in first.genus_rows
    second = ur.merge_reference(
        [dict(r) for r in first.rows], ur.Sources(**sources), old_genus=first.genus_rows
    )
    assert second.rows == first.rows
    assert second.genus_rows == first.genus_rows


# --- 守門 (audit_output) ---


def audit_fixture():
    rows = [
        old_row("Aa bb", Family="Aidae", Family_cn="甲科", Scientific_name_cn="甲魚"),
        old_row("Aa cc", Family="Bidae", Family_cn="乙科", Valid_name="Bb dd"),  # 異名列不比
        old_row("Zz yy", Family="Bidae", Family_cn="乙科"),  # 屬不在屬表
    ]
    genus = [{"Genus": "Aa", "Family": "Aidae", "Family_cn": "甲科"}]
    return rows, genus


def test_audit_passes_consistent_output() -> None:
    assert ur.audit_output(*audit_fixture(), set()) == []


def test_audit_flags_a_valid_row_whose_family_differs_from_its_genus_unless_exempt() -> None:
    rows, genus = audit_fixture()
    rows[0]["Family"] = "Bidae"
    rows[0]["Family_cn"] = "乙科"
    (problem,) = ur.audit_output(rows, genus, set())
    assert "Aa bb" in problem and "Aidae" in problem
    assert ur.audit_output(rows, genus, {"Aa bb"}) == []


def test_audit_flags_a_family_with_two_chinese_names_across_both_tables() -> None:
    rows, genus = audit_fixture()
    genus[0]["Family_cn"] = "別的甲科"
    (problem,) = ur.audit_output(rows, genus, set())
    assert "Aidae" in problem and "別的甲科" in problem


@pytest.mark.parametrize("bad", ["鳚魚", "短額鲆", "壞\ue000字", "黄鯔", "\u9f99魚"])
def test_audit_flags_forbidden_characters(bad: str) -> None:
    rows, genus = audit_fixture()
    rows[0]["Scientific_name_cn"] = bad
    (problem,) = ur.audit_output(rows, genus, set())
    assert ur.visible(bad) in problem


def test_audit_flags_family_names_with_notes() -> None:
    rows, genus = audit_fixture()
    rows[2]["Family"] = "Bidae (in: fishes)"
    problems = ur.audit_output(rows, genus, set())
    assert any("Bidae (in: fishes)" in p for p in problems)


@pytest.mark.parametrize("bad", ["(魚丹)科", "？科", "鰕虎科（暫）"])
def test_audit_flags_family_chinese_names_with_placeholders(bad: str) -> None:
    """來源缺字時用括號拆字或問號代替 (TaiCOL 的「(魚丹)科」): 不可原樣輸出"""
    rows, genus = audit_fixture()
    rows[1]["Family_cn"] = rows[2]["Family_cn"] = bad
    problems = ur.audit_output(rows, genus, set())
    assert problems and all(bad in p for p in problems)


@pytest.mark.parametrize("good", ["白線光腭鱸", "馬康氏蝰魚", "臺灣石𩼧", "鰕虎科", "䲁科", "鿕科"])
def test_audit_allows_traditional_characters_that_big5_lacks(good: str) -> None:
    """Big5 沒有的正字 (魚字旁的罕用字、擴充區的字) 與確認過的異體不可被當成簡體"""
    rows, genus = audit_fixture()
    rows[0]["Scientific_name_cn"] = good
    assert ur.audit_output(rows, genus, set()) == []


def test_audit_allows_the_cf_marker_in_species_names() -> None:
    rows, genus = audit_fixture()
    rows[0]["Scientific_name_cn"] = "點斑鱷牛尾魚 (似)"
    assert ur.audit_output(rows, genus, set()) == []


# --- ECoF 的查詢控制 (預設不連線) ---


def no_network(monkeypatch: pytest.MonkeyPatch) -> None:
    def urlopen(request, timeout=0):
        raise AssertionError(f"不應該連網：{request.full_url}")

    monkeypatch.setattr(ur.urllib.request, "urlopen", urlopen)


def test_ecof_records_use_only_the_existing_cache_by_default(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    no_network(monkeypatch)
    ur.NameCache(tmp_path / "ecof.jsonl").put(
        "Aa bb", DATE, [ecof_rec("bb", "Aa", "Valid as", "Aa bb")]
    )
    state = ur.EcofState()
    log = ur.RequestLog(tmp_path / "requests.log")
    out = ur.ecof_records(["Aa bb", "Cc dd", "Aa sp."], tmp_path, log, state)
    assert list(out) == ["Aa bb"]  # 沒有快取的名稱不在結果裡 (沒查過, 不是查無)
    assert state.used == out and not state.stopped and not log.this_run
    assert ur.parse_args([]).fetch_ecof is False


def test_ecof_block_stops_only_ecof_and_keeps_what_was_already_fetched(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    calls: list[str] = []

    def urlopen(request, timeout=0):
        calls.append(request.full_url)
        if len(calls) == 1:
            return HtmlResponse(ECOF_PAGE)
        raise urllib.error.HTTPError(request.full_url, 403, "No", Message(), io.BytesIO(b""))

    monkeypatch.setattr(ur.urllib.request, "urlopen", urlopen)
    log = ur.RequestLog(tmp_path / "requests.log")
    state = ur.EcofState(fetch=True)
    out = ur.ecof_records(["Aa bb", "Cc dd", "Ee ff"], tmp_path, log, state, sleep=lambda _s: None)
    assert list(out) == ["Aa bb"] and "403" in state.stopped
    assert len(calls) == 2  # 沒有重試
    ur.ecof_records(["Gg hh"], tmp_path, log, state, sleep=lambda _s: None)
    assert len(calls) == 2  # 停止後這次執行不再查


def test_genus_pages_give_the_same_verdict_as_a_species_query_or_nothing() -> None:
    """屬頁只有「現行名在這個屬」的紀錄: 能判定的要與按種查相同, 判定不了的不可當成查無"""
    pages = {
        "Aa": (
            DATE,
            [
                ecof_rec("bb", "Aa", "Valid as", "Aa bb", "Aaidae"),
                ecof_rec(
                    "xx", "Zz", "Synonym of", "Aa bb", "Aaidae"
                ),  # 別的屬描述、現為 Aa bb 的異名
                ecof_rec("cc", "Aa", "Synonym of", "Aa bb", "Aaidae"),  # 同屬的異名
                ecof_rec("uu", "Aa", "Uncertain as", "Aa uu", "Aaidae"),
            ],
        ),
        "Dd": (
            DATE,
            [ecof_rec("ee", "Aa", "Valid as", "Dd ee", "Ddidae")],
        ),  # 原始組合 Aa ee, 現在歸 Dd
        "Zz": (DATE, []),
    }
    names = ["Aa bb", "Aa cc", "Aa ee", "Zz xx", "Aa uu", "Aa nn", "Qq rr", "Dd ee"]
    got = ur.derive_from_genus_pages(names, pages)
    verdicts = {name: ur.interpret_ecof(name, records) for name, (_, records) in got.items()}
    assert verdicts["Aa bb"].status == ur.VERDICT_ACCEPTED and verdicts["Aa bb"].family == "Aaidae"
    assert len(got["Aa bb"][1]) == 3  # 有效名的紀錄連同它名下的異名, 和按種查回來的一樣
    assert (verdicts["Aa cc"].status, verdicts["Aa cc"].valid_name) == (ur.VERDICT_SYNONYM, "Aa bb")
    # 移到別屬的名稱: 紀錄在現在那個屬 (Dd) 的屬頁裡
    assert (verdicts["Aa ee"].status, verdicts["Aa ee"].valid_name) == (ur.VERDICT_SYNONYM, "Dd ee")
    assert (verdicts["Zz xx"].status, verdicts["Zz xx"].valid_name) == (ur.VERDICT_SYNONYM, "Aa bb")
    assert verdicts["Dd ee"].status == ur.VERDICT_ACCEPTED
    # 不確定的處置、池裡沒有的名稱、自己的屬沒查過的名稱: 都不採用 (留給按種查)
    assert set(got) == {"Aa bb", "Aa cc", "Aa ee", "Zz xx", "Dd ee"}
    # 自己的屬沒查過就不採用異名的判定: 可能漏掉「Valid as」
    assert "Zz xx" not in ur.derive_from_genus_pages(["Zz xx"], {"Aa": pages["Aa"]})


def test_ecof_fetch_asks_genus_pages_first_and_species_pages_only_for_the_rest(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """--fetch-ecof 的請求數: 一個屬一個請求, 屬頁判定不了的名稱才各送一個; 按種的快取優先"""
    genus_pages = {
        "Aa": [
            ecof_rec("bb", "Aa", "Valid as", "Aa bb"),
            ecof_rec("cc", "Aa", "Synonym of", "Aa bb"),
        ],
        "Ee": [],
    }
    species_pages = {"Aa dd": [ecof_rec("dd", "Aa", "Synonym of", "Gg dd")], "Ee ff": []}
    calls: list[str] = []

    def urlopen(request, timeout=0):
        calls.append(request.full_url)
        return HtmlResponse(request.full_url)

    def parse(page: str) -> list[dict[str, str]]:
        query = dict(part.split("=") for part in page.split("?")[1].split("&"))
        if query["species"]:
            return species_pages[f"{query['genus']} {query['species']}"]
        return genus_pages[query["genus"]]

    monkeypatch.setattr(ur.urllib.request, "urlopen", urlopen)
    monkeypatch.setattr(ur, "parse_ecof", parse)
    ur.NameCache(tmp_path / "ecof.jsonl").put(
        "Hh ii", DATE, [ecof_rec("ii", "Hh", "Valid as", "Hh ii")]
    )
    state = ur.EcofState(fetch=True)
    log = ur.RequestLog(tmp_path / "requests.log")
    names = ["Aa bb", "Aa cc", "Aa dd", "Ee ff", "Hh ii"]
    out = ur.ecof_records(
        names, tmp_path, log, state, sleep=lambda _s: None, now=datetime(2026, 12, 13, tzinfo=UTC)
    )
    assert not state.stopped
    # 2 個屬頁 (Aa、Ee; Hh 已有按種快取不查) + 2 個按種 (Aa dd 移到別屬、Ee ff 查無)
    assert len(calls) == 4 and [url.endswith("species=") for url in calls] == [
        True,
        True,
        False,
        False,
    ]
    assert set(out) == set(names)
    assert set(state.from_genus) == {"Aa bb", "Aa cc"}
    assert (
        out["Ee ff"][1] == [] and ur.interpret_ecof("Aa dd", out["Aa dd"][1]).valid_name == "Gg dd"
    )
    # 再跑一次不發請求; 之後若按種查到了, 以按種的結果為準
    ur.ecof_records(
        names,
        tmp_path,
        log,
        ur.EcofState(fetch=True),
        sleep=lambda _s: None,
        now=datetime(2026, 12, 13, tzinfo=UTC),
    )
    assert len(calls) == 4
    ur.NameCache(tmp_path / "ecof.jsonl").put("Aa cc", DATE, [])
    again = ur.EcofState()
    assert ur.ecof_records(names, tmp_path, log, again)["Aa cc"][1] == []
    assert set(again.from_genus) == {"Aa bb"}


def test_fetch_ecof_and_offline_cannot_be_combined(tmp_path: Path) -> None:
    args = ur.parse_args(["--fetch-ecof", "--offline", "--work-dir", str(tmp_path / "w")])
    with pytest.raises(ur.UpdateError):
        ur.build_reference(args)
    assert not (tmp_path / "w").exists()


def test_fetch_ecof_help_warns_about_the_block(capsys: pytest.CaptureFixture[str]) -> None:
    with pytest.raises(SystemExit):
        ur.parse_args(["--help"])
    out = capsys.readouterr().out
    assert "--fetch-ecof" in out and "2026-12-13" in out


# --- FishBase 與魚類名錄的讀取 ---


def test_fishbase_index_skips_unmatched_synonym_rows_and_invalid_or_ambiguous_genera() -> None:
    fb = ur.build_fishbase_index(
        [
            {"SpecCode": 1, "Genus": "Aa", "Species": "bb", "FamCode": 1},
            {"SpecCode": 2, "Genus": "Cc", "Species": float("nan"), "FamCode": 1},
        ],
        [{"FamCode": 1, "Family": "Aidae"}, {"FamCode": 2, "Family": "Bidae"}],
        [
            {"SynGenus": "Aa", "SynSpecies": "bb", "SpecCode": 1, "Status": "Accepted name"},
            {"SynGenus": "Xx", "SynSpecies": "yy", "SpecCode": 0, "Status": "synonym"},
        ],
        [
            {"GenName": "Aa", "FamCode": 1, "GenStatus": "valid"},
            {"GenName": "Dup", "FamCode": 1, "GenStatus": "valid"},
            {"GenName": "Dup", "FamCode": 2, "GenStatus": "valid"},
            {"GenName": "Syn", "FamCode": 2, "GenStatus": "synonym"},
        ],
    )
    assert fb.species == {1: ("Aa bb", "Aidae")}
    assert fb.synonyms == {"Aa bb": frozenset({("accepted name", 1)})}
    assert fb.genera == {"Aa": "Aidae"}


def test_fishbase_needs_pyarrow_and_says_how_to_install_it(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(ur.importlib.util, "find_spec", lambda _name: None)
    with pytest.raises(ur.UpdateError, match="--group ref"):
        ur.load_fishbase(tmp_path, ur.RequestLog(tmp_path / "requests.log"), True)


def test_fish_database_names_drop_the_author_and_families_come_from_the_parent_column() -> None:
    rows = [
        {
            "name": "Clarias fuscus (Lacepède, 1803)",
            "cn": "塘虱魚",
            "rank": "Species",
            "parent": "Family:Clariidae 鬍鯰科",
        },
        {"name": "Aa bb Smith, 1900", "cn": "甲", "rank": "Species", "parent": "Family:Aidae 甲科"},
        {"name": "Aa bb", "cn": "乙", "rank": "Species", "parent": "Family:Aidae 甲科"},
        {"name": "Cc dd ee", "cn": "丙", "rank": "Subspecies", "parent": "Family:Cidae 丙科"},
    ]
    entries, families = ur.build_fishdb_index(rows)
    # 同一個學名而中文名不同: 無法判定, 不收
    assert entries == {"Clarias fuscus": ur.FishdbEntry("塘虱魚", "Clariidae", "鬍鯰科")}
    assert families == {"Clariidae": "鬍鯰科", "Aidae": "甲科"}


# --- about 與 summary ---


def test_about_tells_the_truth_about_ecof_coverage_and_the_family_source() -> None:
    result = merge(
        [old_row("Aa bb"), old_row("Cc dd")],
        ecof_for=ecof_for({"Aa bb": [ecof_rec("bb", "Aa", "Valid as", "Aa bb")]}),
        fishbase=fb_species((1, "Aa bb", "Aidae"), (2, "Cc dd", "Cidae")),
    )
    about = dict(ur.about_rows(result, ur.RunInfo(fishbase="FishBase v26.06", ecof_fetched=DATE)))
    assert ur.tr(ur.ECOF_COVERAGE, covered=1, total=2, dates=DATE) in about["ecof"]
    assert ur.tr(ur.ECOF_NOT_FETCHED) in about["ecof"]
    assert ur.tr(ur.FAMILY_MODE_FISHBASE) in about["ecof"]
    assert about["source_Family"] == ur.tr(
        ur.ABOUT_FAMILY_FISHBASE, ecof=0, fb=2, genus=0, kept=0, differs=1
    )
    assert {
        "generated_at",
        "source_Valid_name",
        "source_Family",
        "source_genus",
        "source_Family_cn",
        "source_Scientific_name_cn",
        "source_cn_fixes",
        "source_Habitat_Distribution",
        "source_rows",
        "license",
    } <= set(about)
    assert "CC BY-NC" in about["license"]


def test_summary_lists_every_review_kind_even_when_empty() -> None:
    lines = ur.review_counts([ur.ReviewItem(ur.DIFF_FAMILY_ECOF, "Aa bb")])
    assert len(lines) == len(ur.REVIEW_KINDS)
    assert lines[0] == ur.tr("  {kind}：{count}", kind=ur.tr(ur.DIFF_FAMILY_ECOF), count=1)
    assert {kind for kind, _, _ in ur.REVIEW_KINDS} >= {
        r.kind for r in merge([old_row("Aa bb")], worms_for=worms({})).review
    }


# --- TaiCOL 名錄判讀 ---


def test_lookup_ignores_non_fish_and_includes_all_fish_classes() -> None:
    lookup = lookup_of(
        dwca("1", "Bird b", cls="Aves"),
        dwca("2", "Shark s", cls="Elasmobranchii"),
        dwca("3", "Lancelet l", cls="Leptocardii"),
        dwca("4", "Plant p", phylum="Tracheophyta", cls="Actinopteri"),
    )
    assert set(lookup.names) == {"Shark s"}


def test_synonym_inherits_valid_names_cn_and_family() -> None:
    info = synonym_lookup().names["Old name"]
    assert (info.status, info.valid_name, info.cn, info.family) == (
        "synonym",
        "New name",
        "新名",
        "FamB",
    )


# --- 輸出格式 ---


def test_workbook_first_sheet_is_ref_with_same_columns_and_clean_names(tmp_path: Path) -> None:
    rows = [old_row("A b", Family="F", Habitat="marine"), old_row("C d", Family="F")]
    genus = [{"Genus": "A", "Family": "F", "Family_cn": ""}]
    out = tmp_path / "ref_test.xlsx"
    ur.write_workbook(
        out, rows, genus, [("generated_at", "2026-01-01T00:00:00"), ("generator", "x")]
    )
    default = pd.read_excel(out)  # 程式讀的是第一個工作表
    assert list(default.columns) == list(ur.REF_COLUMNS)
    assert not default["Scientific_name"].duplicated().any()
    assert (default["Scientific_name"] == default["Scientific_name"].str.strip()).all()
    sheets = pd.read_excel(out, sheet_name=None)
    assert list(sheets) == ["ref", "genus", "about"]
    assert list(sheets["genus"].columns) == ["Genus", "Family", "Family_cn"]
    assert list(sheets["about"].columns) == ["key", "value"]
    assert pd.isna(default.loc[1, "Habitat"])  # 空字串寫成空儲存格, 讀回來是缺值


# --- 屬 -> 科 (NCBI) ---


def genus_fixture():
    # 1 根; 10 魚類綱; 20 非魚類綱; 11/12 魚的科; 21 非魚的科
    parent = {
        1: 1,
        10: 1,
        20: 1,
        11: 10,
        12: 10,
        21: 20,
        100: 11,
        101: 12,
        102: 11,
        103: 21,
        104: 10,
    }
    rank = {
        11: "family", 12: "family", 21: "family",
        100: "genus", 101: "genus", 102: "genus", 103: "genus", 104: "genus",
    }  # fmt: skip
    names = {
        11: "Fam1", 12: "Fam2", 21: "Fam9",
        100: "Aus", 101: "Aus", 102: "Bus", 103: "Cus", 104: "Dus",
    }  # fmt: skip
    return parent, rank, names


def test_genus_rows_keep_unique_ncbi_family_and_drop_conflicts_and_non_fish() -> None:
    parent, rank, names = genus_fixture()
    rows, skipped, stats = ur.build_genus_rows(parent, rank, names, {10})
    assert rows == [{"Genus": "Bus", "Family": "Fam1"}]
    reasons = {(s[1], s[2]) for s in skipped}
    assert ("Aus", ur.SKIP_GENUS_CONFLICT) in reasons  # 一個屬名對到兩個科
    assert ("Dus", ur.SKIP_GENUS_NO_FAMILY) in reasons  # 魚類但沒有科階層
    assert all(s[1] != "Cus" for s in skipped)  # 非魚類直接忽略
    assert stats["genus_conflict"] == 1


# --- 對外請求的保護 ---


class FakeResponse:
    def __init__(self, body: dict | list, status: int = 200) -> None:
        self.status = status
        self._body = json.dumps(body).encode()

    def __enter__(self):
        return self

    def __exit__(self, *exc: object) -> None:
        return None

    def read(self) -> bytes:
        return self._body


def test_blocked_response_stops_immediately_without_retry(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    calls: list[str] = []

    def fake_urlopen(request, timeout=0):
        calls.append(request.full_url)
        raise urllib.error.HTTPError(request.full_url, 429, "Too Many", Message(), io.BytesIO(b""))

    monkeypatch.setattr(ur.urllib.request, "urlopen", fake_urlopen)
    log = ur.RequestLog(tmp_path / "requests.log")
    with pytest.raises(ur.BlockedError):
        ur.fetch_family_cn(["Aidae", "Bidae"], tmp_path / "c", log, False, sleep=lambda _s: None)
    assert len(calls) == 1  # 沒有重試、也沒有繼續查下一個
    assert not list((tmp_path / "c").glob("*.json"))


def test_cached_families_are_not_requested_again_and_cache_resumes(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    cache = tmp_path / "c"
    cache.mkdir()
    (cache / "Aidae.json").write_text(
        json.dumps({"cn": "甲科", "found": True, "fetched": "2026-01-01"}), encoding="utf-8"
    )
    calls: list[str] = []

    def fake_urlopen(request, timeout=0):
        calls.append(request.full_url)
        data = [{"rank": "Family", "simple_name": "Bidae", "common_name_c": "乙科"}]
        return FakeResponse({"data": data})

    monkeypatch.setattr(ur.urllib.request, "urlopen", fake_urlopen)
    log = ur.RequestLog(tmp_path / "requests.log")
    result = ur.fetch_family_cn(
        ["Aidae", "Bidae", "Cidae"],
        cache,
        log,
        False,
        sleep=lambda _s: None,
        now=datetime(2026, 1, 1, tzinfo=UTC) + timedelta(days=ur.CACHE_MAX_AGE_DAYS),
    )
    assert len(calls) == 2  # Aidae 用快取 (剛好在期限內)
    assert result["Aidae"].cn == "甲科" and result["Bidae"].cn == "乙科"
    assert result["Cidae"].found is False  # 查無此科: 與「沒有中文名」「失敗」分得開
    assert (cache / "Cidae.json").exists()


def test_offline_with_missing_cache_fails_instead_of_degrading(tmp_path: Path) -> None:
    log = ur.RequestLog(tmp_path / "requests.log")
    with pytest.raises(ur.UpdateError):
        ur.fetch_family_cn(["Aidae"], tmp_path / "c", log, True)
    assert log.this_run == {}


def test_request_cap_applies_to_each_run_not_forever(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """上限只看這次執行: 若把先前的執行也算進去, 更新兩三次之後腳本就永遠不能再查"""
    path = tmp_path / "requests.log"
    path.write_text(f"{ur.API_HOST}\t200\tt\tu\n" * ur.MAX_API_REQUESTS, encoding="utf-8")
    calls: list[str] = []

    def fake_urlopen(request, timeout=0):
        calls.append(request.full_url)
        return FakeResponse({"data": []})

    monkeypatch.setattr(ur.urllib.request, "urlopen", fake_urlopen)
    log = ur.RequestLog(path)
    ur.fetch_family_cn(["Aidae"], tmp_path / "c", log, False, sleep=lambda _s: None)
    assert len(calls) == 1  # 先前的請求不擋這次

    log.this_run[ur.API_HOST] = ur.MAX_API_REQUESTS
    with pytest.raises(ur.UpdateError):
        ur.fetch_family_cn(["Bidae"], tmp_path / "c", log, False, sleep=lambda _s: None)
    assert len(calls) == 1  # 這次已達上限: 不再送出


def test_stale_family_cache_is_refreshed_online_but_kept_offline(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """快取不能永遠有效: 否則在同一台電腦「更新」只會得到上次的結果"""
    cache = tmp_path / "c"
    cache.mkdir()
    (cache / "Aidae.json").write_text(
        json.dumps({"cn": "舊名科", "found": True, "fetched": "2026-01-01"}), encoding="utf-8"
    )
    calls: list[str] = []

    def fake_urlopen(request, timeout=0):
        calls.append(request.full_url)
        data = [{"rank": "Family", "simple_name": "Aidae", "common_name_c": "新名科"}]
        return FakeResponse({"data": data})

    monkeypatch.setattr(ur.urllib.request, "urlopen", fake_urlopen)
    later = datetime(2026, 1, 1, tzinfo=UTC) + timedelta(days=ur.CACHE_MAX_AGE_DAYS + 1)
    log = ur.RequestLog(tmp_path / "requests.log")

    offline = ur.fetch_family_cn(["Aidae"], cache, log, True, now=later)
    assert offline["Aidae"].cn == "舊名科" and not calls

    online = ur.fetch_family_cn(["Aidae"], cache, log, False, sleep=lambda _s: None, now=later)
    assert online["Aidae"].cn == "新名科" and len(calls) == 1


def test_stale_download_is_fetched_again_online_but_kept_offline(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    dest = tmp_path / "data.zip"
    dest.write_bytes(b"old")
    fetched = datetime.fromtimestamp(dest.stat().st_mtime)
    fresh = fetched + timedelta(days=ur.CACHE_MAX_AGE_DAYS)
    stale = fetched + timedelta(days=ur.CACHE_MAX_AGE_DAYS + 1)
    downloads: list[str] = []

    def fake_download(url: str, target: Path, _log: object) -> ur.Downloaded:
        downloads.append(url)
        return ur.Downloaded(target, "2027-01-01", False)

    monkeypatch.setattr(ur, "download_file", fake_download)
    log = ur.RequestLog(tmp_path / "requests.log")
    ur.ensure_download("u", dest, log, False, now=fresh)
    ur.ensure_download("u", dest, log, True, now=stale)
    assert not downloads  # 期限內、或明講離線: 用快取
    ur.ensure_download("u", dest, log, False, now=stale)
    assert downloads == ["u"]


def test_invalid_names_are_never_treated_as_synonyms() -> None:
    """TaiCOL 的 invalid 混有誤用名: 不可用來新增列、填有效名、或改中文名與科

    實例: 名錄把 Thalassoma purpureum 記成 Chlorurus sordidus 的 invalid 名 (臺灣的舊紀錄是誤鑑定),
    但 Thalassoma purpureum 本身是全球有效的另一種魚。若當成異名, BLAST 比到它時會被套上
    鸚哥魚的中文名與科。
    """
    lookup = lookup_of(
        dwca("1", "Chlorurus sordidus", cn="藍頭綠鸚哥魚", family="Scaridae"),
        dwca(
            "2",
            "Thalassoma purpureum",
            "invalid",
            accepted_id="1",
            accepted_name="Chlorurus sordidus",
        ),
        dwca("3", "Other old", "invalid", accepted_id="1", accepted_name="Chlorurus sordidus"),
    )
    old = old_row(
        "Thalassoma purpureum", Family="Labridae", Family_cn="隆頭魚科", Scientific_name_cn="紫錦魚"
    )
    result = merge([old], lookup)
    rows = {r["Scientific_name"]: r for r in result.rows}

    # 舊表原有的列完全不動
    assert rows["Thalassoma purpureum"]["Scientific_name_cn"] == "紫錦魚"
    assert rows["Thalassoma purpureum"]["Family"] == "Labridae"
    assert rows["Thalassoma purpureum"]["Valid_name"] == ""
    # 不為 invalid 名新增列
    assert "Other old" not in rows
    assert set(rows) == {"Thalassoma purpureum", "Chlorurus sordidus"}
    assert result.stats["untrusted_skipped"] == 2
    assert {s[1] for s in result.skipped if s[2] == ur.SKIP_UNTRUSTED} == {
        "Thalassoma purpureum",
        "Other old",
    }


# --- WoRMS: 判讀回應 ---


def worms_rec(
    name: str,
    status: str = "accepted",
    valid: str | None = None,
    *,
    cls: str = "Teleostei",
    phylum: str = "Chordata",
    match: str = "exact",
    reason: str | None = None,
) -> dict:
    return {
        "scientificname": name,
        "status": status,
        "unacceptreason": reason,
        "valid_name": valid or name,
        "phylum": phylum,
        "class": cls,
        "match_type": match,
        "rank": "Species",
    }


def test_worms_accepted_and_synonym_are_decided() -> None:
    assert ur.interpret_worms("A b", [worms_rec("A b")]) == (ur.VERDICT_ACCEPTED, "", "")
    synonym = worms_rec("A b", "unaccepted", "Cc dd", reason="junior synonym")
    assert ur.interpret_worms("A b", [synonym]) == (ur.VERDICT_SYNONYM, "Cc dd", "")


@pytest.mark.parametrize(
    "status", ["nomen dubium", "taxon inquirendum", "uncertain", "alternate representation"]
)
def test_worms_non_simple_status_is_not_used_and_note_names_the_status(status: str) -> None:
    kind, valid, note = ur.interpret_worms("A b", [worms_rec("A b", status)])
    assert (kind, valid) == (ur.VERDICT_NONE, "") and status in note


def test_worms_status_that_names_the_kind_of_synonym_is_a_synonym() -> None:
    """實際回應的 status 欄常直接寫 superseded combination 等, 與 unaccepted 同樣是異名"""
    for status in sorted(ur.WORMS_SYNONYM_STATUSES):
        record = worms_rec("A b", status, "Cc dd")
        assert ur.interpret_worms("A b", [record]) == (ur.VERDICT_SYNONYM, "Cc dd", "")
    for status in ("junior homonym", "superseded rank", "nomen nudum", "temporary name"):
        assert ur.interpret_worms("A b", [worms_rec("A b", status, "Cc dd")])[0] == ur.VERDICT_NONE


def test_worms_misapplied_or_dubious_unaccepted_reason_is_not_used() -> None:
    for reason in ("misapplication", "nomen dubium"):
        record = worms_rec("A b", "unaccepted", "Cc dd", reason=reason)
        kind, _, note = ur.interpret_worms("A b", [record])
        assert kind == ur.VERDICT_NONE and reason in note


def test_worms_unaccepted_without_usable_valid_name_is_not_used() -> None:
    for valid in ("", "Genus", "C d (e)"):
        record = worms_rec("A b", "unaccepted", valid)
        record["valid_name"] = valid
        assert ur.interpret_worms("A b", [record])[0] == ur.VERDICT_NONE


def test_worms_only_exact_fish_records_count() -> None:
    assert ur.interpret_worms("A b", [])[0] == ur.VERDICT_NONE
    assert ur.interpret_worms("A b", [worms_rec("A b", match="near_1")])[0] == ur.VERDICT_NONE
    assert ur.interpret_worms("A b", [worms_rec("A c")])[0] == ur.VERDICT_NONE  # 名稱不同
    assert ur.interpret_worms("A b", [worms_rec("A b", cls="Mammalia")])[0] == ur.VERDICT_NONE
    assert ur.interpret_worms("A b", [worms_rec("A b", phylum="Mollusca")])[0] == ur.VERDICT_NONE
    # 非魚類的同名紀錄被忽略, 不影響魚類紀錄的判定
    mixed = [worms_rec("A b", cls="Gastropoda", phylum="Mollusca"), worms_rec("A b")]
    assert ur.interpret_worms("A b", mixed)[0] == ur.VERDICT_ACCEPTED


def test_worms_several_records_pointing_to_different_valid_names_are_undecidable() -> None:
    one = worms_rec("A b", "unaccepted", "Cc dd")
    two = worms_rec("A b", "unaccepted", "Ee ff")
    assert ur.interpret_worms("A b", [one, two])[0] == ur.VERDICT_NONE
    assert ur.interpret_worms("A b", [one, worms_rec("A b")])[0] == ur.VERDICT_NONE
    assert (
        ur.interpret_worms("A b", [one, dict(one)])[0] == ur.VERDICT_SYNONYM
    )  # 完全一致就沒有矛盾


# --- WoRMS 查詢: 快取、批次、429、上限 ---


class Net:
    """假的 WoRMS: 記錄每個請求, 依 worms 字典回應"""

    def __init__(self, monkeypatch: pytest.MonkeyPatch, worms: dict) -> None:
        self.urls: list[str] = []
        self.worms = worms
        monkeypatch.setattr(ur.urllib.request, "urlopen", self._urlopen)

    def _urlopen(self, request, timeout=0):
        url = request.full_url
        self.urls.append(url)
        parts = urllib.parse.urlsplit(url)
        query = urllib.parse.parse_qs(parts.query)
        assert parts.hostname == ur.WORMS_HOST and query["marine_only"] == ["false"]
        return FakeResponse([self.worms.get(n, []) for n in query["scientificnames[]"]])

    def count(self, host: str) -> int:
        return sum(1 for u in self.urls if urllib.parse.urlsplit(u).hostname == host)


def worms_lookup(tmp_path: Path, names: list[str], *, offline: bool = False, now=None):
    log = ur.RequestLog(tmp_path / "requests.log")
    out = ur.lookup_worms(names, tmp_path / "cache", log, offline, sleep=lambda _s: None, now=now)
    return out, log


def test_worms_lookup_decides_each_name_and_says_why_when_it_cannot(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    net = Net(
        monkeypatch,
        {
            "Aa bb": [worms_rec("Aa bb")],
            "Cc dd": [worms_rec("Cc dd", "unaccepted", "Ee ff")],
            "Gg hh": [worms_rec("Gg hh", "nomen dubium")],
        },
    )
    out, log = worms_lookup(tmp_path, ["Aa bb", "Cc dd", "Gg hh", "Zz zz"])
    assert out["Aa bb"].status == ur.VERDICT_ACCEPTED and out["Aa bb"].source == "WoRMS"
    assert (out["Cc dd"].status, out["Cc dd"].valid_name) == (ur.VERDICT_SYNONYM, "Ee ff")
    assert out["Gg hh"].status == ur.VERDICT_NONE and "nomen dubium" in out["Gg hh"].note
    assert out["Zz zz"].status == ur.VERDICT_NONE and "WoRMS" in out["Zz zz"].note
    assert net.count(ur.WORMS_HOST) == 1 and log.this_run[ur.WORMS_HOST] == 1  # 4 個名稱一批


def test_worms_requests_are_batched_by_fifty_and_user_agent_is_generic(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    net = Net(monkeypatch, {})
    names = [f"Genus s{chr(97 + i % 26)}{chr(97 + i // 26)}" for i in range(120)]
    worms_lookup(tmp_path, names)
    assert net.count(ur.WORMS_HOST) == 3  # 50 + 50 + 20
    assert "Mozilla" in ur.USER_AGENT and "Trim2Sort" not in ur.USER_AGENT
    assert not any("Andy" in u or "@" in u for u in net.urls)


def test_not_found_results_are_cached_and_a_rerun_sends_nothing(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    net = Net(monkeypatch, {"Aa bb": [worms_rec("Aa bb")]})
    first, _ = worms_lookup(tmp_path, ["Aa bb", "Zz zz"])
    sent = len(net.urls)
    second, log = worms_lookup(tmp_path, ["Aa bb", "Zz zz"])
    assert len(net.urls) == sent and not log.this_run  # 「查無」也有快取
    assert second == first
    offline, _ = worms_lookup(tmp_path, ["Aa bb", "Zz zz"], offline=True)
    assert offline == first


def test_worms_offline_cache_gap_is_an_explicit_not_queried_verdict(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """離線而快取沒有: 不連網、不當成查無, note 寫明是沒有查詢 (summary 會列出筆數)"""
    net = Net(monkeypatch, {"Aa bb": [worms_rec("Aa bb")]})
    worms_lookup(tmp_path, ["Aa bb"])
    sent = len(net.urls)
    out, log = worms_lookup(tmp_path, ["Aa bb", "Cc dd"], offline=True)
    assert len(net.urls) == sent and not log.this_run
    assert out["Aa bb"].status == ur.VERDICT_ACCEPTED
    assert out["Cc dd"].status == ur.VERDICT_NONE
    assert ur.tr(ur.DETAIL_OFFLINE_MISSING) in out["Cc dd"].note
    assert ur.tr(ur.DETAIL_NOT_FOUND) not in out["Cc dd"].note


def test_stale_worms_cache_is_refetched_online_only(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    net = Net(monkeypatch, {"Aa bb": [worms_rec("Aa bb")]})
    worms_lookup(tmp_path, ["Aa bb"])
    later = datetime.now(UTC) + timedelta(days=ur.CACHE_MAX_AGE_DAYS + 1)
    sent = len(net.urls)
    worms_lookup(tmp_path, ["Aa bb"], offline=True, now=later)
    assert len(net.urls) == sent  # 離線不受期限影響
    worms_lookup(tmp_path, ["Aa bb"], now=later)
    assert len(net.urls) == sent + 1


def test_names_that_do_not_look_like_scientific_names_are_not_sent(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    net = Net(monkeypatch, {})
    out, _ = worms_lookup(tmp_path, ["Abudefduf sp.", "C:\\Users\\x y", "a@b.c"])
    assert not net.urls
    assert all(v.status == ur.VERDICT_NONE and v.note for v in out.values())


def test_blocked_response_from_worms_stops_without_retry_or_cache(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    calls: list[str] = []

    def blocked(request, timeout=0):
        calls.append(request.full_url)
        raise urllib.error.HTTPError(request.full_url, 429, "Too Many", Message(), io.BytesIO(b""))

    monkeypatch.setattr(ur.urllib.request, "urlopen", blocked)
    with pytest.raises(ur.BlockedError):
        worms_lookup(tmp_path, ["Aa bb", "Cc dd"])
    assert len(calls) == 1
    assert not (tmp_path / "cache" / "worms.jsonl").exists()


def test_request_caps_are_per_run(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    net = Net(monkeypatch, {})
    monkeypatch.setattr(
        ur, "WORMS_SPEC", ur.SourceSpec(**{**ur.WORMS_SPEC.__dict__, "max_requests": 2})
    )
    names = [f"Genus s{chr(97 + i % 26)}{chr(97 + i // 26)}" for i in range(120)]
    with pytest.raises(ur.UpdateError, match=ur.WORMS_HOST):
        worms_lookup(tmp_path, names)
    assert net.count(ur.WORMS_HOST) == 2
    # 先前執行的紀錄不算進這次的上限; 已查的兩批有快取, 重跑只補第三批
    (tmp_path / "requests.log").write_text(f"{ur.WORMS_HOST}\t200\tt\tu\n" * 50, encoding="utf-8")
    monkeypatch.setattr(
        ur, "WORMS_SPEC", ur.SourceSpec(**{**ur.WORMS_SPEC.__dict__, "max_requests": 1})
    )
    worms_lookup(tmp_path, names)
    assert net.count(ur.WORMS_HOST) == 3


def test_worms_no_content_response_means_nothing_found(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    class NoContent(FakeResponse):
        def __init__(self) -> None:
            super().__init__({}, 204)

    def urlopen(_request, timeout=0):
        del timeout
        return NoContent()

    monkeypatch.setattr(ur.urllib.request, "urlopen", urlopen)
    out, _ = worms_lookup(tmp_path, ["Aa bb"])
    assert out["Aa bb"].status == ur.VERDICT_NONE


def test_malformed_worms_response_is_an_error_and_not_cached(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def one_group(_request, timeout=0):
        del timeout
        return FakeResponse([[]])

    monkeypatch.setattr(ur.urllib.request, "urlopen", one_group)
    with pytest.raises(ur.UpdateError):
        worms_lookup(tmp_path, ["Aa bb", "Cc dd"])  # 兩個名稱只回一組
    assert not (tmp_path / "cache" / "worms.jsonl").exists()


# --- NCBI 異名補列 ---


def node(taxid: int, *names: tuple[str, str], family: str = "Fam"):
    return ur.NcbiNode(taxid, tuple(names), family)


def sci(name: str) -> tuple[str, str]:
    return name, "scientific name"


def syn(name: str) -> tuple[str, str]:
    return name, "synonym"


def ref_rows():
    return [
        old_row("Aus bus", Scientific_name_cn="甲魚", Family="Fam", Family_cn="甲科"),
        old_row("Aus cus", Scientific_name_cn="甲魚", Family="Fam", Family_cn="甲科"),
        old_row("Dus eus", Scientific_name_cn="乙魚", Family="Fam", Family_cn="甲科"),
        old_row("Fus gus", Scientific_name_cn="丙魚", Family="Fam2", Family_cn="乙科"),
    ]


def added_names(result) -> set[str]:
    return {c.name for c in result.changes if c.reason == ur.REASON_ADDED_NCBI}


def ref_lookup():
    """ref_rows() 的每一列在 TaiCOL 都查得到 (NCBI 異名只複製 TaiCOL 查得到的列)"""
    return lookup_of(
        dwca("1", "Aus bus", cn="甲魚", family="Fam"),
        dwca("2", "Aus cus", cn="甲魚", family="Fam"),
        dwca("3", "Dus eus", cn="乙魚", family="Fam"),
        dwca("4", "Fus gus", cn="丙魚", family="Fam2"),
    )


def merge_ncbi(*nodes):
    return merge(ref_rows(), ref_lookup(), ncbi_nodes=nodes, labels=ur.SourceLabels(ncbi="N"))


def test_ncbi_synonym_is_added_when_matched_rows_are_the_same_species() -> None:
    result = merge_ncbi(node(1, sci("Aus bus"), syn("Aus cus"), syn("Aus new")))
    assert added_names(result) == {"Aus new"}
    row = {r["Scientific_name"]: r for r in result.rows}["Aus new"]
    assert (row["Scientific_name_cn"], row["Family"], row["Family_cn"]) == ("甲魚", "Fam", "甲科")
    assert row["Habitat"] == row["Distribution"] == "" and row["Valid_name"] == ""
    (change,) = [c for c in result.changes if c.name == "Aus new" and c.column == ur.COL_WHOLE_ROW]
    assert (change.reason, change.source) == (ur.REASON_ADDED_NCBI, "N")
    assert result.stats["added_ncbi"] == 1


def test_ncbi_synonym_with_one_matched_row_and_subspecies_names_is_added() -> None:
    result = merge_ncbi(node(1, sci("Aus bus"), syn("Aus bus subnew"), syn("Aus new")))
    assert added_names(result) == {"Aus bus subnew", "Aus new"}


def test_ncbi_synonym_is_not_added_when_matched_rows_disagree_on_cn_or_family() -> None:
    disagree_cn = merge_ncbi(node(1, sci("Aus bus"), syn("Dus eus"), syn("Aus new")))
    disagree_family = merge_ncbi(node(1, sci("Aus bus"), syn("Fus gus"), syn("Aus new")))
    for result in (disagree_cn, disagree_family):
        assert added_names(result) == set()
        (item,) = [s for s in result.skipped if s[1] == "Aus new"]
        assert item[2] == ur.SKIP_NCBI_MISMATCH and "taxid 1" in item[3]
        assert result.stats["ncbi_skipped"] == 1


def test_ncbi_node_with_no_matching_row_or_nothing_new_changes_nothing() -> None:
    assert added_names(merge_ncbi(node(1, sci("Zus new"), syn("Zus newer")))) == set()
    result = merge_ncbi(node(1, sci("Aus bus"), syn("Aus cus")))
    assert added_names(result) == set() and not result.skipped


def test_ncbi_matched_rows_without_cn_or_family_are_not_used() -> None:
    old = [old_row("Aus bus", Family="Fam"), old_row("Dus eus", Scientific_name_cn="乙魚")]
    lookup = lookup_of(
        dwca("1", "Aus bus", cn="", family="Fam"), dwca("2", "Dus eus", cn="乙魚", family="")
    )
    for matched in ("Aus bus", "Dus eus"):
        result = merge(old, lookup, ncbi_nodes=[node(1, sci(matched), syn("Aus new"))])
        assert added_names(result) == set()
        assert [s[2] for s in result.skipped] == [ur.SKIP_NCBI_NO_CN]


def test_ncbi_only_scientific_synonym_and_equivalent_name_classes_are_used() -> None:
    names = [sci("Aus bus")] + [
        (f"Aus {cls[:3]}{i}", cls)
        for i, cls in enumerate(
            [
                "includes",
                "misnomer",
                "misspelling",
                "in-part",
                "authority",
                "type material",
                "common name",
                "genbank synonym",
            ]
        )
    ]
    names += [("Aus equi", "equivalent name"), ("Aus synn", "synonym")]
    assert added_names(merge_ncbi(node(1, *names))) == {"Aus equi", "Aus synn"}


def test_ncbi_unaccepted_class_name_does_not_count_as_a_match() -> None:
    """對得上的列只看有效的名稱類別: misspelling 剛好等於表中某個名稱, 不能拿來認定物種"""
    result = merge_ncbi(node(1, ("Dus eus", "misspelling"), syn("Aus bus"), syn("Aus new")))
    assert added_names(result) == {"Aus new"}
    row = {r["Scientific_name"]: r for r in result.rows}["Aus new"]
    assert row["Scientific_name_cn"] == "甲魚"


@pytest.mark.parametrize(
    "bad",
    [
        "Aus sp.",
        "Aus sp",
        "Aus cf. new",
        "Aus aff new",
        "Aus 'new'",
        "Aus (Bus) new",
        "Aus x new",
        "Aus New",
        "aus new",
        "Aus new-x",
        "Aus new1",
        "Aus new var new",
        "Aus",
        "Aus new new new",
        "Aus sp. 'abc'",
        "Aus newé",
    ],
)
def test_ncbi_name_format_filter_rejects_non_species_names(bad: str) -> None:
    assert not ur.is_ncbi_species_name(bad)
    assert added_names(merge_ncbi(node(1, sci("Aus bus"), syn(bad)))) == set()


def test_ncbi_name_format_filter_accepts_species_and_subspecies() -> None:
    assert ur.is_ncbi_species_name("Aus new")
    assert ur.is_ncbi_species_name("Aus new fooi")


def test_ncbi_name_in_two_nodes_is_added_once_if_consistent_and_skipped_if_not() -> None:
    same = merge_ncbi(
        node(1, sci("Aus bus"), syn("Aus new")), node(2, sci("Aus cus"), syn("Aus new"))
    )
    assert added_names(same) == {"Aus new"} and same.stats["added_ncbi"] == 1
    clash = merge_ncbi(
        node(1, sci("Aus bus"), syn("Aus new")), node(2, sci("Dus eus"), syn("Aus new"))
    )
    assert added_names(clash) == set()
    assert [s[2] for s in clash.skipped] == [ur.SKIP_NCBI_MULTI_NODE]


def test_ncbi_added_rows_are_not_matched_against_by_other_nodes_in_the_same_run_unfairly() -> None:
    """已在表裡 (含 TaiCOL 新增) 的名稱不重複新增"""
    lookup = lookup_of(dwca("1", "Aus new", cn="甲魚", family="Fam"))
    result = merge(ref_rows(), lookup, ncbi_nodes=[node(1, sci("Aus bus"), syn("Aus new"))])
    assert added_names(result) == set() and result.stats["added_accepted"] == 1


def test_ncbi_synonym_row_goes_through_the_valid_name_rule_like_any_other_row() -> None:
    result = merge(
        ref_rows(),
        ref_lookup(),
        ncbi_nodes=[node(1, sci("Aus bus"), syn("Aus new"))],
        worms_for=worms({"Aus new": worms_verdict(ur.VERDICT_SYNONYM, "Aus bus")}),
    )
    assert cell(result, "Aus new", "Valid_name") == "Aus bus"


def test_fish_species_nodes_are_found_by_walking_up_to_the_fish_classes() -> None:
    # 1 根; 10 魚類綱; 20 非魚類綱; 100 魚的屬; 200 非魚的屬
    parent = {1: 1, 10: 1, 20: 1, 100: 10, 200: 20, 101: 100, 102: 101, 201: 200, 103: 100}
    rank = {
        100: "genus", 101: "species", 102: "subspecies", 200: "genus", 201: "species", 103: "no rank",
    }  # fmt: skip
    assert ur.fish_species_taxids(parent, rank, {10}) == {101, 102}


def test_read_ncbi_names_keeps_every_name_of_the_requested_nodes(tmp_path: Path) -> None:
    import tarfile

    names = (
        b"1\t|\tAus bus\t|\t\t|\tscientific name\t|\n"
        b"1\t|\tAus cus\t|\t\t|\tsynonym\t|\n"
        b"2\t|\tZus zus\t|\t\t|\tscientific name\t|\n"
    )
    path = tmp_path / "taxdump.tar.gz"
    with tarfile.open(path, "w:gz") as tar:
        info = tarfile.TarInfo("names.dmp")
        info.size = len(names)
        tar.addfile(info, io.BytesIO(names))
    nodes = ur.read_ncbi_names(path, {1}, {1: "Fam", 2: "Other"})
    assert nodes == [
        ur.NcbiNode(1, (("Aus bus", "scientific name"), ("Aus cus", "synonym")), "Fam")
    ]


def test_ncbi_synonym_is_not_added_when_the_matched_row_is_only_in_the_old_table() -> None:
    """舊表獨有的列科可能是錯的 (例: 把比目魚放進舌鰨科): 不能拿來複製"""
    old = [old_row("Aus bus", Scientific_name_cn="甲魚", Family="Wrong")]
    result = merge(old, ur.Lookup(), ncbi_nodes=[node(1, sci("Aus bus"), syn("Aus new"))])
    assert added_names(result) == set() and result.stats["added_ncbi"] == 0
    (item,) = result.skipped
    assert (item[1], item[2]) == ("Aus new", ur.SKIP_NCBI_NOT_IN_TAICOL)
    assert "Aus bus" in item[3]


def test_ncbi_synonym_is_not_added_if_any_matched_row_is_only_in_the_old_table() -> None:
    """對到的列有一列是舊表獨有的 (就算其他列一致) 也不新增: 寧可少補"""
    old = [
        old_row("Aus bus", Scientific_name_cn="甲魚", Family="Fam"),
        old_row("Aus old", Scientific_name_cn="甲魚", Family="Fam"),
    ]
    lookup = lookup_of(dwca("1", "Aus bus", cn="甲魚", family="Fam"))
    result = merge(
        old, lookup, ncbi_nodes=[node(1, sci("Aus bus"), syn("Aus old"), syn("Aus new"))]
    )
    assert added_names(result) == set()
    assert [s[2] for s in result.skipped] == [ur.SKIP_NCBI_NOT_IN_TAICOL]


def test_ncbi_synonym_is_not_added_when_the_ncbi_family_differs_from_the_matched_rows() -> None:
    """同名異物: NCBI 把 Pleuronectes bilineatus 當成鰈科 Lepidopsetta bilineata 的異名,
    TaiCOL 的同一個字串卻是舌鰨科 Paraplagusia bilineata 的原始組合, 兩者是不同的魚"""
    old = [
        old_row("Pleuronectes bilineatus", Scientific_name_cn="雙線鬚鰨", Family="Cynoglossidae")
    ]
    lookup = lookup_of(dwca("1", "Pleuronectes bilineatus", cn="雙線鬚鰨", family="Cynoglossidae"))
    for ncbi_family in ("Pleuronectidae", ""):  # 科不同; 節點找不到科
        result = merge(
            old,
            lookup,
            ncbi_nodes=[
                node(
                    1,
                    sci("Lepidopsetta bilineata"),
                    syn("Pleuronectes bilineatus"),
                    family=ncbi_family,
                )
            ],
        )
        assert "Lepidopsetta bilineata" not in {r["Scientific_name"] for r in result.rows}
        (item,) = result.skipped
        assert (item[1], item[2]) == ("Lepidopsetta bilineata", ur.SKIP_NCBI_FAMILY)
        assert f"Family=Cynoglossidae; NCBI={ncbi_family}" in item[3]
        assert result.stats["ncbi_skipped_family"] == 1 == result.stats["ncbi_skipped"]


def test_ncbi_synonym_is_added_when_the_ncbi_family_equals_the_matched_rows_family() -> None:
    result = merge_ncbi(node(1, sci("Aus bus"), syn("Aus new"), family="Fam"))
    assert added_names(result) == {"Aus new"}
    assert not merge_ncbi(node(1, sci("Aus bus"), syn("Aus new"), family="Fam2")).stats[
        "added_ncbi"
    ]


def test_ncbi_node_family_is_the_first_family_ancestor() -> None:
    parent = {1: 1, 10: 1, 11: 10, 12: 11, 100: 12, 101: 100, 102: 1}
    rank = {
        11: "family",
        10: "order",
        12: "genus",
        100: "species",
        101: "subspecies",
        102: "species",
    }
    names = {11: "Fam1", 12: "Aus"}
    families = ur.fish_species_families(parent, rank, names, [100, 101, 102])
    assert families == {100: "Fam1", 101: "Fam1"}  # 102 沒有 family 祖先: 不在結果裡


# --- 網頁來源: ECoF 與臺灣魚類資料庫 ---

ECOF_PAGE = (
    "<p>Species related to <i>Aa bb</i>: <b>[ 2 ] records</b></p>"
    '<p class="result" spid="1"><b><i>cc</i>, <i>Dd</i></b> Author 1900:1 '
    '[ref. <a href="getref.asp?id=1">1</a>]. &bull;Synonym of <i>Aa bb</i> (Smith 1850). '
    "<b>Current status:</b> Synonym of <i>Aa bb</i> (Smith 1850). Aaidae: Bbinae. "
    "Habitat: marine.</p>"
    '<p class="result" spid="2"><b><i>bb</i>, <i>Xx</i></b> Smith [J. L. B.] 1850:3. '
    "<b>Current status:</b> Valid as <i>Aa bb</i> (Smith 1850). Aaidae. Distribution: "
    "Western Pacific: Taiwan &amp; Japan. IUCN (2022): Least Concern. Habitat: marine, brackish.</p>"
)
ECOF_EMPTY = "<p>Species related to <i>Aa zz</i>: No records found.</p>"
BLOCK_PAGE = "<html><body>Your address has been blocked.</body></html>"


def fishdb_page(rows: list[tuple[str, str]], last_page: int) -> str:
    body = "".join(
        f'<tr><td><a href="/taxon/{i}-fishdb">{name}</a></td><td>{cn}</td><td>valid</td>'
        f'<td>x</td><td>Species</td><td><a href="/taxon/9-fishdb">Family:Aaidae</a></td></tr>'
        for i, (name, cn) in enumerate(rows)
    )
    pager = "".join(f'<a href="/taxalist?page={n}">{n}</a>' for n in range(1, last_page + 1))
    return f"<table><tr><th>h</th></tr>{body}</table>{pager}"


class HtmlResponse(FakeResponse):
    def __init__(self, text: str) -> None:
        self.status = 200
        self._body = text.encode("utf-8")


def test_parse_ecof_reads_status_valid_name_family_habitat_and_distribution() -> None:
    synonym, valid = ur.parse_ecof(ECOF_PAGE)
    assert (synonym["epithet"], synonym["genus"]) == ("cc", "Dd")
    assert (synonym["status"], synonym["current"]) == ("Synonym of", "Aa bb")
    assert (synonym["family"], synonym["subfamily"]) == ("Aaidae", "Bbinae")
    assert (valid["status"], valid["current"], valid["family"]) == ("Valid as", "Aa bb", "Aaidae")
    assert valid["subfamily"] == "" and valid["habitat"] == "marine, brackish"
    assert valid["distribution"] == "Western Pacific: Taiwan & Japan."


def test_parse_ecof_tells_nothing_found_from_a_page_that_is_not_a_result() -> None:
    assert ur.parse_ecof(ECOF_EMPTY) == []  # 查無是結果, 會進快取
    with pytest.raises(ur.UpdateError):  # 被擋時回的是 200 加一頁說明, 不可以當成查無
        ur.parse_ecof(BLOCK_PAGE)


def test_parse_fishdb_page_reads_rows_and_the_last_page_number() -> None:
    page = ur.parse_fishdb_page(
        fishdb_page([("Aa bb (Smith, 1850)", "甲魚"), ("Cc dd", "乙魚")], 7)
    )
    assert page["last_page"] == 7
    assert [(row["name"], row["cn"]) for row in page["rows"]] == [
        ("Aa bb (Smith, 1850)", "甲魚"),
        ("Cc dd", "乙魚"),
    ]
    assert page["rows"][0]["parent"] == "Family:Aaidae"
    with pytest.raises(ur.UpdateError):
        ur.parse_fishdb_page(BLOCK_PAGE)


def test_fetch_ecof_sends_only_binomials_and_reuses_the_cache(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    calls: list[str] = []

    def urlopen(request, timeout=0):
        calls.append(request.full_url)
        return HtmlResponse(ECOF_PAGE)

    monkeypatch.setattr(ur.urllib.request, "urlopen", urlopen)
    log = ur.RequestLog(tmp_path / "requests.log")
    names = ["Aa bb", "Aa bb cc", "Aa sp.", "Aa cf. bb"]
    out = ur.fetch_ecof(names, tmp_path / "cache", log, False, sleep=lambda _s: None)
    assert list(out) == ["Aa bb"] and len(out["Aa bb"][1]) == 2
    assert len(calls) == 1 and "genus=Aa&species=bb" in calls[0]
    ur.fetch_ecof(names, tmp_path / "cache", log, False, sleep=lambda _s: None)
    assert len(calls) == 1
    # 慢速來源的快取留得比一般來源久, 但仍會過期
    day = datetime.now(UTC)
    for days, expected in ((ur.CACHE_MAX_AGE_DAYS + 1, 1), (ur.SLOW_SOURCE_MAX_AGE_DAYS + 1, 2)):
        later = day + timedelta(days=days)
        ur.fetch_ecof(names, tmp_path / "cache", log, False, sleep=lambda _s: None, now=later)
        assert len(calls) == expected


def test_a_source_that_keeps_failing_is_not_sent_the_rest_of_the_names(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    calls: list[str] = []

    def urlopen(request, timeout=0):
        calls.append(request.full_url)
        return HtmlResponse(BLOCK_PAGE)

    monkeypatch.setattr(ur.urllib.request, "urlopen", urlopen)
    log = ur.RequestLog(tmp_path / "requests.log")
    names = [f"Aa s{chr(97 + i)}" for i in range(20)]
    with pytest.raises(ur.UpdateError):
        ur.fetch_ecof(names, tmp_path / "cache", log, False, sleep=lambda _s: None)
    assert len(calls) == ur.MAX_CONSECUTIVE_FAILURES
    assert not (tmp_path / "cache" / "ecof.jsonl").exists()


def test_scattered_failures_do_not_stop_the_run_early(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    calls: list[str] = []

    def urlopen(request, timeout=0):
        calls.append(request.full_url)
        return HtmlResponse(BLOCK_PAGE if len(calls) % 2 else ECOF_PAGE)

    monkeypatch.setattr(ur.urllib.request, "urlopen", urlopen)
    log = ur.RequestLog(tmp_path / "requests.log")
    names = [f"Aa s{chr(97 + i)}" for i in range(12)]
    with pytest.raises(ur.UpdateError):  # 有失敗的名稱仍然是錯誤, 但每個名稱都試過了
        ur.fetch_ecof(names, tmp_path / "cache", log, False, sleep=lambda _s: None)
    assert len(calls) == 12
    cached = (tmp_path / "cache" / "ecof.jsonl").read_text(encoding="utf-8").splitlines()
    assert len(cached) == 6


def test_fetch_fishdb_reads_every_page_in_order_and_resumes(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    calls: list[str] = []

    def urlopen(request, timeout=0):
        calls.append(request.full_url)
        number = int(request.full_url.rsplit("=", 1)[1])
        return HtmlResponse(fishdb_page([(f"Aa s{number}", f"魚{number}")], 2))

    monkeypatch.setattr(ur.urllib.request, "urlopen", urlopen)
    log = ur.RequestLog(tmp_path / "requests.log")
    _date, rows = ur.fetch_fishdb(tmp_path / "cache", log, False, sleep=lambda _s: None)
    assert [row["name"] for row in rows] == ["Aa s0", "Aa s1", "Aa s2"]
    assert len(calls) == 3
    ur.fetch_fishdb(tmp_path / "cache", log, False, sleep=lambda _s: None)
    assert len(calls) == 3


# ---------- R9 逐列查證更正 ----------


def _fix_rows() -> list[dict[str, str]]:
    return [
        {"Scientific_name": "Aus bus", "Valid_name": "", "Scientific_name_cn": "甲魚"},
        {"Scientific_name": "Aus cus", "Valid_name": "", "Scientific_name_cn": "乙魚"},
        {"Scientific_name": "Aus dus", "Valid_name": "Aus cus", "Scientific_name_cn": "乙魚"},
    ]


def test_row_fixes_set_only_the_named_columns_and_record_the_source() -> None:
    rows, stats = _fix_rows(), Counter()
    changes: list[ur.Change] = []
    fixes = {
        "Aus bus": ur.RowFix(valid_name="Aus cus", source="來源甲"),
        "Aus dus": ur.RowFix(valid_name="", cn="", source="來源乙"),
    }
    dead = ur.apply_row_fixes(rows, fixes, changes, stats)
    assert dead == []
    assert rows[0] == {
        "Scientific_name": "Aus bus",
        "Valid_name": "Aus cus",
        "Scientific_name_cn": "甲魚",
    }
    assert rows[1]["Scientific_name_cn"] == "乙魚"  # 沒有指定的列不動
    assert rows[2] == {"Scientific_name": "Aus dus", "Valid_name": "", "Scientific_name_cn": ""}
    assert stats["row_fixed"] == 2
    assert [(c.name, c.column, c.old, c.new, c.reason, c.source) for c in changes] == [
        ("Aus bus", "Valid_name", "", "Aus cus", ur.REASON_ROW_FIX, "來源甲"),
        ("Aus dus", "Valid_name", "Aus cus", "", ur.REASON_ROW_FIX, "來源乙"),
        ("Aus dus", "Scientific_name_cn", "乙魚", "", ur.REASON_ROW_FIX, "來源乙"),
    ]


def test_row_fixes_report_entries_that_do_nothing() -> None:
    """學名不在表裡、有效名指到表裡沒有的學名、規則已經得出同樣的值: 都不套用並回報, 不可默默略過"""
    rows, stats = _fix_rows(), Counter()
    changes: list[ur.Change] = []
    fixes = {
        "Aus zus": ur.RowFix(cn="丙魚"),
        "Aus bus": ur.RowFix(valid_name="Aus nowhere"),
        "Aus dus": ur.RowFix(valid_name="Aus cus", cn="乙魚"),
    }
    dead = ur.apply_row_fixes(rows, fixes, changes, stats)
    assert len(dead) == 3 and all(name in line for name, line in zip(fixes, dead, strict=True))
    assert "Aus nowhere" in dead[1]
    assert rows == _fix_rows() and changes == [] and stats["row_fixed"] == 0


def test_row_fix_table_is_well_formed() -> None:
    """ROW_FIXES 每一筆都有出處, 且至少指定一欄; 指定的有效名不可與學名相同 (本身有效要寫空字串)"""
    assert ur.ROW_FIXES, "空跑防護"
    for name, fix in ur.ROW_FIXES.items():
        assert fix.source.strip(), name
        assert fix.valid_name is not None or fix.cn is not None, name
        assert fix.valid_name != name, name
