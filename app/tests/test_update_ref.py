"""中文名對照表更新腳本 (scripts/update_ref.py) 的合併規則測試

只用很小的合成資料: 不連網、不讀真實名錄。每一條合併規則各有一個測試。
"""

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

SRC = {"taicol_source": "T", "family_source": "F"}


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


def merge(old: list[dict[str, str]], lookup, family_cn: dict[str, str] | None = None):
    return ur.merge_reference(old, lookup, family_cn or {}, **SRC)


def cell(result, name: str, column: str) -> str:
    (row,) = [r for r in result.rows if r["Scientific_name"] == name]
    return row[column]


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


# --- 物種中文名 ---


def test_cn_same_is_untouched() -> None:
    result = merge(
        [old_row("A b", Scientific_name_cn="甲魚")], lookup_of(dwca("1", "A b", cn="甲魚"))
    )
    assert cell(result, "A b", "Scientific_name_cn") == "甲魚"
    assert result.stats["cn_same"] == 1
    assert not result.review
    assert not [c for c in result.changes if c.column == "Scientific_name_cn"]


def test_cn_empty_old_adopts_taicol() -> None:
    result = merge([old_row("A b")], lookup_of(dwca("1", "A b", cn="甲魚")))
    assert cell(result, "A b", "Scientific_name_cn") == "甲魚"
    assert result.stats["cn_adopted_empty"] == 1


def test_cn_different_is_replaced_by_taicol_and_old_value_is_logged() -> None:
    result = merge(
        [old_row("A b", Scientific_name_cn="舊名")], lookup_of(dwca("1", "A b", cn="乙鯨"))
    )
    assert cell(result, "A b", "Scientific_name_cn") == "乙鯨"
    (change,) = [c for c in result.changes if c.column == "Scientific_name_cn"]
    assert (change.old, change.new, change.reason, change.source) == (
        "舊名",
        "乙鯨",
        ur.REASON_CN_TAICOL,
        "T",
    )
    assert result.stats["cn_replaced"] == 1
    assert not result.review


def test_cn_with_private_use_char_is_replaced_by_taicol() -> None:
    result = merge(
        [old_row("A b", Scientific_name_cn="黑")], lookup_of(dwca("1", "A b", cn="黑鯛"))
    )
    assert cell(result, "A b", "Scientific_name_cn") == "黑鯛"
    assert result.stats["cn_adopted_pua"] == 1
    assert not result.review
    assert any(c.reason == ur.REASON_CN_PUA for c in result.changes)


def test_cn_private_use_without_taicol_value_is_kept() -> None:
    result = merge([old_row("A b", Scientific_name_cn="黑")], lookup_of(dwca("1", "A b")))
    assert cell(result, "A b", "Scientific_name_cn") == "黑"
    assert result.stats["cn_taicol_missing"] == 1


def test_cn_taicol_empty_never_blanks_old_value() -> None:
    result = merge([old_row("A b", Scientific_name_cn="甲魚")], lookup_of(dwca("1", "A b")))
    assert cell(result, "A b", "Scientific_name_cn") == "甲魚"


# --- Valid_name ---


def synonym_lookup():
    return lookup_of(
        dwca("1", "New name", cn="新名", family="FamB"),
        dwca("2", "Old name", "homotypic synonym", accepted_id="1", accepted_name="New name"),
    )


def test_valid_name_filled_for_taicol_synonym() -> None:
    result = merge([old_row("Old name")], synonym_lookup())
    assert cell(result, "Old name", "Valid_name") == "New name"
    assert result.stats["valid_src_taicol"] == 1


def test_valid_name_differing_from_taicol_is_replaced_and_logged() -> None:
    result = merge([old_row("Old name", Valid_name="Other name")], synonym_lookup())
    assert cell(result, "Old name", "Valid_name") == "New name"
    (change,) = [c for c in result.changes if c.column == "Valid_name"]
    assert (change.old, change.new, change.reason) == (
        "Other name",
        "New name",
        ur.REASON_VALID_UPDATE,
    )


def test_valid_name_equal_to_scientific_name_is_left_empty() -> None:
    result = merge([old_row("A b", Valid_name="A b")], lookup_of(dwca("1", "A b")))
    assert cell(result, "A b", "Valid_name") == ""
    result = merge([old_row("Only old", Valid_name="Only old")], ur.Lookup())
    assert cell(result, "Only old", "Valid_name") == ""


def test_valid_name_old_value_is_kept_when_only_taicol_says_accepted() -> None:
    """TaiCOL 視為有效名不代表舊表的有效名是錯的 (名錄是區域性的): 沒有國際名錄的判定就不動"""
    result = merge([old_row("A b", Valid_name="C d")], lookup_of(dwca("1", "A b")))
    assert cell(result, "A b", "Valid_name") == "C d"
    assert result.stats["valid_src_kept"] == 1


# --- Family / Family_cn ---


def test_family_and_family_cn_adopt_taicol_and_log_changes() -> None:
    result = merge(
        [old_row("A b", Family="Old", Family_cn="舊科")],
        lookup_of(dwca("1", "A b", family="New")),
        {"New": "新科"},
    )
    assert (cell(result, "A b", "Family"), cell(result, "A b", "Family_cn")) == ("New", "新科")
    columns = {c.column for c in result.changes}
    assert {"Family", "Family_cn"} <= columns


def test_family_kept_when_not_found_in_taicol() -> None:
    result = merge([old_row("Only old", Family="Old", Family_cn="舊科")], ur.Lookup(), {"Old": "x"})
    assert (cell(result, "Only old", "Family"), cell(result, "Only old", "Family_cn")) == (
        "Old",
        "舊科",
    )
    assert result.stats["not_in_source"] == 1


def test_family_changed_without_family_cn_clears_stale_cn_but_unchanged_family_keeps_it() -> None:
    changed = merge(
        [old_row("A b", Family="Old", Family_cn="舊科")], lookup_of(dwca("1", "A b", family="New"))
    )
    assert (cell(changed, "A b", "Family"), cell(changed, "A b", "Family_cn")) == ("New", "")
    same = merge(
        [old_row("A b", Family="Fam", Family_cn="舊科")], lookup_of(dwca("1", "A b", family="Fam"))
    )
    assert cell(same, "A b", "Family_cn") == "舊科"


def test_family_whitespace_is_stripped() -> None:
    result = merge([old_row("Only old", Family="Chaetodontidae\t")], ur.Lookup())
    assert cell(result, "Only old", "Family") == "Chaetodontidae"


# --- Habitat / Distribution / 新增列 / 排序 ---


def test_habitat_and_distribution_keep_old_values_and_new_rows_leave_them_empty() -> None:
    result = merge(
        [old_row("A b", Habitat="marine", Distribution="Indo-Pacific")],
        lookup_of(dwca("1", "A b", cn="甲"), dwca("2", "C d", cn="乙")),
    )
    assert cell(result, "A b", "Habitat") == "marine"
    assert cell(result, "A b", "Distribution") == "Indo-Pacific"
    assert cell(result, "C d", "Habitat") == cell(result, "C d", "Distribution") == ""


def test_new_rows_for_accepted_and_synonym_use_valid_names_cn() -> None:
    result = merge([], synonym_lookup(), {"FamB": "乙科"})
    assert cell(result, "New name", "Valid_name") == ""
    assert cell(result, "Old name", "Valid_name") == "New name"
    assert cell(result, "Old name", "Scientific_name_cn") == "新名"
    assert cell(result, "Old name", "Family_cn") == "乙科"
    assert result.stats["added_accepted"] == result.stats["added_synonym"] == 1


def test_homonym_synonym_is_not_added_and_is_reported() -> None:
    lookup = lookup_of(
        dwca("1", "A b", cn="甲"),
        dwca("2", "C d", cn="乙"),
        dwca("3", "A b", "homotypic synonym", accepted_id="2", accepted_name="C d"),
    )
    result = merge([], lookup)
    assert cell(result, "A b", "Scientific_name_cn") == "甲"
    assert cell(result, "A b", "Valid_name") == ""
    assert result.stats["homonym_skipped"] == 1
    assert any(s[1] == "A b" and s[2] == ur.SKIP_HOMONYM for s in result.skipped)


def test_ambiguous_synonym_is_neither_added_nor_used_to_update_old_rows() -> None:
    lookup = lookup_of(
        dwca("1", "X y", cn="甲"),
        dwca("2", "Z w", cn="乙"),
        dwca("3", "Old name", "homotypic synonym", accepted_id="1", accepted_name="X y"),
        dwca("4", "Old name", "homotypic synonym", accepted_id="2", accepted_name="Z w"),
    )
    result = merge([old_row("Old name", Valid_name="Keep")], lookup)
    assert cell(result, "Old name", "Valid_name") == "Keep"
    assert result.stats["ambiguous_old"] == 1
    assert result.stats["ambiguous_skipped"] == 1


def test_old_rows_missing_from_source_are_kept_as_is_and_counted() -> None:
    row = old_row("Only old", Family="F", Scientific_name_cn="舊", Habitat="marine")
    result = merge([row], lookup_of(dwca("1", "A b")))
    assert cell(result, "Only old", "Scientific_name_cn") == "舊"
    assert result.stats["not_in_source"] == 1
    assert result.stats["kept_rows"] == 1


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


def test_genus_table_keeps_unique_family_drops_conflicts_and_non_fish() -> None:
    parent, rank, names = genus_fixture()
    rows, skipped, stats = ur.build_genus_rows(parent, rank, names, {10}, {"Fam1": "一科"})
    assert rows == [{"Genus": "Bus", "Family": "Fam1", "Family_cn": "一科"}]
    reasons = {(s[1], s[2]) for s in skipped}
    assert ("Aus", ur.SKIP_GENUS_CONFLICT) in reasons  # 一個屬名對到兩個科
    assert ("Dus", ur.SKIP_GENUS_NO_FAMILY) in reasons  # 魚類但沒有科階層
    assert all(s[1] != "Cus" for s in skipped)  # 非魚類直接忽略
    assert stats["genus_conflict"] == 1 and stats["genus_rows"] == 1


def test_genus_family_cn_blank_when_unknown() -> None:
    parent, rank, names = genus_fixture()
    rows, _, stats = ur.build_genus_rows(parent, rank, names, {10}, {})
    assert rows[0]["Family_cn"] == "" and stats["genus_with_family_cn"] == 0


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


# =============================================================================
# 國際名錄的有效名 / NCBI 異名補列 / 請求保護
# =============================================================================

NONE = ur.Verdict(ur.VERDICT_NONE)


def verdict(status: str, valid: str = "", source: str = "WoRMS", date: str = "2026-12-12"):
    return ur.Verdict(status, valid, source, date)


def merge_with(old, lookup, verdicts: dict, family_cn=None, **kwargs):
    """verdicts 沒列到的名稱視為「查無」"""
    return ur.merge_reference(
        old,
        lookup,
        family_cn or {},
        verdicts_for=lambda names: {n: verdicts.get(n, NONE) for n in names},
        **SRC,
        **kwargs,
    )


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


def gbif_rec(name: str, status: str = "ACCEPTED", species: str = "", **fields: str) -> dict:
    record = {
        "matchType": "EXACT",
        "status": status,
        "rank": "SPECIES",
        "canonicalName": name,
        "phylum": "Chordata",
        "species": species or name,
    }
    record.update(fields)
    return record


# --- Valid_name: 合併規則 ---


def test_valid_name_accepted_by_international_checklist_is_left_empty_with_source_and_date() -> (
    None
):
    result = merge_with(
        [old_row("A b", Valid_name="C d")],
        lookup_of(dwca("1", "A b")),
        {"A b": verdict(ur.VERDICT_ACCEPTED)},
    )
    assert cell(result, "A b", "Valid_name") == ""
    (change,) = [c for c in result.changes if c.column == "Valid_name"]
    assert (change.old, change.new, change.reason) == ("C d", "", ur.REASON_VALID_INTL_ACCEPTED)
    assert "WoRMS" in change.source and "2026-12-12" in change.source
    assert result.stats["valid_src_worms"] == 1
    assert not result.review


def test_valid_name_synonym_in_international_checklist_is_filled_and_gbif_is_labelled() -> None:
    result = merge_with(
        [old_row("A b"), old_row("E f", Valid_name="Wrong x")],
        lookup_of(),
        {
            "A b": verdict(ur.VERDICT_SYNONYM, "C d"),
            "E f": verdict(ur.VERDICT_SYNONYM, "G h", "GBIF", "2026-12-11"),
        },
    )
    assert cell(result, "A b", "Valid_name") == "C d"
    assert cell(result, "E f", "Valid_name") == "G h"
    sources = {c.name: c.source for c in result.changes if c.column == "Valid_name"}
    assert "WoRMS" in sources["A b"] and "GBIF" in sources["E f"] and "2026-12-11" in sources["E f"]
    assert result.stats["valid_src_worms"] == result.stats["valid_src_gbif"] == 1


def test_international_checklist_overrides_taicol_when_they_disagree() -> None:
    result = merge_with(
        [old_row("Old name")], synonym_lookup(), {"Old name": verdict(ur.VERDICT_ACCEPTED)}
    )
    assert cell(result, "Old name", "Valid_name") == ""


def test_not_found_internationally_falls_back_to_taicol_and_is_reviewed() -> None:
    result = merge_with([old_row("Old name")], synonym_lookup(), {})
    assert cell(result, "Old name", "Valid_name") == "New name"
    assert result.stats["valid_src_taicol"] == 1
    (item,) = [r for r in result.review if r.name == "Old name"]
    assert item.kind == ur.DIFF_INTL_MISSING


def test_not_found_anywhere_keeps_old_valid_name_and_is_reviewed_with_reason() -> None:
    """查不到不等於被接受: 不可以因為查不到就清空舊值"""
    unknown = ur.Verdict(ur.VERDICT_NONE, note="WoRMS: x; GBIF: y")
    result = merge_with(
        [old_row("Only old", Valid_name="Other name")], ur.Lookup(), {"Only old": unknown}
    )
    assert cell(result, "Only old", "Valid_name") == "Other name"
    (item,) = result.review
    assert item.kind == ur.DIFF_INTL_MISSING
    assert "WoRMS: x; GBIF: y" in item.note and "Valid_name=Other name" in item.note
    assert result.stats["valid_src_kept"] == 1


def test_valid_name_equal_to_name_is_still_blanked_without_international_verdict() -> None:
    result = merge_with([old_row("Only old", Valid_name="Only old")], ur.Lookup(), {})
    assert cell(result, "Only old", "Valid_name") == ""


def test_without_verdict_source_nothing_is_reviewed() -> None:
    result = merge([old_row("Only old", Valid_name="X y")], ur.Lookup())
    assert cell(result, "Only old", "Valid_name") == "X y" and not result.review


def test_international_valid_name_never_lends_its_chinese_name_or_family() -> None:
    """先前把誤用名當異名, 把隆頭魚套上鸚哥魚的名字: 有效名只顯示, 不借用中文名與科"""
    lookup = lookup_of(
        dwca("1", "Chlorurus sordidus", cn="藍頭綠鸚哥魚", family="Scaridae"),
        dwca("2", "Thalassoma purpureum", cn="紫錦魚", family="Labridae"),
    )
    old = [
        old_row("Mislabelled x", Family="Labridae", Family_cn="隆頭魚科", Scientific_name_cn="紫")
    ]
    result = merge_with(
        old, lookup, {"Mislabelled x": verdict(ur.VERDICT_SYNONYM, "Chlorurus sordidus")}
    )
    row = {r["Scientific_name"]: r for r in result.rows}["Mislabelled x"]
    assert row["Valid_name"] == "Chlorurus sordidus"
    assert (row["Scientific_name_cn"], row["Family"], row["Family_cn"]) == (
        "紫",
        "Labridae",
        "隆頭魚科",
    )


def test_old_valid_names_where_taicol_says_accepted_are_counted_by_outcome() -> None:
    lookup = lookup_of(*(dwca(str(i), f"A{i} b") for i in range(5)))
    old = [old_row(f"A{i} b", Valid_name=f"Old{i} x") for i in range(5)]
    verdicts = {
        "A0 b": verdict(ur.VERDICT_ACCEPTED),
        "A1 b": verdict(ur.VERDICT_SYNONYM, "Old1 x"),
        "A2 b": verdict(ur.VERDICT_SYNONYM, "Else y", "GBIF"),
        "A3 b": verdict(ur.VERDICT_ACCEPTED, "", "GBIF"),
    }
    stats = merge_with(old, lookup, verdicts).stats
    assert stats["old_valid_acc_total"] == 5
    assert stats["old_valid_acc_worms_cleared"] == 1
    assert stats["old_valid_acc_worms_confirmed"] == 1
    assert stats["old_valid_acc_gbif_replaced"] == 1
    assert stats["old_valid_acc_gbif_cleared"] == 1
    assert stats["old_valid_acc_kept"] == 1


def test_new_rows_get_their_valid_name_from_the_international_checklist() -> None:
    result = merge_with(
        [], lookup_of(dwca("1", "A b", cn="甲")), {"A b": verdict(ur.VERDICT_SYNONYM, "C d")}
    )
    assert cell(result, "A b", "Valid_name") == "C d"


# --- Valid_name: 判讀 WoRMS / GBIF 的回應 ---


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


def test_gbif_accepted_and_species_synonym_are_decided() -> None:
    assert ur.interpret_gbif("A b", gbif_rec("A b")) == (ur.VERDICT_ACCEPTED, "", "")
    synonym = gbif_rec("A b", "HETEROTYPIC_SYNONYM", "Cc dd")
    assert ur.interpret_gbif("A b", synonym) == (ur.VERDICT_SYNONYM, "Cc dd", "")


def test_gbif_requires_exact_match_and_fish() -> None:
    assert ur.interpret_gbif("A b", {"matchType": "NONE"})[0] == ur.VERDICT_NONE
    assert ur.interpret_gbif("A b", gbif_rec("A b", matchType="FUZZY"))[0] == ur.VERDICT_NONE
    assert ur.interpret_gbif("A b", gbif_rec("A c"))[0] == ur.VERDICT_NONE
    assert ur.interpret_gbif("A b", gbif_rec("A b", phylum="Mollusca"))[0] == ur.VERDICT_NONE
    assert ur.interpret_gbif("A b", gbif_rec("A b", **{"class": "Aves"}))[0] == ur.VERDICT_NONE
    # GBIF 對輻鰭魚常常沒有 class 欄: 沒有 class 不等於非魚類
    assert ur.interpret_gbif("A b", gbif_rec("A b"))[0] == ur.VERDICT_ACCEPTED
    assert ur.interpret_gbif("A b", gbif_rec("A b", **{"class": "Teleostei"}))[0] == (
        ur.VERDICT_ACCEPTED
    )


def test_gbif_non_simple_status_and_subspecies_synonym_are_not_used() -> None:
    for status in ("DOUBTFUL", "MISAPPLIED", "PROPARTE_SYNONYM"):
        kind, _, note = ur.interpret_gbif("A b", gbif_rec("A b", status, "Cc dd"))
        assert kind == ur.VERDICT_NONE and status in note
    subspecies = gbif_rec("A b", "SYNONYM", "Cc dd", rank="SUBSPECIES")
    assert ur.interpret_gbif("A b", subspecies)[0] == ur.VERDICT_NONE
    assert ur.interpret_gbif("A b", gbif_rec("A b", "SYNONYM", ""))[0] == ur.VERDICT_NONE


# --- 查詢: 快取、批次、429、上限 ---


class Net:
    """假的 WoRMS / GBIF: 記錄每個請求, 依 worms / gbif 兩個字典回應"""

    def __init__(self, monkeypatch: pytest.MonkeyPatch, worms: dict, gbif: dict) -> None:
        self.urls: list[str] = []
        self.worms, self.gbif = worms, gbif
        monkeypatch.setattr(ur.urllib.request, "urlopen", self._urlopen)

    def _urlopen(self, request, timeout=0):
        url = request.full_url
        self.urls.append(url)
        parts = urllib.parse.urlsplit(url)
        query = urllib.parse.parse_qs(parts.query)
        if parts.hostname == ur.WORMS_HOST:
            assert query["marine_only"] == ["false"]
            return FakeResponse([self.worms.get(n, []) for n in query["scientificnames[]"]])
        assert parts.hostname == ur.GBIF_HOST and query["strict"] == ["true"]
        return FakeResponse(self.gbif.get(query["name"][0], {"matchType": "NONE"}))

    def count(self, host: str) -> int:
        return sum(1 for u in self.urls if urllib.parse.urlsplit(u).hostname == host)


def international(tmp_path: Path, names: list[str], *, offline: bool = False, now=None):
    log = ur.RequestLog(tmp_path / "requests.log")
    out = ur.lookup_international(
        names, tmp_path / "cache", log, offline, sleep=lambda _s: None, now=now
    )
    return out, log


def test_worms_decides_first_and_gbif_is_asked_only_for_the_rest(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    net = Net(
        monkeypatch,
        worms={
            "Aa bb": [worms_rec("Aa bb")],
            "Cc dd": [worms_rec("Cc dd", "unaccepted", "Ee ff")],
            "Gg hh": [worms_rec("Gg hh", "nomen dubium")],
        },
        gbif={"Gg hh": gbif_rec("Gg hh"), "Ii jj": gbif_rec("Ii jj", "SYNONYM", "Kk ll")},
    )
    out, log = international(tmp_path, ["Aa bb", "Cc dd", "Gg hh", "Ii jj", "Zz zz"])
    assert out["Aa bb"].status == ur.VERDICT_ACCEPTED and out["Aa bb"].source == "WoRMS"
    assert (out["Cc dd"].status, out["Cc dd"].valid_name) == (ur.VERDICT_SYNONYM, "Ee ff")
    assert (out["Gg hh"].status, out["Gg hh"].source) == (ur.VERDICT_ACCEPTED, "GBIF")
    assert (out["Ii jj"].valid_name, out["Ii jj"].source) == ("Kk ll", "GBIF")
    assert out["Zz zz"].status == ur.VERDICT_NONE
    assert "WoRMS" in out["Zz zz"].note and "GBIF" in out["Zz zz"].note
    assert net.count(ur.WORMS_HOST) == 1  # 5 個名稱一批
    assert net.count(ur.GBIF_HOST) == 3  # 只問 WoRMS 沒有判定的 3 個
    assert log.this_run[ur.WORMS_HOST] == 1 and log.this_run[ur.GBIF_HOST] == 3


def test_worms_requests_are_batched_by_fifty_and_user_agent_is_generic(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    net = Net(monkeypatch, {}, {})
    names = [f"Genus s{chr(97 + i % 26)}{chr(97 + i // 26)}" for i in range(120)]
    international(tmp_path, names)
    assert net.count(ur.WORMS_HOST) == 3  # 50 + 50 + 20
    assert net.count(ur.GBIF_HOST) == 120  # 全部查無, 逐一問 GBIF
    assert "Mozilla" in ur.USER_AGENT and "Trim2Sort" not in ur.USER_AGENT
    assert not any("Andy" in u or "@" in u for u in net.urls)


def test_not_found_results_are_cached_and_a_rerun_sends_nothing(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    net = Net(monkeypatch, {"Aa bb": [worms_rec("Aa bb")]}, {})
    first, _ = international(tmp_path, ["Aa bb", "Zz zz"])
    sent = len(net.urls)
    second, log = international(tmp_path, ["Aa bb", "Zz zz"])
    assert len(net.urls) == sent and not log.this_run  # 「查無」也有快取
    assert second == first
    offline, _ = international(tmp_path, ["Aa bb", "Zz zz"], offline=True)
    assert offline == first


def test_international_offline_with_missing_cache_fails_instead_of_degrading(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    net = Net(monkeypatch, {}, {})
    with pytest.raises(ur.UpdateError):
        international(tmp_path, ["Aa bb"], offline=True)
    assert not net.urls


def test_stale_international_cache_is_refetched_online_only(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    net = Net(monkeypatch, {"Aa bb": [worms_rec("Aa bb")]}, {})
    international(tmp_path, ["Aa bb"])
    later = datetime.now(UTC) + timedelta(days=ur.CACHE_MAX_AGE_DAYS + 1)
    sent = len(net.urls)
    international(tmp_path, ["Aa bb"], offline=True, now=later)
    assert len(net.urls) == sent  # 離線不受期限影響
    international(tmp_path, ["Aa bb"], now=later)
    assert len(net.urls) == sent + 1


def test_names_that_do_not_look_like_scientific_names_are_not_sent(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    net = Net(monkeypatch, {}, {})
    out, _ = international(tmp_path, ["Abudefduf sp.", "C:\\Users\\x y", "a@b.c"])
    assert not net.urls
    assert all(v.status == ur.VERDICT_NONE and v.note for v in out.values())


def test_blocked_response_from_worms_or_gbif_stops_without_retry_or_cache(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    calls: list[str] = []

    def blocked(request, timeout=0):
        calls.append(request.full_url)
        raise urllib.error.HTTPError(request.full_url, 429, "Too Many", Message(), io.BytesIO(b""))

    monkeypatch.setattr(ur.urllib.request, "urlopen", blocked)
    with pytest.raises(ur.BlockedError):
        international(tmp_path, ["Aa bb", "Cc dd"])
    assert len(calls) == 1
    assert not (tmp_path / "cache" / "worms.jsonl").exists()


def test_gbif_blocked_keeps_what_worms_already_returned(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def urlopen(request, timeout=0):
        if ur.GBIF_HOST in request.full_url:
            raise urllib.error.HTTPError(request.full_url, 403, "No", Message(), io.BytesIO(b""))
        return FakeResponse([[]])

    monkeypatch.setattr(ur.urllib.request, "urlopen", urlopen)
    with pytest.raises(ur.BlockedError):
        international(tmp_path, ["Aa bb"])
    assert "Aa bb" in (tmp_path / "cache" / "worms.jsonl").read_text(encoding="utf-8")


def test_request_caps_are_per_host_and_per_run(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    net = Net(monkeypatch, {}, {})
    monkeypatch.setattr(
        ur, "WORMS_SPEC", ur.SourceSpec(**{**ur.WORMS_SPEC.__dict__, "max_requests": 2})
    )
    names = [f"Genus s{chr(97 + i % 26)}{chr(97 + i // 26)}" for i in range(120)]
    with pytest.raises(ur.UpdateError):
        international(tmp_path, names)
    assert net.count(ur.WORMS_HOST) == 2 and net.count(ur.GBIF_HOST) == 0
    # 先前執行的紀錄不算進這次的上限; 已查的兩批有快取, 重跑只補第三批
    (tmp_path / "requests.log").write_text(f"{ur.WORMS_HOST}\t200\tt\tu\n" * 50, encoding="utf-8")
    monkeypatch.setattr(
        ur, "WORMS_SPEC", ur.SourceSpec(**{**ur.WORMS_SPEC.__dict__, "max_requests": 1})
    )
    international(tmp_path, names)
    assert net.count(ur.WORMS_HOST) == 3


def test_gbif_cap_stops_the_run_with_a_clear_error(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    net = Net(monkeypatch, {}, {})
    monkeypatch.setattr(
        ur, "GBIF_SPEC", ur.SourceSpec(**{**ur.GBIF_SPEC.__dict__, "max_requests": 3})
    )
    with pytest.raises(ur.UpdateError, match=ur.GBIF_HOST):
        international(tmp_path, [f"Genus s{chr(97 + i)}" for i in range(10)])
    assert net.count(ur.GBIF_HOST) == 3


def test_worms_no_content_response_means_nothing_found(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    class NoContent(FakeResponse):
        def __init__(self) -> None:
            super().__init__({}, 204)

    def urlopen(request, timeout=0):
        return (
            NoContent()
            if ur.WORMS_HOST in request.full_url
            else FakeResponse({"matchType": "NONE"})
        )

    monkeypatch.setattr(ur.urllib.request, "urlopen", urlopen)
    out, _ = international(tmp_path, ["Aa bb"])
    assert out["Aa bb"].status == ur.VERDICT_NONE


def test_malformed_worms_response_is_an_error_and_not_cached(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def one_group(_request, timeout=0):
        del timeout
        return FakeResponse([[]])

    monkeypatch.setattr(ur.urllib.request, "urlopen", one_group)
    with pytest.raises(ur.UpdateError):
        international(tmp_path, ["Aa bb", "Cc dd"])  # 兩個名稱只回一組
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
    return ur.merge_reference(
        ref_rows(), ref_lookup(), {}, ncbi_nodes=nodes, ncbi_source="N", **SRC
    )


def test_ncbi_synonym_is_added_when_matched_rows_are_the_same_species() -> None:
    result = merge_ncbi(node(1, sci("Aus bus"), syn("Aus cus"), syn("Aus new")))
    assert added_names(result) == {"Aus new"}
    row = {r["Scientific_name"]: r for r in result.rows}["Aus new"]
    assert (row["Scientific_name_cn"], row["Family"], row["Family_cn"]) == ("甲魚", "Fam", "甲科")
    assert row["Habitat"] == row["Distribution"] == "" and row["Valid_name"] == ""
    (change,) = [c for c in result.changes if c.name == "Aus new"]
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
        result = ur.merge_reference(
            old, lookup, {}, ncbi_nodes=[node(1, sci(matched), syn("Aus new"))], **SRC
        )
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
    result = ur.merge_reference(
        ref_rows(), lookup, {}, ncbi_nodes=[node(1, sci("Aus bus"), syn("Aus new"))], **SRC
    )
    assert added_names(result) == set() and result.stats["added_accepted"] == 1


def test_ncbi_synonym_row_is_checked_internationally_like_any_other_row() -> None:
    result = ur.merge_reference(
        ref_rows(),
        ref_lookup(),
        {},
        ncbi_nodes=[node(1, sci("Aus bus"), syn("Aus new"))],
        verdicts_for=lambda names: {
            n: verdict(ur.VERDICT_SYNONYM, "Aus bus") if n == "Aus new" else NONE for n in names
        },
        **SRC,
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


# --- about 工作表 ---


def test_about_notes_state_each_columns_source_and_that_habitat_is_not_updated() -> None:
    archive = ur.TaicolArchive([], "1.2", "2026-01-01")
    notes = dict(
        ur._source_notes(
            archive,
            "2026-12-01",
            "TaiCOL API",
            {"a": verdict(ur.VERDICT_ACCEPTED), "b": verdict(ur.VERDICT_NONE)},
        )
    )
    assert {
        "source_Scientific_name_cn",
        "source_Family",
        "source_Valid_name",
        "source_Habitat_Distribution",
    } <= set(notes)
    assert "v1.2" in notes["source_Scientific_name_cn"]
    assert "WoRMS" in notes["source_Valid_name"] and "2026-12-12" in notes["source_Valid_name"]
    assert "2024" in notes["source_Habitat_Distribution"]


def test_merge_with_international_verdicts_is_deterministic() -> None:
    lookup = synonym_lookup()
    old = [old_row("Old name", Valid_name="Zed y"), old_row("Only old", Valid_name="Q r")]
    verdicts = {"Old name": verdict(ur.VERDICT_SYNONYM, "New name")}
    first, second = merge_with(old, lookup, verdicts), merge_with(old, lookup, verdicts)
    assert first.rows == second.rows and first.changes == second.changes
    assert first.review == second.review


def test_ncbi_synonym_is_not_added_when_the_matched_row_is_only_in_the_old_table() -> None:
    """舊表獨有的列科可能是錯的 (例: 把比目魚放進舌鰨科): 不能拿來複製"""
    old = [old_row("Aus bus", Scientific_name_cn="甲魚", Family="Wrong")]
    result = ur.merge_reference(
        old, ur.Lookup(), {}, ncbi_nodes=[node(1, sci("Aus bus"), syn("Aus new"))], **SRC
    )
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
    result = ur.merge_reference(
        old,
        lookup,
        {},
        ncbi_nodes=[node(1, sci("Aus bus"), syn("Aus old"), syn("Aus new"))],
        **SRC,
    )
    assert added_names(result) == set()
    assert [s[2] for s in result.skipped] == [ur.SKIP_NCBI_NOT_IN_TAICOL]


# --- 科與 NCBI 不同 (只列出) ---


def family_review(result) -> dict[str, ur.ReviewItem]:
    return {r.name: r for r in result.review if r.kind == ur.DIFF_FAMILY_NCBI}


def test_family_differing_from_ncbi_is_listed_with_both_families_and_not_changed() -> None:
    old = [
        old_row("Aus bus", Family="Fam", Scientific_name_cn="甲"),
        old_row("Aus same", Family="FamN"),
        old_row("Aus two", Family="Fam"),
        old_row("Old only", Family="Wrong"),
        old_row("Nogenus x", Family="Fam"),
    ]
    lookup = lookup_of(
        dwca("1", "Aus bus", cn="甲", family="Fam"), dwca("2", "Aus two", cn="乙", family="Fam")
    )
    result = ur.merge_reference(old, lookup, {}, genus_family={"Aus": "FamN", "Old": "FamO"}, **SRC)
    items = family_review(result)
    assert set(items) == {"Aus bus", "Aus two", "Old only"}  # 同科的與 NCBI 查無該屬的不列
    assert items["Aus bus"].note == "Family=Fam; NCBI=FamN"
    assert items["Old only"].note == "Family=Wrong; NCBI=FamO"
    assert cell(result, "Aus bus", "Family") == "Fam"  # 不自動改
    assert cell(result, "Old only", "Family") == "Wrong"
    stats = result.stats
    assert stats["family_ncbi_diff"] == 3
    assert (stats["family_ncbi_diff_taicol"], stats["family_ncbi_diff_source_missing"]) == (2, 1)


def test_family_vs_ncbi_is_not_checked_without_a_genus_table() -> None:
    result = merge([old_row("Aus bus", Family="Fam")], ur.Lookup())
    assert not family_review(result) and result.stats["family_ncbi_diff"] == 0


def test_family_ncbi_difference_counts_appear_in_the_summary() -> None:
    keys = {key for key, _ in ur.SUMMARY_LINES}
    assert {
        "family_ncbi_diff",
        "family_ncbi_diff_taicol",
        "family_ncbi_diff_source_missing",
    } <= keys


def test_ncbi_synonym_is_not_added_when_the_ncbi_family_differs_from_the_matched_rows() -> None:
    """同名異物: NCBI 把 Pleuronectes bilineatus 當成鰈科 Lepidopsetta bilineata 的異名,
    TaiCOL 的同一個字串卻是舌鰨科 Paraplagusia bilineata 的原始組合, 兩者是不同的魚"""
    old = [
        old_row("Pleuronectes bilineatus", Scientific_name_cn="雙線鬚鰨", Family="Cynoglossidae")
    ]
    lookup = lookup_of(dwca("1", "Pleuronectes bilineatus", cn="雙線鬚鰨", family="Cynoglossidae"))
    for ncbi_family in ("Pleuronectidae", ""):  # 科不同; 節點找不到科
        result = ur.merge_reference(
            old,
            lookup,
            {},
            ncbi_nodes=[
                node(
                    1,
                    sci("Lepidopsetta bilineata"),
                    syn("Pleuronectes bilineatus"),
                    family=ncbi_family,
                )
            ],
            **SRC,
        )
        assert "Lepidopsetta bilineata" not in {r["Scientific_name"] for r in result.rows}
        (item,) = result.skipped
        assert (item[1], item[2]) == ("Lepidopsetta bilineata", ur.SKIP_NCBI_FAMILY)
        assert item[2] == ur.DIFF_FAMILY_NCBI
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
