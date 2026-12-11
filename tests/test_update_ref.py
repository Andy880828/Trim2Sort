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

import pandas as pd
import pytest

from src.utils.path_utils import get_project_root

_path = get_project_root() / "scripts" / "update_ref.py"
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


def test_cn_different_keeps_old_and_goes_to_review() -> None:
    result = merge(
        [old_row("A b", Scientific_name_cn="舊名")], lookup_of(dwca("1", "A b", cn="乙鯨"))
    )
    assert cell(result, "A b", "Scientific_name_cn") == "舊名"
    (item,) = result.review
    assert (item.name, item.old_cn, item.taicol_cn) == ("A b", "舊名", "乙鯨")
    assert item.kind == ur.DIFF_DIFFERENT
    assert result.stats["cn_review"] == 1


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


def test_classify_cn_difference() -> None:
    assert ur.classify_cn_difference("安邦狹簑鮋", "安邦狹蓑鮋") == ur.DIFF_VARIANT
    assert ur.classify_cn_difference("臺灣鯛", "台灣鯛") == ur.DIFF_VARIANT
    assert ur.classify_cn_difference("金線天竺鯛", "金帶天竺鯛") == ur.DIFF_ONE_CHAR
    assert ur.classify_cn_difference("金線天竺鯛", "帝汶似天竺鯛") == ur.DIFF_PARTIAL
    assert ur.classify_cn_difference("甲魚", "乙鯨") == ur.DIFF_DIFFERENT


# --- Valid_name ---


def synonym_lookup():
    return lookup_of(
        dwca("1", "New name", cn="新名", family="FamB"),
        dwca("2", "Old name", "homotypic synonym", accepted_id="1", accepted_name="New name"),
    )


def test_valid_name_filled_for_taicol_synonym() -> None:
    result = merge([old_row("Old name")], synonym_lookup())
    assert cell(result, "Old name", "Valid_name") == "New name"
    assert result.stats["valid_filled"] == 1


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


def test_valid_name_conflict_with_accepted_taicol_name_is_kept_and_reviewed() -> None:
    result = merge([old_row("A b", Valid_name="C d")], lookup_of(dwca("1", "A b")))
    assert cell(result, "A b", "Valid_name") == "C d"
    assert result.stats["valid_conflict"] == 1
    assert result.review[0].kind == ur.DIFF_VALID_NAME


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
    def __init__(self, body: dict, status: int = 200) -> None:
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
