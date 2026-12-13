"""Primer 組合 (src/primers.py) 的測試: 自訂檔的讀寫與壞檔處理、名稱規則、方向轉換

送給 cutadapt 的整條指令 (重構前後逐字相同) 在 tests/test_pipeline.py。
自訂檔一律在暫存資料夾 (conftest 的 custom_primers_file)。
"""

import json
from pathlib import Path

import pytest

from src import primers
from src.primers import (
    BUILTIN_SETS,
    MIFISH_U,
    NAME_MAX,
    PrimerSet,
    check_name,
    load_custom_primers,
    ngs_adapters,
    sanger_adapter_args,
    save_custom_primers,
)
from src.utils.path_utils import get_custom_primers_path, get_ref_dir


def _write(path: Path, data: object) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(data if isinstance(data, str) else json.dumps(data), encoding="utf-8")


def test_custom_file_lives_in_ref_and_tests_never_touch_it(custom_primers_file: Path) -> None:
    assert get_custom_primers_path() == get_ref_dir() / "custom_primers.json"
    assert primers.CUSTOM_FILE == custom_primers_file != get_custom_primers_path()


def test_missing_file_means_no_custom_sets() -> None:
    loaded = load_custom_primers()
    assert loaded.sets == () and loaded.problems == () and not loaded.needs_backup


def test_save_then_load_round_trip_is_atomic(custom_primers_file: Path) -> None:
    sets = [PrimerSet("A", "ACGT", "TTRY"), PrimerSet("B", "GGGG", "CCCC")]
    assert save_custom_primers([*BUILTIN_SETS, *sets], backup_first=False) is None
    data = json.loads(custom_primers_file.read_text(encoding="utf-8"))
    assert data == {
        "version": 1,
        "primer_sets": [
            {"name": "A", "forward": "ACGT", "reverse": "TTRY"},
            {"name": "B", "forward": "GGGG", "reverse": "CCCC"},
        ],
    }  # 內建組合不寫進檔案
    assert not custom_primers_file.with_name("custom_primers.json.tmp").exists()
    assert load_custom_primers().sets == tuple(sets)


def test_entries_are_normalized_when_read(custom_primers_file: Path) -> None:
    _write(
        custom_primers_file,
        {"version": 1, "primer_sets": [{"name": " A ", "forward": "ac gt", "reverse": "ttga\n"}]},
    )
    assert load_custom_primers().sets == (PrimerSet("A", "ACGT", "TTGA"),)


@pytest.mark.parametrize(
    ("data", "expected"),
    [
        ("{oops", "整個檔案無法使用：不是有效的 JSON"),
        ([1, 2], "整個檔案無法使用：內容不是 JSON 物件"),
        ({"primer_sets": []}, "整個檔案無法使用：缺少格式版本（version）"),
        ({"version": 2, "primer_sets": []}, "格式版本是 2，這個程式只認得 1"),
        ({"version": 1}, "缺少 primer_sets 清單"),
    ],
    ids=["not-json", "not-object", "no-version", "future-version", "no-list"],
)
def test_unusable_file_loads_nothing_and_says_why(
    custom_primers_file: Path, data: object, expected: str
) -> None:
    _write(custom_primers_file, data)
    before = custom_primers_file.read_bytes()
    loaded = load_custom_primers()
    assert loaded.sets == () and loaded.needs_backup
    assert len(loaded.problems) == 1 and expected in loaded.problems[0]
    assert custom_primers_file.read_bytes() == before  # 讀檔不改寫


def test_bad_entries_are_reported_one_by_one_and_good_ones_load(custom_primers_file: Path) -> None:
    entries = [
        {"name": "Good", "forward": "ACGT", "reverse": "TTGA"},
        {"name": "Bad base", "forward": "ACGT", "reverse": "ACXT"},
        {"name": "mifish-u", "forward": "ACGT", "reverse": "TTGA"},
        {"name": "good", "forward": "ACGT", "reverse": "TTGA"},
        {"name": "No reverse", "forward": "ACGT"},
        {"name": "", "forward": "ACGT", "reverse": "TTGA"},
        {"name": "X" * (NAME_MAX + 1), "forward": "ACGT", "reverse": "TTGA"},
        "not an object",
        {"name": "Empty", "forward": "  ", "reverse": "TTGA"},
    ]
    _write(custom_primers_file, {"version": 1, "primer_sets": entries})
    loaded = load_custom_primers()
    assert [s.name for s in loaded.sets] == ["Good"]
    assert loaded.problems == (
        "「Bad base」：反向 Primer 含有非 IUPAC 鹼基代碼：X",
        "「mifish-u」：與內建組合同名",
        "「good」：名稱與前面的組合重複",
        "「No reverse」：缺少欄位或不是文字：reverse",
        "第 6 筆：名稱不可空白",
        "「" + "X" * (NAME_MAX + 1) + "」：名稱最多 40 個字",
        "第 8 筆：不是 JSON 物件",
        "「Empty」：正向 Primer 不可空白",
    )


def test_backup_only_when_asked_and_before_rewriting(custom_primers_file: Path) -> None:
    _write(custom_primers_file, "{broken")
    backup = save_custom_primers([PrimerSet("A", "ACGT", "TTGA")], backup_first=True)
    assert backup == custom_primers_file.with_name("custom_primers.json.bak")
    assert backup == primers.backup_path()  # 對話框寫檔前說的備份檔名與實際相同 (同一個決定點)
    assert backup.read_text(encoding="utf-8") == "{broken"
    assert load_custom_primers().sets == (PrimerSet("A", "ACGT", "TTGA"),)


@pytest.mark.parametrize(
    ("name", "error"),
    [("", "不可空白"), ("   ", "不可空白"), ("a\nb", "控制字元"), ("x" * 41, "最多 40 個字")],
)
def test_name_rules(name: str, error: str) -> None:
    with pytest.raises(ValueError, match=error):
        check_name(name)


def test_name_rules_accept_and_strip() -> None:
    assert check_name("  我的 Primer ") == "我的 Primer"
    assert check_name("x" * 40) == "x" * 40


def test_primer_set_refuses_unnormalized_or_invalid_sequences() -> None:
    """程式裡不可能出現序列無效的 PrimerSet: 一律先經 normalize_sequence"""
    for forward in ("acgt", "AC GT", "", "ACXT"):
        with pytest.raises(ValueError):
            PrimerSet("A", forward, "TTGA")


def test_ngs_adapters_take_the_reverse_complement_in_one_place() -> None:
    """兩條都是 5'→3': R1 = 正向…反向的反向互補, R2 = 反向…正向的反向互補 (含簡併鹼基)"""
    assert ngs_adapters(PrimerSet("", "ACGR", "TTGY")) == ("ACGR...RCAA", "TTGY...YCGT")
    r1, r2 = ngs_adapters(MIFISH_U)
    assert r1 == "GTCGGTAAAACTCGTGCCAGC...CAAACTGGGATTAGATACCCCACTATG"
    assert r2 == "CATAGTGGGGTATCTAATCCCAGTTTG...GCTGGCACGAGTTTTACCGAC"


def test_sanger_args_list_each_primer_once() -> None:
    assert sanger_adapter_args(PrimerSet("", "ACGT", "ACGT")) == ["-g", "ACGT", "-a", "ACGT"]
    assert sanger_adapter_args(PrimerSet("", "AACC", "GGTT")) == [
        "-g", "AACC", "-a", "GGTT", "-g", "GGTT", "-a", "AACC",
    ]  # fmt: skip
