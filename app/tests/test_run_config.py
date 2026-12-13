"""run.json 的測試: 寫出內容、讀檔驗證 (壞檔整份不載入)、與 versions.txt 同一份參數

載入到介面的行為 (欄位套用、對不上的逐項說明) 在 test_ui_pages.py。
"""

import json
from pathlib import Path
import re
from typing import Any

import pytest
from test_ngs_flow import _request, _tool_statuses

from src import ngs
from src.primers import COI_F1R1, MIFISH_U, PrimerSet
from src.run_config import (
    FORMAT_VERSION,
    RecordedSample,
    RunFileError,
    RunSettings,
    compare_samples,
    read_run_file,
    run_file_path,
    to_json,
    write_run_file,
)


@pytest.fixture
def tools_ok(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(ngs, "check_tools", _tool_statuses(True))


def _settings(tmp_path: Path, **changes: Any) -> RunSettings:
    values: dict[str, Any] = {
        "database_dir": str(tmp_path / "db"),
        "database_selector": "(Combined) Mix_12S",
        "samples_dir": str(tmp_path / "samples"),
        "outputs_dir": str(tmp_path),
        "primer_set": MIFISH_U,
        "quality_threshold": 20,
        "length_threshold": 150,
        "tools": {},
        "ref_path": None,
        "samples": (RecordedSample("S1", "S1_R1.fastq", "S1_R2.fastq"),),
    }
    values.update(changes)
    return RunSettings(**values)


def test_round_trip_keeps_every_field(tmp_path: Path) -> None:
    settings = _settings(
        tmp_path,
        primer_set=PrimerSet("", "ACGT", "TTGA"),  # 未儲存的自訂組合: 名稱記成 null
        tools={"blastn": "C:/x/blastn.exe"},
        ref_path="C:/ref/ref_20261212.xlsx",
        quality_threshold=25,
    )
    path = write_run_file(settings)
    assert path == run_file_path(tmp_path)
    data = json.loads(path.read_text(encoding="utf-8"))
    assert data["format_version"] == FORMAT_VERSION and data["analysis"] == "ngs"
    assert data["parameters"]["primer_set"]["name"] is None
    assert data["written_at"][-6:] in {"+00:00"} or data["written_at"][-6] in "+-"  # 含時區
    loaded = read_run_file(path)
    assert loaded.settings == settings


def test_json_has_only_the_documented_keys_and_no_auto_detected_tools(tmp_path: Path) -> None:
    data: dict[str, Any] = to_json(_settings(tmp_path))
    assert data["parameters"]["tools"] == {}
    assert data["parameters"]["reference_table"] is None
    assert set(data) == {
        "format_version",
        "app_version",
        "app_commit",
        "written_at",
        "analysis",
        "inputs",
        "parameters",
        "samples",
    }


def _write(tmp_path: Path, mutate: Any = None, raw: str | None = None) -> Path:
    settings = _settings(tmp_path)
    data = to_json(settings)
    if mutate is not None:
        mutate(data)
    path = tmp_path / "run.json"
    path.write_text(raw if raw is not None else json.dumps(data), encoding="utf-8")
    return path


def _drop(*keys: str) -> Any:
    def mutate(data: dict[str, Any]) -> None:
        node = data
        for key in keys[:-1]:
            node = node[key]
        del node[keys[-1]]

    return mutate


def _set(value: object, *keys: str) -> Any:
    def mutate(data: dict[str, Any]) -> None:
        node = data
        for key in keys[:-1]:
            node = node[key]
        node[keys[-1]] = value

    return mutate


@pytest.mark.parametrize(
    ("mutate", "raw", "expect"),
    [
        (None, "{not json", "JSON"),
        (None, "[1, 2]", "JSON 物件"),
        (_set(FORMAT_VERSION + 1, "format_version"), None, "比這個程式認得的"),
        (_set(0, "format_version"), None, "格式版本不對"),
        (_set("sanger", "analysis"), None, "不是 NGS"),
        (_drop("inputs", "samples_dir"), None, "inputs.samples_dir"),
        (_drop("parameters", "primer_set"), None, "parameters.primer_set"),
        (_set("20", "parameters", "quality_threshold"), None, "parameters.quality_threshold"),
        (_set(True, "parameters", "length_threshold"), None, "parameters.length_threshold"),
        (_set("ACGX", "parameters", "primer_set", "forward"), None, "IUPAC"),
        (_set("昨天", "written_at"), None, "written_at"),
        (_set([1], "samples"), None, "samples[0]"),
        (_set({"blastn": 3}, "parameters", "tools"), None, "parameters.tools"),
        # 門檻的範圍與設定對話框同一條規則 (ngs.parse_threshold): 負數不可載入
        (_set(-5, "parameters", "quality_threshold"), None, "parameters.quality_threshold"),
        (_set(-1, "parameters", "length_threshold"), None, "parameters.length_threshold"),
        (_set("yes", "parameters", "primer_set", "builtin"), None, "primer_set.builtin"),
        (_set("", "parameters", "sample_info"), None, "parameters.sample_info"),
    ],
)
def test_broken_files_are_refused_with_the_reason(
    tmp_path: Path, mutate: Any, raw: str | None, expect: str
) -> None:
    path = _write(tmp_path, mutate, raw)
    with pytest.raises(RunFileError, match=re.escape(expect)):
        read_run_file(path)


def test_missing_file_is_refused(tmp_path: Path) -> None:
    with pytest.raises(RunFileError):
        read_run_file(tmp_path / "run.json")


def test_newer_file_with_extra_fields_still_loads_when_version_is_known(tmp_path: Path) -> None:
    """同一個格式版本多出來的欄位不影響載入 (欄位只增不改時版本號不變)"""
    path = _write(tmp_path, _set("later", "extra_field"))
    assert read_run_file(path).settings == _settings(tmp_path)


def test_compare_samples_names_what_differs() -> None:
    a = RecordedSample("S1", "S1_R1.fq", "S1_R2.fq")
    b = RecordedSample("S2", "S2_R1.fq", "S2_R2.fq")
    c = RecordedSample("S3", "S3_R1.fq", "S3_R2.fq")
    assert compare_samples((a, b), (a, b)) == ""
    text = compare_samples((a, b), (a, c))
    assert "少了 1 個（S2）" in text and "多了 1 個（S3）" in text
    renamed = RecordedSample("S1", "S1_R1.fastq", "S1_R2.fastq")
    assert "檔名不同 1 個（S1）" in compare_samples((a,), (renamed,))


def test_prepare_writes_run_json_matching_versions_txt(tmp_path: Path, tools_ok: None) -> None:
    config = ngs.NGSConfig()
    config.ref_path = ""
    config.primer_set = COI_F1R1
    config.quality_threshold = 27
    config.length_threshold = 111
    request = _request(
        tmp_path, config=config, tool_overrides={"blastn": "", "vsearch": "C:/v.exe"}
    )
    ngs.prepare_ngs_run(request)
    data = json.loads((request.outputs_dir / "run.json").read_text(encoding="utf-8"))
    loaded = read_run_file(request.outputs_dir / "run.json")
    assert loaded.settings.primer_set == COI_F1R1
    assert data["parameters"]["tools"] == {"vsearch": "C:/v.exe"}  # 空字串 = 自動偵測, 不寫
    assert data["parameters"]["reference_table"] is None
    assert data["samples"] == [{"name": "S1", "r1": "S1_R1.fastq", "r2": "S1_R2.fastq"}]
    assert Path(data["inputs"]["samples_dir"]).is_absolute()
    # versions.txt 的參數出自同一份 RunSettings
    versions = (request.outputs_dir / "versions.txt").read_text(encoding="utf-8")
    for value in ("COI F1/R1", COI_F1R1.forward, COI_F1R1.reverse, "27", "111"):
        assert value in versions
    assert ngs.versions_parameters(loaded.settings)["Primer 組合"] == "COI F1/R1"


def test_prepare_replaces_the_old_run_json_and_failure_keeps_it(
    tmp_path: Path, tools_ok: None
) -> None:
    request = _request(tmp_path)
    ngs.prepare_ngs_run(request)
    first = (request.outputs_dir / "run.json").read_text(encoding="utf-8")
    request.config.length_threshold = 222
    ngs.prepare_ngs_run(request)
    second = (request.outputs_dir / "run.json").read_text(encoding="utf-8")
    assert first != second and '"length_threshold": 222' in second
    # 檢查沒過 (資料庫不存在): 不動上一次的 run.json
    bad = _request(tmp_path, database_selector="nope")
    with pytest.raises(ngs.PreflightError):
        ngs.prepare_ngs_run(bad)
    assert (request.outputs_dir / "run.json").read_text(encoding="utf-8") == second
