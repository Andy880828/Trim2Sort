"""樣本資訊表 (src/sample_info.py) 與它併進彙整表、報告、run.json 的地方

會悄悄出錯的地方: 格式錯誤的格子被當成空白、樣本名對不上卻沒人說、缺值變成 0、欄名撞到長表既有的欄、
Big5 的 CSV 讀成亂碼入庫、沒有使用時輸出檔多了東西。
"""

import csv
from datetime import date, datetime
import json
from pathlib import Path
from typing import cast

from openpyxl import Workbook, load_workbook
import pytest

from src import ngs, report, run_config, sample_info, summary
from src.primers import DEFAULT_SET
from src.sample_info import SampleInfo, check_sample_info, load_sample_info
from src.utils.background import PreflightError
from src.utils.i18n import set_language
from tests.test_summary import BLAST_S1, COUNTS, OTU_S1, Run, _sheet

HEADER = ["sample", "station", "date", "latitude", "longitude", "volume_ml", "depth_m"]


def _rows(*data: list[object]) -> list[list[object]]:
    return [list(HEADER), *data]


def _xlsx(path: Path, rows: list[list[object]]) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    for row in rows:
        sheet.append(row)
    workbook.save(path)
    return path


def _errors(rows: list[list[object]], names: tuple[str, ...] = ("A", "B")) -> tuple[str, ...]:
    return check_sample_info(rows, names).errors


# ---------- 檢查 ----------


def test_valid_table_keeps_values_and_orders_known_columns_first() -> None:
    rows = [
        ["Depth_m", "NOTES", " Sample ", "volume_ml", "date"],
        [5.5, "n1", "A", 500, datetime(2024, 5, 3)],
        [None, None, "B", "250.5", "2024-05-04"],
    ]
    info = check_sample_info(rows, ["A", "B"])
    assert info.errors == () and info.warnings == ()
    assert info.columns == ("date", "volume_ml", "notes", "Depth_m")
    assert info.values == {
        "A": ("2024-05-03", 500, "n1", 5.5),
        "B": ("2024-05-04", 250.5, None, None),
    }


def test_blank_cells_stay_blank_not_zero() -> None:
    info = check_sample_info(_rows(["A", None, None, None, None, None, None]), ["A"])
    assert info.values == {"A": (None,) * len(info.columns)}


@pytest.mark.parametrize("cell", ["2024-05-03", "2024/5/3", "2024/05/03", "2024-5-3", " 2024/5/3 "])
def test_year_first_dates_are_accepted_and_written_as_iso(cell: str) -> None:
    """年在最前面的寫法沒有歧義 (Excel 存成 CSV 常是 2024/5/3): 接受並一律寫成 YYYY-MM-DD"""
    rows = _rows(["A", "s1", cell] + [None] * 4)
    info = check_sample_info(rows, ["A"])
    assert info.errors == ()
    assert info.values is not None and info.values["A"][info.columns.index("date")] == "2024-05-03"


def test_empty_rows_are_skipped_and_row_numbers_follow_the_sheet() -> None:
    rows = _rows([None] * 7, ["A", "s1"] + [None] * 5, [None] * 7, ["B", "s2"] + [None] * 5)
    info = check_sample_info(rows, ["A", "B"])
    assert info.errors == () and info.row_numbers == {"A": 3, "B": 5}


@pytest.mark.parametrize(
    ("cell", "column", "needle"),
    [
        ("5/3/2024", "date", "date"),  # 年不在最前面: 月日順序有歧義, 不猜
        ("2024.5.3", "date", "date"),
        ("2024-13-40", "date", "date"),
        (45000, "date", "date"),
        (datetime(2024, 5, 3, 14, 30), "date", "date"),
        (91, "latitude", "latitude"),
        ("north", "latitude", "latitude"),
        (-180.5, "longitude", "longitude"),
        ("500 mL", "volume_ml", "volume_ml"),
        (0, "volume_ml", "volume_ml"),
        (-1, "volume_ml", "volume_ml"),
        (float("nan"), "latitude", "latitude"),
    ],
)
def test_bad_cells_are_errors_that_name_row_column_and_value(
    cell: object, column: str, needle: str
) -> None:
    row: list[object] = ["A"] + [None] * 6
    row[HEADER.index(column)] = cell
    errors = _errors(_rows(row), ("A",))
    assert len(errors) == 1
    assert "第 2 列" in errors[0] and needle in errors[0]


def test_every_bad_cell_is_listed_not_just_the_first() -> None:
    errors = _errors(
        _rows(["A", None, "x", 99, None, None, None], ["B", None, None, None, 200, "y", None])
    )
    assert len(errors) == 4


def test_boundaries_are_accepted() -> None:
    info = check_sample_info(_rows(["A", None, None, -90, 180, 0.001, None]), ["A"])
    assert info.errors == ()


def test_excel_date_and_text_date_both_become_iso_text() -> None:
    info = check_sample_info(
        _rows(
            ["A", None, date(2024, 1, 2), None, None, None, None],
            ["B", None, "2024-01-03"] + [None] * 4,
        ),
        ["A", "B"],
    )
    d = info.columns.index("date")
    assert info.values is not None
    assert [info.values["A"][d], info.values["B"][d]] == ["2024-01-02", "2024-01-03"]


def test_duplicate_sample_names_list_every_row() -> None:
    errors = _errors(_rows(["A"] + [None] * 6, ["B"] + [None] * 6, ["A"] + [None] * 6))
    assert len(errors) == 1 and "A" in errors[0] and "2" in errors[0] and "4" in errors[0]


def test_missing_sample_column_lists_the_columns_found() -> None:
    errors = check_sample_info([["name", "station"], ["A", "x"]], ["A"]).errors
    assert len(errors) == 1 and "name" in errors[0] and "station" in errors[0]


def test_blank_sample_with_other_data_is_an_error() -> None:
    errors = _errors(_rows([None, "s1"] + [None] * 5))
    assert len(errors) == 1 and "第 2 列" in errors[0]


def test_duplicate_column_names_ignore_case() -> None:
    errors = check_sample_info([["sample", "Station", "STATION"], ["A", "x", "y"]], ["A"]).errors
    assert len(errors) == 1 and "STATION" in errors[0]


@pytest.mark.parametrize("name", [*summary.LONG_COLUMNS[1:], *summary.REFERENCE_COLUMNS])
def test_custom_column_cannot_reuse_a_long_table_column(name: str) -> None:
    """長表既有的欄 (含有對照表時加的欄) 都不能當自訂欄名, 大小寫不分: 規則由 summary 的欄位常數決定"""
    for spelled in (name, name.upper()):
        errors = check_sample_info([["sample", spelled], ["A", "x"]], ["A"]).errors
        assert len(errors) == 1 and spelled in errors[0]


def test_reserved_columns_follow_the_long_table_constants() -> None:
    assert sample_info.reserved_columns() == {
        name.lower() for name in (*summary.LONG_COLUMNS, *summary.REFERENCE_COLUMNS)
    } - {"sample"}


def test_unmatched_names_are_warnings_listing_each_one() -> None:
    info = check_sample_info(
        _rows(["A"] + [None] * 6, ["Z"] + [None] * 6, ["Y"] + [None] * 6), ["A", "B", "C"]
    )
    assert info.errors == ()
    assert info.matched == ("A",)
    assert info.unmatched_rows == (("Z", 3), ("Y", 4))
    assert info.missing == ("B", "C")
    assert len(info.warnings) == 4
    assert info.row_for("B") == (None,) * len(info.columns)  # 沒有的樣本是空白, 不是 0


def test_sample_names_must_match_exactly() -> None:
    info = check_sample_info(_rows(["a"] + [None] * 6), ["A"])
    assert info.matched == () and len(info.warnings) == 2


def test_numeric_sample_names_from_excel_match_text_names() -> None:
    info = check_sample_info([["sample"], [101.0], [102]], ["101", "102"])
    assert info.matched == ("101", "102")


def test_empty_table_is_an_error() -> None:
    assert check_sample_info([], ["A"]).errors
    assert check_sample_info([[None, None]], ["A"]).errors


# ---------- 讀檔 ----------


def test_load_xlsx_reads_the_first_sheet_and_date_cells(tmp_path: Path) -> None:
    path = _xlsx(
        tmp_path / "i.xlsx",
        _rows(["A", "st", datetime(2024, 5, 3), 25.0478, 121.5319, 500, 3.5]),
    )
    info = load_sample_info(path, ["A"])
    assert info.errors == ()
    assert info.row_for("A") == ("st", "2024-05-03", 25.0478, 121.5319, 500, 3.5)


def test_load_csv_with_and_without_bom(tmp_path: Path) -> None:
    for encoding in ("utf-8", "utf-8-sig"):
        path = tmp_path / f"{encoding}.csv"
        with path.open("w", encoding=encoding, newline="") as handle:
            csv.writer(handle).writerows([["sample", "station"], ["A", "測站一"]])
        info = load_sample_info(path, ["A"])
        assert info.errors == () and info.row_for("A") == ("測站一",)


def test_big5_csv_is_refused_with_an_explanation(tmp_path: Path) -> None:
    path = tmp_path / "big5.csv"
    path.write_bytes("sample,station\nA,測站一\n".encode("big5"))
    info = load_sample_info(path, ["A"])
    assert len(info.errors) == 1 and "UTF-8" in info.errors[0]
    assert info.values is None  # 亂碼不入庫


def test_unreadable_files_give_an_error_not_an_exception(tmp_path: Path) -> None:
    missing = load_sample_info(tmp_path / "none.xlsx", ["A"])
    assert len(missing.errors) == 1
    broken = tmp_path / "broken.xlsx"
    broken.write_text("not a workbook", encoding="utf-8")
    assert len(load_sample_info(broken, ["A"]).errors) == 1
    other = tmp_path / "t.xls"
    other.write_bytes(b"")
    assert ".xlsx" in load_sample_info(other, ["A"]).errors[0]


# ---------- 範本 ----------


@pytest.mark.parametrize("language", ["zh", "en"])
def test_template_lists_the_samples_and_loads_back_clean(tmp_path: Path, language: str) -> None:
    set_language(language)
    try:
        path = sample_info.write_template(tmp_path / "t.xlsx", ["S1", "S2", "S3"])
    finally:
        set_language("zh")
    workbook = load_workbook(path)
    first = [list(row) for row in workbook.worksheets[0].iter_rows(values_only=True)]
    assert first[0] == ["sample", *(spec.name for spec in sample_info.COLUMNS)]
    assert [row[0] for row in first[1:]] == ["S1", "S2", "S3"]
    assert all(cell is None for row in first[1:] for cell in row[1:])  # 不放示範資料
    help_rows = [list(row) for row in workbook.worksheets[1].iter_rows(values_only=True)]
    described = {row[0] for row in help_rows[1:] if row[0]}
    assert {"sample", *(spec.name for spec in sample_info.COLUMNS)} <= described
    info = load_sample_info(path, ["S1", "S2", "S3"])
    assert info.errors == () and info.warnings == () and info.matched == ("S1", "S2", "S3")


def test_template_help_is_in_the_interface_language(tmp_path: Path) -> None:
    set_language("en")
    try:
        path = sample_info.write_template(tmp_path / "t.xlsx", ["S1"])
    finally:
        set_language("zh")
    sheet = load_workbook(path).worksheets[1]
    text = " ".join(str(c) for row in sheet.iter_rows(values_only=True) for c in row if c)
    assert not any("\u4e00" <= char <= "\u9fff" for char in text)


# ---------- 併進彙整表 ----------


def _summary_run(tmp_path: Path) -> Run:
    run = Run(tmp_path, None)
    run.ok("S1", BLAST_S1, OTU_S1, COUNTS)
    run.stopped("S2", ngs.SampleStatus.FAILED, "C_quality", COUNTS)
    run.ok("S3", BLAST_S1, OTU_S1, COUNTS)
    return run


def _write(run: Run, info: SampleInfo | None) -> summary.SummaryFiles:
    return summary.write_summary(
        run.outputs,
        run.planned,
        run.outcomes,
        None,
        summary.MethodFacts(
            sample_count=3,
            primer_set=DEFAULT_SET,
            quality_threshold=20,
            length_threshold=150,
            database_name="MyDB",
            tool_versions={},
            app_version="9.9.9",
            reference_name=None,
        ),
        info,
    )


def _info(tmp_path: Path, names: list[str]) -> SampleInfo:
    path = _xlsx(
        tmp_path / "info.xlsx",
        [
            ["sample", "station", "latitude", "depth_m"],
            ["S1", "st1", 25.5, 3],
            ["S3", "st3", None, None],
            ["ghost", "gh", 1, 1],
        ],
    )
    info = load_sample_info(path, names)
    assert info.errors == ()
    return info


def test_control_characters_are_refused_with_their_position() -> None:
    """控制字元寫不進 xlsx (整份彙整表會因此產生不了): 檢查時就擋下, 指出列與欄"""
    rows = _rows(["A", "st\x01", None, None, None, None, "ok"], ["B\x02", "s2"] + [None] * 5)
    info = check_sample_info(rows, ["A"])
    assert len(info.errors) == 2 and info.values is None
    assert "第 2 列的 station" in info.errors[0] and "控制字元" in info.errors[0]
    assert "第 3 列的 sample" in info.errors[1]
    header = check_sample_info([["sample", "bad\x07name"], ["A", "x"]], ["A"])
    assert any("第 2 欄的欄名" in error for error in header.errors)


def test_text_starting_with_equals_is_stored_as_text_not_a_formula(tmp_path: Path) -> None:
    """樣本資訊表的內容是外部輸入: 以 = 開頭的文字不可在 summary.xlsx 變成公式"""
    run = _summary_run(tmp_path)
    path = _xlsx(tmp_path / "info.xlsx", [["sample", "station", "memo"], ["S1", "x", "y"]])
    workbook = load_workbook(path)
    sheet = workbook.active
    assert sheet is not None
    for cell, text in (("B2", "=1+1"), ("C2", '=HYPERLINK("http://example.invalid")')):
        sheet[cell].value = text
        sheet[cell].data_type = "s"
    workbook.save(path)
    info = load_sample_info(path, ["S1", "S2", "S3"])
    assert info.errors == ()
    files = _write(run, info)
    for name in ("樣本資訊", "長表"):
        cells = [c for row in load_workbook(files.xlsx)[name].iter_rows() for c in row]
        assert not [c.coordinate for c in cells if c.data_type == "f"], name
        assert "=1+1" in {c.value for c in cells}, name


def test_failed_write_leaves_no_half_written_summary(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """xlsx 寫好、csv 寫不進去: 兩個檔都不可留下 (使用者會把半套當成完整的)"""
    run = _summary_run(tmp_path)

    def broken(*_args: object, **_kwargs: object) -> None:
        raise OSError("disk full")

    monkeypatch.setattr("pandas.DataFrame.to_csv", broken)
    with pytest.raises(OSError, match="disk full"):
        _write(run, None)
    left = sorted(p.name for p in run.outputs.iterdir() if p.is_file())
    assert not [name for name in left if name.startswith("summary")], left


def test_info_sheet_long_table_and_csv_carry_the_columns(tmp_path: Path) -> None:
    run = _summary_run(tmp_path)
    info = _info(tmp_path, ["S1", "S2", "S3"])
    files = _write(run, info)
    sheet = _sheet(files.xlsx, "樣本資訊")
    assert sheet == [
        ["sample", "station", "latitude", "depth_m"],
        ["S1", "st1", 25.5, 3],
        ["S2", None, None, None],  # 失敗的樣本也在; 表裡沒有 → 空白
        ["S3", "st3", None, None],
    ]
    long = _sheet(files.xlsx, "長表")
    assert long[0][-3:] == ["station", "latitude", "depth_m"]
    by_sample = {row[0]: row[-3:] for row in long[1:]}
    assert by_sample["S1"] == ["st1", 25.5, 3] and by_sample["S3"] == ["st3", None, None]
    rows = list(csv.reader(files.csv.read_text(encoding="utf-8-sig").splitlines()))
    assert rows[0][-3:] == ["station", "latitude", "depth_m"]
    assert all(row[-3:][0] in ("st1", "st3") for row in rows[1:])
    notes = " ".join(str(c) for r in _sheet(files.xlsx, "說明") for c in r if c)
    assert "info.xlsx" in notes and "ghost" in notes and "S2" in notes


def test_without_info_nothing_changes_except_the_notes_line(tmp_path: Path) -> None:
    run = _summary_run(tmp_path)
    files = _write(run, None)
    workbook = load_workbook(files.xlsx, read_only=True)
    try:
        assert "樣本資訊" not in workbook.sheetnames
    finally:
        workbook.close()
    assert _sheet(files.xlsx, "長表")[0] == list(summary.LONG_COLUMNS)
    notes = [r for r in _sheet(files.xlsx, "說明") if r[0] == "樣本資訊"]
    assert len(notes) == 1  # 「沒有使用」一句
    assert not any(item == "樣本資訊" for item, _text in files.data.notes())  # 報告用的說明不變


def test_report_gets_a_section_only_when_the_table_is_used(tmp_path: Path) -> None:
    run = _summary_run(tmp_path)
    plain = report.render_report(
        _write(run, None).data, report.ReportContext(None, datetime(2026, 1, 1), tmp_path)
    )
    used = report.render_report(
        _write(run, _info(tmp_path, ["S1", "S2", "S3"])).data,
        report.ReportContext(None, datetime(2026, 1, 1), tmp_path),
    )
    assert "樣本資訊" not in plain and "depth_m" not in plain
    assert "樣本資訊" in used and "depth_m" in used and "st1" in used


# ---------- run.json ----------


def _settings(path: str | None) -> run_config.RunSettings:
    return run_config.RunSettings(
        database_dir="d",
        database_selector="x",
        samples_dir="s",
        outputs_dir="o",
        primer_set=DEFAULT_SET,
        quality_threshold=20,
        length_threshold=150,
        sample_info_path=path,
    )


@pytest.mark.parametrize("path", ["C:/data/info.xlsx", None])
def test_run_json_round_trips_the_sample_info_path(tmp_path: Path, path: str | None) -> None:
    file = tmp_path / "run.json"
    file.write_text(json.dumps(run_config.to_json(_settings(path))), encoding="utf-8")
    assert run_config.read_run_file(file).settings.sample_info_path == path


def test_run_json_without_the_field_loads_as_not_used(tmp_path: Path) -> None:
    data = run_config.to_json(_settings("C:/data/info.xlsx"))
    del cast("dict[str, object]", data["parameters"])["sample_info"]
    file = tmp_path / "run.json"
    file.write_text(json.dumps(data), encoding="utf-8")
    assert run_config.read_run_file(file).settings.sample_info_path is None
    assert run_config.FORMAT_VERSION == 1


def test_run_json_rejects_a_non_text_sample_info(tmp_path: Path) -> None:
    data = run_config.to_json(_settings(None))
    cast("dict[str, object]", data["parameters"])["sample_info"] = 5
    file = tmp_path / "run.json"
    file.write_text(json.dumps(data), encoding="utf-8")
    with pytest.raises(run_config.RunFileError):
        run_config.read_run_file(file)


def test_versions_parameters_record_the_table(tmp_path: Path) -> None:
    used = ngs.versions_parameters(_settings("C:/data/info.xlsx"))
    unused = ngs.versions_parameters(_settings(None))
    assert "C:/data/info.xlsx" in used.values()
    assert "C:/data/info.xlsx" not in unused.values() and len(used) == len(unused)


# ---------- 開始前檢查 ----------


def test_prepare_refuses_a_table_with_errors_before_touching_the_outputs(tmp_path: Path) -> None:
    samples, outputs = tmp_path / "in", tmp_path / "out"
    samples.mkdir()
    outputs.mkdir()
    for name in ("A_R1.fastq", "A_R2.fastq"):
        (samples / name).write_text("@r\nACGT\n+\nIIII\n", encoding="utf-8")
    keep = outputs / "keep.txt"
    keep.write_text("previous", encoding="utf-8")
    bad = _xlsx(tmp_path / "bad.xlsx", [["name"], ["A"]])
    config = ngs.NGSConfig()
    config.sample_info_path = str(bad)
    request = ngs.NGSRequest(
        database_dir=tmp_path,
        database_selector="x",
        samples_dir=samples,
        outputs_dir=outputs,
        config=config,
    )
    with pytest.raises(PreflightError) as caught:
        ngs.prepare_ngs_run(request)
    assert caught.value.field == "sample_info" and "sample" in caught.value.message
    assert keep.is_file()
