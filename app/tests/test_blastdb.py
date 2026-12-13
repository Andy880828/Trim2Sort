"""建庫與合併資料庫 (src/blastdb.py) 的測試

重點是「曾經會出事或一定要擋下」的路徑: 對不到 taxid 要全部列出並拒絕、序列對照表的各種錯誤、
已存在要讓呼叫端決定、取消與失敗不留半成品、合併的來源檢查。
需要真的 BLAST+ 工具的測試在工具不存在時略過 (工具由啟動檔或 `uv run python -m src.utils.tools` 下載)。
"""

import dataclasses
import gzip
from pathlib import Path
import random
import struct
import subprocess
import sys
import tarfile
import threading
import time

import pandas as pd
import pytest

from src import blastdb
from src.blastdb import (
    CODE_EXISTS,
    CODE_UNMAPPED,
    BuildRequest,
    DatabaseJobError,
    DatabasePreflightError,
    DatabaseSource,
    MergeRequest,
    prepare_build,
    prepare_merge,
    read_sequence_table,
)
from src.utils.background import TaskCancelled
from src.utils.path_utils import get_database_examples_dir
from src.utils.subprocess_utils import run_command
from src.utils.tools import ToolOrigin, ToolStatus, find_tool

REAL_TOOLS = find_tool("makeblastdb") is not None and find_tool("blastdb_aliastool") is not None
needs_blast = pytest.mark.skipif(not REAL_TOOLS, reason="BLAST+ 工具不存在")

SPECIES = {"9606": "Homo sapiens", "7955": "Danio rerio", "8030": "Salmo salar"}


def _fake_taxdb(directory: Path) -> Path:
    """依 NCBI taxdb 的格式做一份只有三個物種的 taxdb (資料夾)"""
    directory.mkdir(parents=True, exist_ok=True)
    data, index = b"", struct.pack(">II4i", 0x8739, len(SPECIES), 0, 0, 0, 0)
    for taxid, name in sorted(SPECIES.items(), key=lambda item: int(item[0])):
        index += struct.pack(">ii", int(taxid), len(data))
        data += f"{name}\tcommon\tfishes\tEukaryota".encode()
    (directory / "taxdb.bti").write_bytes(index)
    (directory / "taxdb.btd").write_bytes(data)
    return directory


def _taxdb_tar(directory: Path, target: Path) -> Path:
    with tarfile.open(target, "w:gz") as tar:
        for name in ("taxdb.btd", "taxdb.bti"):
            tar.add(directory / name, arcname=name)
    return target


def _accession_file(path: Path, rows: dict[str, str]) -> Path:
    lines = ["accession\taccession.version\ttaxid\tgi"]
    lines += [f"{acc}\t{acc}.1\t{taxid}\t0" for acc, taxid in rows.items()]
    with gzip.open(path, "wt", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(lines) + "\n")
    return path


def _fasta(path: Path, ids: list[str]) -> Path:
    path.write_text("".join(f">{i} test\nACGTACGTAC\n" for i in ids), encoding="utf-8")
    return path


def _ok_status(name: str, path: Path | None = None) -> ToolStatus:
    return ToolStatus(name, path or Path(name), ToolOrigin.BUNDLED, "2.17.0+", None)


@pytest.fixture
def fake_tools(monkeypatch: pytest.MonkeyPatch) -> None:
    """檢查階段不需要真的工具 (只測會在執行 makeblastdb 之前就結束的路徑)"""
    monkeypatch.setattr(
        blastdb, "check_tools", lambda names, _explicit=None, **_kw: [_ok_status(n) for n in names]
    )


@pytest.fixture
def inputs(tmp_path: Path) -> dict[str, Path]:
    taxdb = _fake_taxdb(tmp_path / "taxdb_dir")
    return {
        "taxdb": taxdb,
        "taxdb_tar": _taxdb_tar(taxdb, tmp_path / "taxdb.tar.gz"),
        "accession": _accession_file(tmp_path / "a2t.gz", {"MN1": "9606", "MN2": "7955"}),
        "out": tmp_path / "out",
    }


def _request(
    tmp_path: Path, inputs: dict[str, Path], ids: list[str], **overrides: object
) -> BuildRequest:
    base = BuildRequest(
        fasta=_fasta(tmp_path / "seq.fasta", ids) if ids else tmp_path / "unused.fasta",
        accession2taxid=inputs["accession"],
        taxdb=inputs["taxdb_tar"],
        title="test_db",
        output_dir=inputs["out"],
    )
    return dataclasses.replace(base, **overrides)


# ---------- 序列對照表 ----------


def test_sequence_table_reads_csv_tsv_and_xlsx(tmp_path: Path) -> None:
    rows = [("LiaoLab1", "9606"), ("LiaoLab2", "7955")]
    csv_path = tmp_path / "t.csv"
    csv_path.write_text("id,taxid\n" + "\n".join(f"{a},{b}" for a, b in rows), encoding="utf-8-sig")
    tsv_path = tmp_path / "t.tsv"
    tsv_path.write_text("\n".join(f"{a}\t{b}" for a, b in rows), encoding="utf-8")
    xlsx_path = tmp_path / "t.xlsx"
    pd.DataFrame([["id", "taxid"], *[[a, int(b)] for a, b in rows]]).to_excel(
        xlsx_path, header=False, index=False
    )

    expected = dict(rows)
    assert read_sequence_table(csv_path).entries == expected
    assert read_sequence_table(csv_path).header == ("id", "taxid")  # 標題列要讓介面看得到
    assert read_sequence_table(tsv_path).entries == expected
    assert read_sequence_table(tsv_path).header is None
    assert read_sequence_table(xlsx_path).entries == expected


def test_sequence_table_reports_every_bad_row(tmp_path: Path) -> None:
    path = tmp_path / "t.tsv"
    path.write_text(
        "A1\t9606\nA1\t7955\nB2\tabc\n\t9606\nC3\n\nD4\t12.0\nE5\t-5\n", encoding="utf-8"
    )

    table = read_sequence_table(path)

    assert table.entries == {"A1": "9606", "D4": "12"}  # Excel 的 12.0 視為 12
    assert table.duplicates == ("A1",)
    assert [row.split("：")[0] for row in table.invalid] == [
        "第 3 列",
        "第 4 列",
        "第 5 列",
        "第 8 列",
    ]


def test_sequence_table_rejects_unsupported_and_non_utf8(tmp_path: Path) -> None:
    legacy = tmp_path / "t.xls"
    legacy.write_bytes(b"")
    with pytest.raises(blastdb.TableReadError):
        read_sequence_table(legacy)
    big5 = tmp_path / "t.csv"
    big5.write_bytes("樣本,9606\n".encode("big5"))
    with pytest.raises(blastdb.TableReadError):
        read_sequence_table(big5)


# ---------- 建庫前的檢查 ----------


def test_prepare_build_reports_all_field_problems_at_once(
    tmp_path: Path, inputs: dict[str, Path], fake_tools: None
) -> None:
    request = BuildRequest(
        fasta=tmp_path / "missing.fasta",
        accession2taxid=tmp_path / "missing.gz",
        taxdb=tmp_path / "missing.tar.gz",
        title="bad name",
        output_dir=inputs["out"],
        seq_table=tmp_path / "missing.csv",
    )

    with pytest.raises(DatabasePreflightError) as error:
        prepare_build(request)

    fields = {p.field for p in error.value.problems}
    assert fields == {"fasta", "accession2taxid", "taxdb", "title", "seq_table"}
    assert not inputs["out"].exists()  # 檢查階段不寫輸出資料夾


def test_prepare_build_rejects_bad_fasta_headers(
    tmp_path: Path, inputs: dict[str, Path], fake_tools: None
) -> None:
    fasta = tmp_path / "seq.fasta"
    fasta.write_text(f">DUP\nAC\n>DUP\nAC\n>{'X' * 51}\nAC\n>\nAC\n", encoding="utf-8")

    with pytest.raises(DatabasePreflightError) as error:
        prepare_build(_request(tmp_path, inputs, [], fasta=fasta, accession2taxid=None))

    titles = {p.title for p in error.value.for_field("fasta")}
    assert {"序列編號重複", "序列編號太長", "標頭沒有序列編號"} <= titles
    assert not error.value.for_field(
        "accession2taxid"
    )  # 重複編號已是錯誤, 不再多報「需要 accession2taxid」
    duplicates = next(p for p in error.value.problems if p.title == "序列編號重複")
    assert duplicates.items == ("DUP",)


def test_prepare_build_seq_table_errors_are_listed(
    tmp_path: Path, inputs: dict[str, Path], fake_tools: None
) -> None:
    """序列對照表: 不在 FASTA 的編號、taxdb 查不到的 taxid、重複編號都要明確列出是哪幾筆"""
    table = tmp_path / "t.tsv"
    table.write_text("S1\t9606\nS1\t7955\nS2\t424242\nGHOST\t9606\n", encoding="utf-8")
    request = _request(tmp_path, inputs, ["S1", "S2", "MN1"], seq_table=table)

    with pytest.raises(DatabasePreflightError) as error:
        prepare_build(request)

    by_title = {p.title: p for p in error.value.for_field("seq_table")}
    assert by_title["序列編號重複"].items == ("S1",)
    assert by_title["FASTA 裡沒有這些編號"].items == ("GHOST",)
    assert by_title["taxdb 查不到這些 taxid"].items == ("S2 (424242)",)


def test_prepare_build_summary_counts_sources_and_shows_names(
    tmp_path: Path, inputs: dict[str, Path], fake_tools: None
) -> None:
    table = tmp_path / "t.tsv"
    table.write_text("S1\t8030\n", encoding="utf-8")
    run = prepare_build(_request(tmp_path, inputs, ["S1", "MN1", "MN2"], seq_table=table))
    try:
        summary = run.summary
        assert (summary.fasta_sequences, summary.from_table, summary.from_accession) == (3, 1, 2)
        assert [(e.seq_id, e.taxid, e.name) for e in summary.table_entries] == [
            ("S1", "8030", "Salmo salar")
        ]
        assert "test_db.ndb" in summary.planned_files
        assert summary.accession2taxid_path == inputs["accession"]
    finally:
        run.discard()


def test_prepare_build_needs_accession2taxid_only_when_table_does_not_cover(
    tmp_path: Path, inputs: dict[str, Path], fake_tools: None
) -> None:
    table = tmp_path / "t.tsv"
    table.write_text("S1\t9606\n", encoding="utf-8")
    covered = prepare_build(
        _request(tmp_path, inputs, ["S1"], seq_table=table, accession2taxid=None)
    )
    covered.discard()
    assert covered.summary.from_accession == 0
    assert covered.summary.accession2taxid_path is None

    with pytest.raises(DatabasePreflightError) as error:
        prepare_build(
            _request(tmp_path, inputs, ["S1", "MN1"], seq_table=table, accession2taxid=None)
        )
    assert [p.field for p in error.value.problems] == ["accession2taxid"]


def test_prepare_build_existing_database_needs_explicit_overwrite(
    tmp_path: Path, inputs: dict[str, Path], fake_tools: None
) -> None:
    inputs["out"].mkdir()
    (inputs["out"] / "test_db.ndb").write_bytes(b"old")
    (inputs["out"] / "other.ndb").write_bytes(b"keep")
    request = _request(tmp_path, inputs, ["MN1"])

    with pytest.raises(DatabasePreflightError) as error:
        prepare_build(request)
    assert error.value.code == CODE_EXISTS
    assert error.value.problems[0].items == ("test_db.ndb",)  # 只列同名的, 不含別的庫

    allowed = _request(tmp_path, inputs, ["MN1"], allow_overwrite=True)
    run = prepare_build(allowed)
    run.discard()
    assert run.summary.will_overwrite == ("test_db.ndb",)
    assert (inputs["out"] / "test_db.ndb").read_bytes() == b"old"  # 檢查階段不動檔案


def test_prepare_build_rejects_non_ascii_output_path_on_windows(
    tmp_path: Path, inputs: dict[str, Path], fake_tools: None, monkeypatch: pytest.MonkeyPatch
) -> None:
    """makeblastdb 在中文路徑的資料夾開不了資料庫 (Windows 實測); 判斷與前端同一個函式"""
    monkeypatch.setattr("src.utils.path_utils.is_windows", lambda: True)
    request = _request(tmp_path, inputs, ["MN1"], output_dir=tmp_path / "輸出")
    with pytest.raises(DatabasePreflightError) as error:
        prepare_build(request)
    assert error.value.for_field("output")[0].title == "路徑含非英文字元"
    monkeypatch.setattr("src.utils.path_utils.is_windows", lambda: False)
    prepare_build(request).discard()  # 其他平台沒有實測到問題, 不擋


def test_prepare_build_accepts_a_fasta_in_a_non_ascii_folder(
    tmp_path: Path, inputs: dict[str, Path], fake_tools: None, monkeypatch: pytest.MonkeyPatch
) -> None:
    """實測 (BLAST+ 2.17.0, Windows): makeblastdb -in 讀中文路徑的 FASTA 正常, 不該被擋"""
    monkeypatch.setattr("src.utils.path_utils.is_windows", lambda: True)
    folder = tmp_path / "序列"
    folder.mkdir()
    request = _request(tmp_path, inputs, ["MN1"], fasta=_fasta(folder / "資料.fasta", ["MN1"]))
    prepare_build(request).discard()


# ---------- 對不到 taxid: 全部列出並拒絕 ----------


def test_unmapped_sequences_are_all_listed_and_nothing_is_built(
    tmp_path: Path, inputs: dict[str, Path], fake_tools: None
) -> None:
    """資料誠實性: 對不到 taxid 的序列不可默默丟掉, 也不可建出缺這些序列的庫"""
    ids = ["MN1", "MN2", "GHOST1", "GHOST2", "GHOST3"]
    run = prepare_build(_request(tmp_path, inputs, ids))

    with pytest.raises(DatabasePreflightError) as error:
        run.run()

    problem = error.value.problems[0]
    assert error.value.code == CODE_UNMAPPED
    assert problem.field == "fasta"
    assert problem.items == ("GHOST1", "GHOST2", "GHOST3")  # 全部列出, 不多不少
    # 介面把序列對照表收在這個入口後面; 訊息要指向它 (入口文字改了, 這裡與 test_ui_database 一起紅)
    assert "有自己定序的序列（沒有 accession）" in problem.message
    out = inputs["out"]
    # 沒建任何資料庫檔案、沒留暫存資料夾; 只留清單檔讓使用者查看
    assert sorted(f.name for f in out.iterdir()) == ["test_db_no_taxid.txt"]
    assert (out / "test_db_no_taxid.txt").read_text().split() == list(problem.items)


def test_unmapped_in_multi_accession_header_is_listed_too(
    tmp_path: Path, inputs: dict[str, Path], fake_tools: None
) -> None:
    fasta = tmp_path / "seq.fasta"
    fasta.write_text(">MN1\nAC\n>X1;X2\nAC\n", encoding="utf-8")
    run = prepare_build(_request(tmp_path, inputs, [], fasta=fasta))
    with pytest.raises(DatabasePreflightError) as error:
        run.run()
    assert error.value.problems[0].items == ("X1;X2",)


def test_cancel_before_start_leaves_no_files(
    tmp_path: Path, inputs: dict[str, Path], fake_tools: None
) -> None:
    run = prepare_build(_request(tmp_path, inputs, ["MN1"]))
    cancel = threading.Event()
    cancel.set()
    with pytest.raises(TaskCancelled):
        run.run(cancel=cancel)
    assert not inputs["out"].exists() or list(inputs["out"].iterdir()) == []


def test_discard_removes_staged_taxdb(
    tmp_path: Path, inputs: dict[str, Path], fake_tools: None
) -> None:
    run = prepare_build(_request(tmp_path, inputs, ["MN1"]))
    staged = run._taxdb.temp_dir
    assert staged is not None and staged.is_dir()
    run.discard()
    assert not staged.exists()


# ---------- 可取消的外部命令 ----------


def test_run_command_cancel_kills_the_process() -> None:
    cancel = threading.Event()
    threading.Timer(0.5, cancel.set).start()
    started = time.monotonic()
    with pytest.raises(TaskCancelled):
        run_command([sys.executable, "-c", "import time; time.sleep(60)"], cancel=cancel)
    assert time.monotonic() - started < 10


def test_run_command_with_cancel_still_reports_failures() -> None:
    cancel = threading.Event()
    with pytest.raises(subprocess.CalledProcessError) as error:
        run_command(
            [sys.executable, "-c", "import sys; sys.stderr.write('boom'); sys.exit(3)"],
            cancel=cancel,
        )
    assert error.value.returncode == 3
    assert "boom" in error.value.stderr


# ---------- 真的建庫與合併 (需要 BLAST+) ----------


@needs_blast
def test_build_with_own_sequences_end_to_end(tmp_path: Path, inputs: dict[str, Path]) -> None:
    """自有序列 (序列對照表) + accession 混合建庫: 序列數、來源數、taxid 對應與記錄檔"""
    table = tmp_path / "t.tsv"
    table.write_text("LiaoLab1\t8030\n", encoding="utf-8")
    run = prepare_build(_request(tmp_path, inputs, ["LiaoLab1", "MN1", "MN2"], seq_table=table))
    progress: list[float | None] = []

    def report(text: str, fraction: float | None = None) -> None:
        progress.append(fraction)

    result = run.run(report)

    assert (result.sequences, result.from_table, result.from_accession, result.unmapped) == (
        3,
        1,
        2,
        0,
    )
    assert result.taxid_count == 3
    assert result.taxid_without_name == 0
    assert (inputs["out"] / "test_db.ndb").is_file()
    assert (inputs["out"] / "taxdb.btd").is_file()
    assert result.record_file.is_file()
    assert progress[-1] == 1.0
    assert not [f for f in inputs["out"].iterdir() if f.name.startswith("temp_")]


@needs_blast
def test_build_with_spaces_in_paths(tmp_path: Path, inputs: dict[str, Path]) -> None:
    """輸出資料夾與 FASTA 路徑含空白也要建得起來 (Windows 使用者名稱常有空白)

    實際事故: makeblastdb 的 cwd 含空白時, 建完庫驗證資料庫路徑在空白處被切開, 以結束碼 2 失敗;
    -in 含空白的路徑也找不到檔案。修法見 path_utils.blast_work_dir 與 blastdb._blast_in_argument。
    """
    spaced = tmp_path / "lab pc"
    spaced.mkdir()
    rng = random.Random(7)  # 固定種子: 兩條互不相似的序列
    sequences = {k: "".join(rng.choices("ACGT", k=150)) for k in ("MN1.1", "MN2.1")}
    fasta = spaced / "my seq.fasta"
    fasta.write_text("".join(f">{k}\n{v}\n" for k, v in sequences.items()), encoding="utf-8")
    request = _request(tmp_path, inputs, [], fasta=fasta, output_dir=spaced / "out dir")

    result = prepare_build(request).run()

    out = spaced / "out dir"
    assert result.sequences == 2
    for ext in ("ndb", "nin", "nsq", "nhr"):
        assert (out / f"test_db.{ext}").is_file()
    assert (out / "taxdb.btd").is_file()
    assert not [f for f in out.iterdir() if f.name.startswith("temp_")]
    # 建出來的資料庫要真的能比對, 而且 taxid 對得上 (blastn 與 NGS 流程一樣用 cwd + 名稱)
    blastn = find_tool("blastn")
    assert blastn is not None
    query = tmp_path / "query.fasta"
    query.write_text(f">q1\n{sequences['MN1.1']}\n>q2\n{sequences['MN2.1']}\n", encoding="utf-8")
    hits = run_command(
        [str(blastn), "-db", "test_db", "-query", str(query), "-outfmt", "6 qseqid sseqid staxid"],
        cwd=out,
    ).stdout
    top: dict[str, list[str]] = {}
    for line in hits.splitlines():  # 每條查詢的第一列是最佳比對
        top.setdefault(line.split("\t")[0], line.split("\t")[1:])
    assert top == {"q1": ["MN1.1", "9606"], "q2": ["MN2.1", "7955"]}


def test_build_and_merge_requests_become_absolute_paths(
    tmp_path: Path, inputs: dict[str, Path], monkeypatch: pytest.MonkeyPatch
) -> None:
    """相對路徑在 prepare_* 一開始就轉成絕對路徑 (makeblastdb 的 cwd 是暫存資料夾, 相對路徑會指到別處)"""
    monkeypatch.chdir(tmp_path)
    _fasta(tmp_path / "rel.fasta", ["MN1"])
    (tmp_path / "out").mkdir()
    request = _request(
        tmp_path,
        inputs,
        [],
        fasta=Path("rel.fasta"),
        taxdb=inputs["taxdb_tar"].relative_to(tmp_path),
        output_dir=Path("out"),
    )
    monkeypatch.setattr(
        blastdb, "check_tools", lambda names, _explicit=None, **_kw: [_ok_status(n) for n in names]
    )
    run = prepare_build(request)
    assert run.request.fasta == tmp_path / "rel.fasta"
    assert run.request.output_dir == tmp_path / "out"
    assert run.request.taxdb.is_absolute()

    _fake_db(tmp_path / "da", "da")
    _fake_db(tmp_path / "db", "db")
    merge = prepare_merge(
        MergeRequest(
            sources=(
                DatabaseSource(Path("da"), "da"),
                DatabaseSource(Path("db"), "db"),
            ),
            name="mix",
            output_dir=Path("out"),
        )
    )
    assert merge.request.output_dir == tmp_path / "out"
    assert all(s.directory.is_absolute() for s in merge.request.sources)


def test_blast_work_dir_avoids_spaces(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """路徑含空白時改用不含空白的暫存位置; 系統暫存也有空白就往後找; 全都不行要明講"""
    from src.utils import path_utils

    monkeypatch.setattr(path_utils, "is_windows", lambda: True)
    clean = tmp_path / "clean"
    clean.mkdir()
    spaced = tmp_path / "a b"
    spaced.mkdir()
    assert path_utils.blast_work_dir(clean) == clean
    monkeypatch.setattr(path_utils.tempfile, "gettempdir", lambda: str(clean))
    assert path_utils.blast_work_dir(spaced) == clean
    monkeypatch.setattr(path_utils.tempfile, "gettempdir", lambda: str(spaced))
    monkeypatch.setenv("PUBLIC", str(clean))
    assert path_utils.blast_work_dir(spaced) == clean
    for name in ("PUBLIC", "PROGRAMDATA"):
        monkeypatch.setenv(name, str(spaced))
    monkeypatch.setenv("SYSTEMDRIVE", str(spaced))
    with pytest.raises(OSError, match="空白"):
        path_utils.blast_work_dir(spaced)
    # 其他系統也一樣要避開空白 (官方 BLAST+ 2.17.0 在 Linux 的含空白 cwd 建庫會失敗, 容器實測):
    # 系統暫存資料夾優先, 它也有空白就用備用位置, 都不行要明講
    monkeypatch.setattr(path_utils, "is_windows", lambda: False)
    monkeypatch.setattr(path_utils, "_POSIX_WORK_DIRS", (str(spaced), str(clean)))
    assert path_utils.blast_work_dir(clean) == clean
    assert path_utils.blast_work_dir(spaced) == clean
    monkeypatch.setattr(path_utils.tempfile, "gettempdir", lambda: str(tmp_path))
    assert path_utils.blast_work_dir(spaced) == tmp_path
    monkeypatch.setattr(path_utils.tempfile, "gettempdir", lambda: str(spaced))
    monkeypatch.setattr(path_utils, "_POSIX_WORK_DIRS", (str(spaced),))
    with pytest.raises(OSError, match="空白"):
        path_utils.blast_work_dir(spaced)


@needs_blast
def test_merge_end_to_end_copies_and_creates_alias(tmp_path: Path, inputs: dict[str, Path]) -> None:
    for name, ids in (("db_a", ["MN1"]), ("db_b", ["MN2"])):
        build = _request(
            tmp_path,
            inputs,
            ids,
            title=name,
            output_dir=tmp_path / name,
            fasta=_fasta(tmp_path / f"{name}.fa", ids),
        )
        prepare_build(build).run()
    out = tmp_path / "merged"
    out.mkdir()
    request = MergeRequest(
        sources=(
            DatabaseSource(tmp_path / "db_a", "db_a"),
            DatabaseSource(tmp_path / "db_b", "db_b"),
        ),
        name="mix_ab",
        output_dir=out,
    )

    run = prepare_merge(request)
    assert run.summary.copy_files > 0 and run.summary.copy_bytes > 0
    assert run.summary.taxdb_copied_from == tmp_path / "db_a"
    result = run.run()

    assert result.selector == "(Combined) mix_ab"
    assert result.sequences == 2  # 兩個來源各一條, 來自別名檔的 NSEQ
    assert result.members == ("db_a", "db_b")
    assert "db_a" in result.alias_file.read_text() and "db_b" in result.alias_file.read_text()
    assert (out / "taxdb.btd").is_file() and (out / "db_b.nsq").is_file()
    # 與 NGS 頁的資料庫選單接得起來
    from src.ngs import scan_databases

    assert "(Combined) mix_ab" in scan_databases(out)


# ---------- 合併前的檢查 (不需要真的工具) ----------


def _fake_db(directory: Path, name: str, *, protein: bool = False, with_taxdb: bool = True) -> None:
    directory.mkdir(parents=True, exist_ok=True)
    kind = "p" if protein else "n"
    for ext in ("in", "sq", "hr"):
        (directory / f"{name}.{kind}{ext}").write_bytes(b"x" * 10)
    if with_taxdb:
        _fake_taxdb(directory)


def _merge_request(
    tmp_path: Path, sources: list[tuple[str, str]], name: str = "mix"
) -> MergeRequest:
    out = tmp_path / "out"
    out.mkdir(exist_ok=True)
    return MergeRequest(
        sources=tuple(DatabaseSource(tmp_path / folder, db) for folder, db in sources),
        name=name,
        output_dir=out,
    )


def test_prepare_merge_checks_each_source(tmp_path: Path, fake_tools: None) -> None:
    _fake_db(tmp_path / "a", "good")
    _fake_db(tmp_path / "b", "prot", protein=True)
    (tmp_path / "c").mkdir()
    (tmp_path / "c" / "partial.nin").write_bytes(b"x")  # 缺 .nsq
    request = _merge_request(
        tmp_path, [("a", "good"), ("b", "prot"), ("c", "partial"), ("a", "nothere")]
    )

    with pytest.raises(DatabasePreflightError) as error:
        prepare_merge(request)

    text = "\n".join(p.message for p in error.value.for_field("sources"))
    assert "prot 是蛋白質資料庫" in text
    assert "partial 缺少 .nsq" in text
    assert "找不到 BLAST 資料庫 nothere" in text
    assert "good 是" not in text  # 好的來源不會被誤報


def test_prepare_merge_names_must_be_unique_and_not_taken(tmp_path: Path, fake_tools: None) -> None:
    _fake_db(tmp_path / "a", "same")
    _fake_db(tmp_path / "b", "same", with_taxdb=False)
    with pytest.raises(DatabasePreflightError) as error:
        prepare_merge(_merge_request(tmp_path, [("a", "same"), ("b", "same")]))
    assert error.value.for_field("sources")[0].title == "來源名稱重複"

    _fake_db(tmp_path / "c", "other")
    with pytest.raises(DatabasePreflightError) as error:
        prepare_merge(_merge_request(tmp_path, [("a", "same"), ("c", "other")], name="same"))
    assert error.value.for_field("name")[0].title == "名稱與來源相同"


def test_prepare_merge_existing_alias_asks_but_real_database_is_never_overwritten(
    tmp_path: Path, fake_tools: None
) -> None:
    _fake_db(tmp_path / "a", "one")
    _fake_db(tmp_path / "b", "two", with_taxdb=False)
    request = _merge_request(tmp_path, [("a", "one"), ("b", "two")])
    (request.output_dir / "mix.nal").write_text("DBLIST one two\n")

    with pytest.raises(DatabasePreflightError) as error:
        prepare_merge(request)
    assert error.value.code == CODE_EXISTS

    allowed = MergeRequest(request.sources, "mix", request.output_dir, allow_overwrite=True)
    assert prepare_merge(allowed).summary.will_overwrite == ("mix.nal",)

    (request.output_dir / "mix.nin").write_bytes(b"x")  # 同名的是真資料庫: 即使允許也不覆蓋
    with pytest.raises(DatabasePreflightError) as error:
        prepare_merge(allowed)
    assert error.value.code == "taken"


def test_prepare_merge_summary_counts_copy_and_skips_same_folder(
    tmp_path: Path, fake_tools: None
) -> None:
    _fake_db(tmp_path / "a", "one")
    request = _merge_request(tmp_path, [("a", "one")])
    _fake_db(request.output_dir, "two")  # 已經在輸出資料夾 (連同 taxdb)
    request = MergeRequest(
        (DatabaseSource(tmp_path / "a", "one"), DatabaseSource(request.output_dir, "two")),
        "mix",
        request.output_dir,
    )

    summary = prepare_merge(request).summary

    one, two = summary.sources
    assert (one.needs_copy, two.needs_copy) == (True, False)
    assert summary.copy_files == 3  # one 的三個檔; two 與 taxdb 都已在輸出資料夾
    assert summary.copy_bytes == 30
    assert summary.taxdb_copied_from is None


def test_prepare_merge_requires_taxdb_somewhere(tmp_path: Path, fake_tools: None) -> None:
    _fake_db(tmp_path / "a", "one", with_taxdb=False)
    _fake_db(tmp_path / "b", "two", with_taxdb=False)
    with pytest.raises(DatabasePreflightError) as error:
        prepare_merge(_merge_request(tmp_path, [("a", "one"), ("b", "two")]))
    assert error.value.for_field("output")[0].title == "缺少 taxdb"


def test_prepare_merge_conflicting_file_in_output_is_reported(
    tmp_path: Path, fake_tools: None
) -> None:
    _fake_db(tmp_path / "a", "one")
    _fake_db(tmp_path / "b", "two", with_taxdb=False)
    request = _merge_request(tmp_path, [("a", "one"), ("b", "two")])
    (request.output_dir / "one.nsq").write_bytes(b"different content")

    with pytest.raises(DatabasePreflightError) as error:
        prepare_merge(request)
    assert error.value.for_field("sources")[0].items == ("one.nsq",)


def test_merge_failure_removes_files_it_copied(
    tmp_path: Path, fake_tools: None, monkeypatch: pytest.MonkeyPatch
) -> None:
    _fake_db(tmp_path / "a", "one")
    _fake_db(tmp_path / "b", "two", with_taxdb=False)
    request = _merge_request(tmp_path, [("a", "one"), ("b", "two")])
    (request.output_dir / "keep.txt").write_text("mine")
    run = prepare_merge(request)

    def boom(*_args: object, **_kwargs: object) -> None:
        raise subprocess.CalledProcessError(2, ["blastdb_aliastool"], "", "bad dblist\n")

    monkeypatch.setattr(blastdb, "run_command", boom)
    monkeypatch.setattr(blastdb, "tool_paths", lambda _s: {"blastdb_aliastool": Path("x")})
    with pytest.raises(DatabaseJobError) as error:
        run.run()

    assert "bad dblist" in str(error.value)
    assert "blastdb_aliastool" in str(error.value)
    assert [f.name for f in request.output_dir.iterdir()] == ["keep.txt"]  # 複製進來的都清掉


def test_merge_cancel_removes_copied_files(tmp_path: Path, fake_tools: None) -> None:
    _fake_db(tmp_path / "a", "one")
    _fake_db(tmp_path / "b", "two", with_taxdb=False)
    request = _merge_request(tmp_path, [("a", "one"), ("b", "two")])
    run = prepare_merge(request)
    cancel = threading.Event()

    def report(text: str, fraction: float | None = None) -> None:
        cancel.set()  # 複製第一個檔案時取消

    with pytest.raises(TaskCancelled):
        run.run(report, cancel)
    assert list(request.output_dir.iterdir()) == []


# ---------- 範例檔 (static/examples/database/) ----------


def _example_files(tmp_path: Path, newline: str) -> dict[str, Path]:
    """範例檔複製到暫存資料夾, 換行改成 newline ('\\n' 或 '\\r\\n'), 模擬使用者在不同系統存檔"""
    out: dict[str, Path] = {}
    for source in get_database_examples_dir().iterdir():
        text = source.read_bytes().decode("utf-8").replace("\r\n", "\n")
        target = tmp_path / source.name
        target.write_bytes(text.replace("\n", newline).encode("utf-8"))
        out[source.name] = target
    return out


@pytest.mark.parametrize("newline", ["\n", "\r\n"], ids=["LF", "CRLF"])
def test_example_files_are_consistent_and_readable_by_the_backend(
    tmp_path: Path, newline: str
) -> None:
    """範例檔自洽 (不依賴 D:\\ 的資料): FASTA 的每個 accession 都在節錄檔、對照表的編號都在 FASTA、LF 與 CRLF 都讀得了"""
    files = _example_files(tmp_path, newline)
    assert set(files) == {"example.fasta", "example.accession2taxid", "example_seq_table.tsv"}
    scan = blastdb.scan_fasta_ids(files["example.fasta"])
    table = read_sequence_table(files["example_seq_table.tsv"])
    assert scan.total == 8 and len(scan.single_ids) == 8, "FASTA 應有 8 條、編號不重複"
    assert not scan.multi_headers and not scan.empty_headers and not scan.duplicate_ids
    assert set(table.entries) == {"MyLab1", "MyLab2"} and not table.invalid
    assert set(table.entries) <= scan.single_ids, "對照表的編號都要在 FASTA 裡"
    assert all(v.isdigit() and int(v) > 0 for v in table.entries.values())

    accessions = frozenset(blastdb._strip_version(i) for i in scan.single_ids - set(table.entries))
    assert len(accessions) == 6
    found = blastdb.parse_accession2taxid(
        files["example.accession2taxid"], tmp_path / "map.txt", accessions
    )
    assert set(found) == accessions, "FASTA 的每個 accession 都要在節錄檔裡"

    # 節錄檔格式與 NCBI 的 nucl_gb.accession2taxid 相同: 標題列加四欄
    rows = files["example.accession2taxid"].read_text(encoding="utf-8").splitlines()
    assert rows[0].split("\t") == ["accession", "accession.version", "taxid", "gi"]
    assert all(len(r.split("\t")) == 4 for r in rows[1:]) and len(rows) == 7


def test_example_files_contain_no_unpublished_sequences() -> None:
    """範例只放公開序列 (標頭是 NCBI 的 accession) 與示意用的 MyLab; 實驗室未發表的 LiaoLab 不可進 repo"""
    for path in get_database_examples_dir().iterdir():
        assert "liaolab" not in path.read_text(encoding="utf-8").lower(), path.name


def test_prepare_merge_output_path_must_be_readable_by_blast_but_sources_need_not(
    tmp_path: Path, fake_tools: None, monkeypatch: pytest.MonkeyPatch
) -> None:
    """輸出資料夾是 blastdb_aliastool 開資料庫的地方 (Windows 中文路徑會失敗, 實測); 來源只用 Python 複製, 中文路徑沒問題"""
    monkeypatch.setattr("src.utils.path_utils.is_windows", lambda: True)
    _fake_db(tmp_path / "來源甲", "one")
    _fake_db(tmp_path / "來源乙", "two", with_taxdb=False)
    good = _merge_request(tmp_path, [("來源甲", "one"), ("來源乙", "two")])
    prepare_merge(good)  # 來源在中文資料夾: 通過
    bad_out = tmp_path / "輸出"
    bad_out.mkdir()
    with pytest.raises(DatabasePreflightError) as error:
        prepare_merge(dataclasses.replace(good, output_dir=bad_out))
    assert error.value.for_field("output")[0].title == "路徑含非英文字元"
