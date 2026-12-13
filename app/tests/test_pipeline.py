"""分析流程的回歸測試: 針對實際發生過、而且可能再發生的錯誤

這些測試會真的執行 cutadapt (由 uv 安裝在 venv 內), 不是模擬。
"""

import dataclasses
import importlib.util
from pathlib import Path
import random

import pandas as pd
import pytest

from src.ngs import (
    OUTPUT_FOLDERS,
    NGSConfig,
    NGSProcessor,
    Sample,
    SampleFiles,
    list_sequence_files,
    pair_samples,
)
from src.primers import COI_F1R1, MIFISH_U, PrimerSet
from src.sanger import (
    SANGER_BLAST_OUTFMT,
    SANGER_QUALITY_CUTOFF,
    SangerConfig,
    primer_found_note,
    run_sanger_analysis,
    trim_with_cutadapt,
)
from src.utils.path_utils import get_app_root
from src.utils.sequence_utils import reverse_complement
from src.utils.subprocess_utils import WORKER_THREADS
from src.utils.tools import resolve_tool


@pytest.fixture(scope="module")
def cutadapt() -> Path:
    return resolve_tool("cutadapt")[0]


def _random_dna(rng: random.Random, length: int) -> str:
    return "".join(rng.choice("ACGT") for _ in range(length))


def _write_fastq(path: Path, records: list[tuple[str, str, int]]) -> None:
    """records: (名稱, 序列, 品質分數) —— 整條 read 用同一個品質分數"""
    with path.open("w", newline="\n") as f:
        for name, seq, quality in records:
            f.write(f"@{name}\n{seq}\n+\n{chr(33 + quality) * len(seq)}\n")


def _read_fastq(path: Path) -> dict[str, str]:
    lines = path.read_text().splitlines()
    return {lines[i][1:].split()[0]: lines[i + 1] for i in range(0, len(lines), 4)}


def test_ngs_primer_trimming_drops_zero_length_reads(tmp_path: Path, cutadapt: Path) -> None:
    """primer dimer (兩條 primer 直接相連) 修剪後長度為 0, 必須被丟棄

    2026-12-11 的實際事故: 零長度 read 留在輸出中, usearch -fastq_mergepairs 以
    `assert failed: m_Qual != 0` 崩潰, 整批樣本無法分析。
    """
    config = NGSConfig()
    fwd, rev = config.primer_set.forward, config.primer_set.reverse
    rng = random.Random(0)
    insert = _random_dna(rng, 60)

    # Primer 都是 5'→3': R1 讀到的是 fwd + insert + rev 的反向互補; R2 是其反向互補
    amplicon = fwd + insert + reverse_complement(rev)
    dimer = fwd + reverse_complement(rev)
    samples_dir = tmp_path / "samples"
    samples_dir.mkdir()
    _write_fastq(samples_dir / "s_R1.fastq", [("good", amplicon, 40), ("dimer", dimer, 40)])
    _write_fastq(
        samples_dir / "s_R2.fastq",
        [("good", reverse_complement(amplicon), 40), ("dimer", reverse_complement(dimer), 40)],
    )

    folders = {name: tmp_path / "out" / name for name in OUTPUT_FOLDERS}
    for folder in folders.values():
        folder.mkdir(parents=True)
    (sample,) = pair_samples(list_sequence_files(samples_dir))
    files = SampleFiles.plan(sample, folders)
    processor = NGSProcessor(
        cutadapt_path=str(cutadapt),
        vsearch_path="",
        blastn_path="",
        database_path="",
        database_selector="",
        config=config,
        folders=folders,
    )
    processor._trim_primers(files)

    r1 = _read_fastq(files.trimmed_r1)
    r2 = _read_fastq(files.trimmed_r2)
    assert r1 == {"good": insert}
    assert r2 == {"good": reverse_complement(insert)}
    assert all(len(seq) > 0 for seq in [*r1.values(), *r2.values()])


@pytest.mark.parametrize("old_style", [False, True], ids=["5to3", "old-reverse-complement"])
def test_reverse_primer_entered_as_reverse_complement_stops_at_trimming(
    tmp_path: Path, cutadapt: Path, old_style: bool
) -> None:
    """反向 Primer 照 5.0 以前的填法填成反向互補: 不擋的話分析照樣跑完, 結果悄悄變少 (3CH 實測少一種物種)

    要在修剪這一步停下, 訊息要讓人想到「方向填反了」。
    """
    from src.ngs import PrimerOrientationError

    rng = random.Random(5)
    fwd, rev = MIFISH_U.forward, MIFISH_U.reverse
    pairs = []
    for i in range(20):
        insert = _random_dna(rng, 80)
        amplicon = fwd + insert + reverse_complement(rev)
        pairs.append((f"r{i}", amplicon, reverse_complement(amplicon)))
    samples_dir = tmp_path / "samples"
    samples_dir.mkdir()
    _write_fastq(samples_dir / "s_R1.fastq", [(n, r1, 40) for n, r1, _ in pairs])
    _write_fastq(samples_dir / "s_R2.fastq", [(n, r2, 40) for n, _, r2 in pairs])
    folders = {name: tmp_path / "out" / name for name in OUTPUT_FOLDERS}
    for folder in folders.values():
        folder.mkdir(parents=True)
    (sample,) = pair_samples(list_sequence_files(samples_dir))
    config = NGSConfig()
    config.primer_set = PrimerSet("x", fwd, reverse_complement(rev) if old_style else rev)
    processor = NGSProcessor(
        cutadapt_path=str(cutadapt),
        vsearch_path="",
        blastn_path="",
        database_path="",
        database_selector="",
        config=config,
        folders=folders,
    )
    files = SampleFiles.plan(sample, folders)
    if not old_style:
        processor._trim_primers(files)
        assert len(_read_fastq(files.trimmed_r2)) == 20
        return
    with pytest.raises(PrimerOrientationError, match=r"0／20 對.*反向互補.*5'→3'"):
        processor._trim_primers(files)


def test_sanger_cutadapt_trims_primer_in_both_orientations(tmp_path: Path, cutadapt: Path) -> None:
    """Sanger read 可能從任一端定序: 兩個方向的 read 尾端 primer 都要被切掉"""
    fwd, rev = MIFISH_U.forward, MIFISH_U.reverse
    rng = random.Random(1)
    insert = _random_dna(rng, 120)
    tail = _random_dna(rng, 25)

    # 正向定序: insert 之後接 rev primer 的反向互補; 反向定序: insert 的反向互補之後接 fwd 的反向互補
    forward_read = insert + reverse_complement(rev) + tail
    reverse_read = reverse_complement(insert) + reverse_complement(fwd) + tail

    input_fastq = tmp_path / "in.fastq"
    _write_fastq(input_fastq, [("fwd_read", forward_read, 40), ("rev_read", reverse_read, 40)])
    output_fastq = tmp_path / "out.fastq"
    trim_with_cutadapt(
        cutadapt,
        input_fastq,
        output_fastq,
        tmp_path / "report.json",
        MIFISH_U,
        SANGER_QUALITY_CUTOFF,
    )

    assert _read_fastq(output_fastq) == {
        "fwd_read": insert,
        "rev_read": reverse_complement(insert),
    }


def test_sanger_cutadapt_removes_both_primers_and_flanking_sequence(
    tmp_path: Path, cutadapt: Path
) -> None:
    """read 同時含兩端 primer、或 primer 前面還有序列時, 只留下 primer 之間的目標片段

    這兩種情況用 -b 會出錯 (實測): 前者殘留一個 primer, 後者整條 read 只剩開頭幾個鹼基。
    """
    fwd, rev = MIFISH_U.forward, MIFISH_U.reverse
    rng = random.Random(3)
    insert = _random_dna(rng, 120)
    head, tail = _random_dna(rng, 8), _random_dna(rng, 25)

    input_fastq = tmp_path / "in.fastq"
    _write_fastq(
        input_fastq,
        [
            ("both_primers", fwd + insert + reverse_complement(rev) + tail, 40),
            ("junk_before_primer", head + fwd + insert, 40),
            (
                "reverse_with_both",
                head + rev + reverse_complement(insert) + reverse_complement(fwd),
                40,
            ),
        ],
    )
    output_fastq = tmp_path / "out.fastq"
    trim_with_cutadapt(
        cutadapt,
        input_fastq,
        output_fastq,
        tmp_path / "report.json",
        MIFISH_U,
        SANGER_QUALITY_CUTOFF,
    )

    assert _read_fastq(output_fastq) == {
        "both_primers": insert,
        "junk_before_primer": insert,
        "reverse_with_both": reverse_complement(insert),
    }


def test_sanger_cutadapt_drops_all_low_quality_read(tmp_path: Path, cutadapt: Path) -> None:
    """整條品質都低於門檻的 read 修剪後為空, 不可以空序列的形式留到 BLAST"""
    rng = random.Random(2)
    input_fastq = tmp_path / "in.fastq"
    _write_fastq(
        input_fastq,
        [("bad", _random_dna(rng, 80), 10), ("good", _random_dna(rng, 80), 40)],
    )
    output_fastq = tmp_path / "out.fastq"
    trim_with_cutadapt(
        cutadapt,
        input_fastq,
        output_fastq,
        tmp_path / "report.json",
        MIFISH_U,
        SANGER_QUALITY_CUTOFF,
    )
    assert set(_read_fastq(output_fastq)) == {"good"}


def test_sanger_cutadapt_runs_in_a_single_process(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Sanger 的 cutadapt 固定單行程: 多核心模式少一個 worker 就永遠等下去 (原因見 trim_with_cutadapt)"""
    commands: list[list[str]] = []
    monkeypatch.setattr("src.sanger.run_command", commands.append)
    trim_with_cutadapt(
        tmp_path / "cutadapt",
        tmp_path / "in.fastq",
        tmp_path / "out.fastq",
        tmp_path / "report.json",
        MIFISH_U,
        SANGER_QUALITY_CUTOFF,
    )
    (command,) = commands
    assert command[command.index("--cores") + 1] == "1"


def test_sanger_primer_note_counts_reads_with_a_primer(tmp_path: Path, cutadapt: Path) -> None:
    """選錯 Primer 組合 (例如 COI 的庫配 12S 的 Primer) 程式擋不了, 只能把找到 Primer 的條數寫出來

    數字取自 cutadapt 報告的 read1_with_adapter; 一條都沒找到時才加一句請使用者確認, 不設比例門檻。
    """
    fwd, rev = MIFISH_U.forward, MIFISH_U.reverse
    rng = random.Random(4)
    insert = _random_dna(rng, 120)
    reads = [
        ("with_primer", fwd + insert + reverse_complement(rev), 40),
        ("no_primer", _random_dna(rng, 150), 40),
    ]
    input_fastq = tmp_path / "in.fastq"
    _write_fastq(input_fastq, reads)
    report = tmp_path / "report.json"
    trim_with_cutadapt(cutadapt, input_fastq, tmp_path / "o.fq", report, MIFISH_U, 30)
    assert primer_found_note(report, MIFISH_U) == "2 條序列中 1 條找到 Primer（MiFish-U）"
    # 拿 COI 的組合去修 12S 的序列: 一條都找不到
    trim_with_cutadapt(cutadapt, input_fastq, tmp_path / "o2.fq", report, COI_F1R1, 30)
    note = primer_found_note(report, COI_F1R1)
    assert note.startswith("2 條序列都沒有找到 Primer（COI F1/R1）")
    # 報告讀不到: 明講不知道, 不可寫成 0 條
    for broken in ("{}", '{"read_counts": {"input": 2}}', "not json"):
        report.write_text(broken, encoding="utf-8")
        note = primer_found_note(report, MIFISH_U)
        assert "不知道" in note and "0" not in note and "都沒有" not in note, broken


def _load_helper():
    path = get_app_root() / "scripts" / "make_blastndb_helper.py"
    spec = importlib.util.spec_from_file_location("make_blastndb_helper", path)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_makeblastdb_helper_scans_headers(tmp_path: Path) -> None:
    """MitoFish 式標頭 (多個 accession 以 ; 連接) 與過長的單一 ID 要在建庫前就被找出來

    實際事故: 152 字元的多重 accession 標頭讓 makeblastdb 在載入 taxid 對照表十幾分鐘後才失敗,
    而且當時錯誤原因沒有進到 log。
    """
    helper = _load_helper()
    long_multi = ";".join(f"OM9343{i:02d}" for i in range(17))
    long_single = "X" * (helper.MAX_LOCAL_ID_LENGTH + 1)
    fasta = tmp_path / "db.fa"
    fasta.write_text(
        f">MN473720\nACGT\n>KF929850.1;HQ987855\nACGT\n>{long_multi}\nACGT\n>{long_single}\nACGT\n"
    )

    scan = helper.scan_fasta_ids(fasta)

    assert (scan.total, scan.multi_headers, scan.too_long) == (4, 2, 1)
    assert scan.first_too_long == long_single
    assert scan.single_ids == {"MN473720", long_single}
    # 多重標頭涉及的 accession 以不含版本號的形式收集, 才對得上 accession2taxid 的第一欄
    assert {"KF929850", "HQ987855", "OM934300", "OM934316"} <= scan.multi_accessions


def test_makeblastdb_helper_normalizes_multi_accession_headers(tmp_path: Path) -> None:
    helper = _load_helper()
    fasta = tmp_path / "db.fa"
    fasta.write_text(
        ">SINGLE1\nAAAA\n"
        ">A1;A2\nCCCC\n"  # 同一物種
        ">B1;B2;B3\nGGGG\nGGGG\n"  # 跨兩個物種, 第一個沒有 taxid
        ">SINGLE1;C2\nTTTT\n"  # 第一個 accession 已被別的序列使用
        ">D1;D2\nACGT\n"  # 全部查不到
    )
    taxids = {"A1": "10", "A2": "10", "B2": "20", "B3": "30", "C2": "40"}
    out = tmp_path / "normalized.fa"

    result = helper.normalize_multi_accession_fasta(fasta, out, taxids, frozenset({"SINGLE1"}))

    assert out.read_text().splitlines() == [
        ">SINGLE1",
        "AAAA",
        ">A1",
        "CCCC",
        ">B2",
        "GGGG",
        "GGGG",
        ">C2",
        "TTTT",
        ">D1",
        "ACGT",
    ]
    assert (result.normalized, result.not_first, result.unmapped) == (4, 2, 1)
    # 只有真正跨多個 taxid 的才進清單
    assert [(r.representative, r.accessions, r.taxids) for r in result.multi_taxid] == [
        ("B2", ("B1", "B2", "B3"), ("", "20", "30"))
    ]


def test_makeblastdb_helper_multi_taxid_report(tmp_path: Path) -> None:
    import struct

    helper = _load_helper()
    # 依 NCBI taxdb 的格式做一份只有兩筆的 taxdb
    names = {20: "Aus bus\tcommon\tfishes\tEukaryota", 30: "Cus dus\tcommon\tfishes\tEukaryota"}
    data, index = b"", struct.pack(">II4i", 0x8739, len(names), 0, 0, 0, 0)
    for taxid, text in names.items():
        index += struct.pack(">ii", taxid, len(data))
        data += text.encode()
    (tmp_path / "taxdb.bti").write_bytes(index)
    (tmp_path / "taxdb.btd").write_bytes(data)

    found = helper.read_taxdb_names(tmp_path, {"20", "30", "999"})
    assert found == {"20": "Aus bus", "30": "Cus dus"}

    record = helper.MultiTaxidRecord("B2", ("B1", "B2", "B3"), ("", "20", "30"))
    report = tmp_path / "multi.tsv"
    helper.write_multi_taxid_report(report, (record,), found)
    rows = [line.split("\t") for line in report.read_text(encoding="utf-8-sig").splitlines()]
    assert rows[1] == [
        "B2",
        "Aus bus (20)",
        "2",
        "B1;B2;B3",
        "查不到 taxid; Aus bus (20); Cus dus (30)",
    ]
    # taxdb 不存在時不可讓建庫失敗, 只是沒有名稱
    assert helper.read_taxdb_names(tmp_path / "nope", {"20"}) == {}


def _capture_vsearch_commands(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> list[list[str]]:
    """執行 NGSProcessor 呼叫 vsearch 的步驟但不真的執行, 回傳它組出來的指令"""
    from src import ngs

    commands: list[list[str]] = []
    monkeypatch.setattr(ngs, "run_command", lambda cmd, **_kwargs: commands.append(list(cmd)))
    monkeypatch.setattr(
        ngs.NGSProcessor, "_require_output", staticmethod(lambda _path, _what: None)
    )
    monkeypatch.setattr(
        ngs, "read_otu_table", lambda _path: pd.DataFrame({"OTU": ["Zotu1"], "Reads": [1]})
    )
    folders = {name: tmp_path / name for name in ngs.OUTPUT_FOLDERS}
    sample = ngs.Sample("s", tmp_path / "s_R1.fastq", tmp_path / "s_R2.fastq")
    files = ngs.SampleFiles.plan(sample, folders)
    processor = ngs.NGSProcessor(
        cutadapt_path="cutadapt",
        vsearch_path="vsearch",
        blastn_path="",
        database_path="",
        database_selector="",
        config=ngs.NGSConfig(),
        folders=folders,
    )
    processor._merge_pairs(files)
    processor._create_otu(files)
    processor._create_otu_table(files)
    return commands


def test_vsearch_denoising_reads_abundance(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """去噪與嵌合體偵測都必須帶 --sizein

    實測: 少了 --sizein, vsearch 把每條 unique 序列的豐度當成 1, 嵌合體一個都抓不到,
    而且指令本身不會報錯。
    """
    commands = _capture_vsearch_commands(monkeypatch, tmp_path)
    unoise = next(cmd for cmd in commands if "--cluster_unoise" in cmd)
    uchime = next(cmd for cmd in commands if "--uchime3_denovo" in cmd)
    assert "--sizein" in unoise
    assert "--sizeout" in unoise
    assert "--sizein" in uchime


def test_vsearch_merge_does_not_truncate_at_first_low_quality_base(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """合併不可加 --fastq_truncqual: 它在第一個低品質鹼基就截斷, 與 usearch 的截尾不同

    實測 3CH 樣本加上後少合併 6.5% 的 read。
    """
    commands = _capture_vsearch_commands(monkeypatch, tmp_path)
    merge = next(cmd for cmd in commands if "--fastq_mergepairs" in cmd)
    assert "--fastq_truncqual" not in merge
    assert "--fastq_allowmergestagger" in merge


def test_vsearch_otu_table_also_writes_map_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """OTU 表格與 read → ZOTU 對照表都要輸出"""
    commands = _capture_vsearch_commands(monkeypatch, tmp_path)
    otutab = next(cmd for cmd in commands if "--usearch_global" in cmd)
    assert otutab[otutab.index("--otutabout") + 1].endswith("_ZOTU.fasta_table.txt")
    assert otutab[otutab.index("--userout") + 1].endswith("_ZOTU.fasta_map.txt")


def test_ngs_primer_trimming_accepts_gzipped_input(tmp_path: Path, cutadapt: Path) -> None:
    """.fastq.gz 的樣本可以直接分析 (只有修剪這一步讀原始檔, 輸出一律是未壓縮的 fastq)"""
    import gzip

    config = NGSConfig()
    rng = random.Random(4)
    insert = _random_dna(rng, 60)
    amplicon = config.primer_set.forward + insert + reverse_complement(config.primer_set.reverse)
    samples_dir = tmp_path / "samples"
    samples_dir.mkdir()
    for mate, seq in (("R1", amplicon), ("R2", reverse_complement(amplicon))):
        plain = tmp_path / f"{mate}.fastq"
        _write_fastq(plain, [("read", seq, 40)])
        with gzip.open(samples_dir / f"site.1_{mate}.fastq.gz", "wb") as f:
            f.write(plain.read_bytes())

    folders = {name: tmp_path / "out" / name for name in OUTPUT_FOLDERS}
    for folder in folders.values():
        folder.mkdir(parents=True)
    (sample,) = pair_samples(list_sequence_files(samples_dir))
    files = SampleFiles.plan(sample, folders)
    processor = NGSProcessor(
        cutadapt_path=str(cutadapt),
        vsearch_path="",
        blastn_path="",
        database_path="",
        database_selector="",
        config=config,
        folders=folders,
    )
    processor._trim_primers(files)

    assert sample.name == "site.1"
    assert files.trimmed_r1.read_bytes()[:1] == b"@"  # 未壓縮
    assert _read_fastq(files.trimmed_r1) == {"read": insert}


def test_ngs_otu_table_with_header_only_counts_as_empty(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """沒有任何 read 對應到 ZOTU 時 vsearch 仍會寫出只有標題列的表格 (實測 10 bytes)

    只看檔案大小會放行, 之後整理結果時才以看不懂的錯誤失敗; 應該在這一步就判定為「沒有結果」。
    """
    from src import ngs

    folders = {name: tmp_path / name for name in ngs.OUTPUT_FOLDERS}
    for folder in folders.values():
        folder.mkdir()
    sample = ngs.Sample("s", tmp_path / "s_R1.fastq", tmp_path / "s_R2.fastq")
    files = ngs.SampleFiles.plan(sample, folders)
    monkeypatch.setattr(
        ngs, "run_command", lambda _cmd, **_kwargs: files.otu_table.write_text("#OTU ID\ts\n")
    )
    processor = ngs.NGSProcessor("", "vsearch", "", "", "", ngs.NGSConfig(), folders)
    with pytest.raises(ngs.EmptyResultError):
        processor._create_otu_table(files)


def test_makeblastdb_helper_filters_taxid_map_to_fasta_accessions(tmp_path: Path) -> None:
    """taxid 對照表只留 FASTA 用得到的 accession (含帶版本號與 gb|...| 形式的 ID), 並直接讀 .gz"""
    import gzip

    helper = _load_helper()
    fasta = tmp_path / "db.fa"
    fasta.write_text(">MN1\nAC\n>GU2.3\nAC\n>gb|KF3.1|\nAC\n>A1;A2\nAC\n>NOPE9\nAC\n")
    mapping = tmp_path / "nucl_gb.accession2taxid.gz"
    rows = [
        "accession\taccession.version\ttaxid\tgi",
        "MN1\tMN1.1\t10\t1",
        "XX0\tXX0.1\t99\t2",  # FASTA 沒有, 不應寫出
        "GU2\tGU2.3\t20\t3",
        "KF3\tKF3.1\t30\t4",
        "A2\tA2.1\t40\t5",
    ]
    with gzip.open(mapping, "wt", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(rows) + "\n")

    scan = helper.scan_fasta_ids(fasta)
    assert {"MN1", "GU2", "KF3", "A1", "A2", "NOPE9"} <= scan.accessions
    out = tmp_path / "map.txt"
    found = helper.parse_accession2taxid(mapping, out, scan.accessions)

    assert found == {"MN1": "10", "GU2": "20", "KF3": "30", "A2": "40"}
    assert out.read_text().splitlines() == ["MN1.1 10", "GU2.3 20", "KF3.1 30", "A2.1 40"]


# --- Primer 組合重構前後, 送給 cutadapt 的參數必須逐字相同 ---
# 下面三條指令是重構前 (commit 151773c) 的程式實際組出來的 (run_command 換成記錄後擷取),
# 只把執行檔與檔名換成固定字串。MiFish-U 從「反向存反向互補」改成「兩條都存 5'→3'」, 結果不可變。
BEFORE_NGS = [
    "CUTADAPT", "--cores", str(WORKER_THREADS),
    "-a", "GTCGGTAAAACTCGTGCCAGC...CAAACTGGGATTAGATACCCCACTATG",
    "-A", "CATAGTGGGGTATCTAATCCCAGTTTG...GCTGGCACGAGTTTTACCGAC",
    "--discard-untrimmed", "--minimum-length", "1", "--json", "REPORT",
    "-o", "o1.fq", "-p", "o2.fq", "R1.fq", "R2.fq",
]  # fmt: skip
SANGER_TAIL = [
    "--times", "2", "-q", "30,30", "--minimum-length", "1", "--json", "rep.json",
    "-o", "out.fq", "in.fq",
]  # fmt: skip
BEFORE_SANGER = {
    "Teleostei-12S": [
        "CUTADAPT", "--cores", "1",
        "-g", "GTCGGTAAAACTCGTGCCAGC", "-a", "GCTGGCACGAGTTTTACCGAC",
        "-g", "CATAGTGGGGTATCTAATCCCAGTTTG", "-a", "CAAACTGGGATTAGATACCCCACTATG",
        *SANGER_TAIL,
    ],
    "Teleostei-COI": [
        "CUTADAPT", "--cores", "1",
        "-g", "TCAACCAACCACAAAGACATTGGCAC", "-a", "GTGCCAATGTCTTTGTGGTTGGTTGA",
        "-g", "TAGACTTCTGGGTGGCCAAAGAATCA", "-a", "TGATTCTTTGGCCACCCAGAAGTCTA",
        *SANGER_TAIL,
    ],
}  # fmt: skip


def _ngs_trim_command(
    primer_set: PrimerSet, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> list[str]:
    commands: list[list[str]] = []
    monkeypatch.setattr("src.ngs.run_command", lambda cmd, **_k: commands.append(list(cmd)))
    config = NGSConfig()
    config.primer_set = primer_set
    processor = NGSProcessor(
        cutadapt_path="CUTADAPT",
        vsearch_path="",
        blastn_path="",
        database_path="",
        database_selector="",
        config=config,
        folders={},
    )
    monkeypatch.setattr(processor, "_log_trimming_counts", lambda *_a: None)
    monkeypatch.setattr(processor, "_require_output", lambda *_a: None)
    folders = {name: tmp_path / name for name in OUTPUT_FOLDERS}
    files = dataclasses.replace(
        SampleFiles.plan(Sample("S", Path("R1.fq"), Path("R2.fq")), folders),
        trimmed_r1=Path("o1.fq"),
        trimmed_r2=Path("o2.fq"),
    )
    processor._trim_primers(files)
    (command,) = commands
    command[command.index("--json") + 1] = "REPORT"
    return command


def test_mifish_ngs_cutadapt_command_is_unchanged_by_the_primer_refactor(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    assert _ngs_trim_command(MIFISH_U, tmp_path, monkeypatch) == BEFORE_NGS


def test_saved_custom_copy_of_mifish_gives_the_same_ngs_command(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """使用者照訂購方向把 MiFish-U 存成自訂組合: 指令與內建的相同 (方向只在一處轉換)"""
    copy = PrimerSet("我的 MiFish", MIFISH_U.forward, MIFISH_U.reverse)
    assert _ngs_trim_command(copy, tmp_path, monkeypatch) == BEFORE_NGS


def _sanger_trim_command(
    primer_set: PrimerSet, quality: int, monkeypatch: pytest.MonkeyPatch
) -> list[str]:
    commands: list[list[str]] = []
    monkeypatch.setattr("src.sanger.run_command", lambda cmd, **_k: commands.append(list(cmd)))
    trim_with_cutadapt(
        Path("CUTADAPT"), Path("in.fq"), Path("out.fq"), Path("rep.json"), primer_set, quality
    )
    (command,) = commands
    return command


# 5.0 以前選單名稱 → 它決定的組合 (現在改成自己選組合; 選同一個組合, 指令必須逐字相同)
BEFORE_SANGER_SETS = {"Teleostei-12S": MIFISH_U, "Teleostei-COI": COI_F1R1}


@pytest.mark.parametrize("key", sorted(BEFORE_SANGER))
def test_sanger_cutadapt_command_is_unchanged_by_the_primer_refactor(
    key: str, monkeypatch: pytest.MonkeyPatch
) -> None:
    """預設門檻 (SangerConfig 的預設值) 加上同一個組合: 與 Primer 由資料庫決定時逐字相同"""
    default = SangerConfig()
    assert default.primer_set is MIFISH_U and default.quality_cutoff == 30
    command = _sanger_trim_command(BEFORE_SANGER_SETS[key], default.quality_cutoff, monkeypatch)
    assert command == BEFORE_SANGER[key]


def test_sanger_quality_cutoff_only_changes_the_q_option(monkeypatch: pytest.MonkeyPatch) -> None:
    command = _sanger_trim_command(MIFISH_U, 20, monkeypatch)
    expected = list(BEFORE_SANGER["Teleostei-12S"])
    expected[expected.index("30,30")] = "20,20"
    assert command == expected


# 5.0 改成自己選 BLAST 資料庫之前 (commit 621e487) 的 blastn 指令, 執行檔與檔名換成固定字串;
# -db 只給名稱、靠 cwd 找資料庫 (路徑有空白時給完整路徑會被拆成兩個資料庫)
BEFORE_SANGER_BLAST = [
    "BLASTN", "-query", "q.fasta", "-out", "o.txt", "-db", "12S_Osteichthyes_db",
    "-outfmt", "6 qseqid pident qcovs sscinames sacc qlen",
    "-max_target_seqs", "1", "-num_threads", str(WORKER_THREADS),
]  # fmt: skip


@pytest.mark.parametrize("selector", ["12S_Osteichthyes_db", "(Combined) 12S_Osteichthyes_db"])
def test_sanger_blastn_command_is_unchanged_by_the_database_folder_change(
    selector: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """選法改成「資料夾 + 下拉」後, 送給 blastn 的指令與 cwd 不變 (合併型資料庫的前綴不可帶進 -db)"""
    assert BEFORE_SANGER_BLAST[BEFORE_SANGER_BLAST.index("-outfmt") + 1] == SANGER_BLAST_OUTFMT
    calls: list[tuple[list[str], Path]] = []
    monkeypatch.setattr("src.sanger.run_command", lambda cmd, cwd: calls.append((list(cmd), cwd)))
    monkeypatch.setattr("src.sanger.merge_ab1_to_fastq", lambda _files, _fastq: None)
    monkeypatch.setattr("src.sanger.trim_with_cutadapt", lambda *_a: None)
    monkeypatch.setattr("src.sanger.primer_found_note", lambda *_a: "")
    monkeypatch.setattr(
        "src.sanger.convert_fastq_to_fasta", lambda _q, fasta: fasta.write_text(">A\nACGT\n")
    )
    db_dir = tmp_path / "db with space"
    prefix = tmp_path / "out"
    with pytest.raises(FileNotFoundError):  # blastn 是假的, 沒有輸出檔; 只看送出的指令
        run_sanger_analysis(
            [Path("A.ab1")],
            SangerConfig(),
            db_dir,
            selector,
            prefix,
            {"cutadapt": Path("CUTADAPT"), "blastn": Path("BLASTN")},
        )
    ((command, cwd),) = calls
    command[command.index("-query") + 1] = "q.fasta"
    command[command.index("-out") + 1] = "o.txt"
    assert command == BEFORE_SANGER_BLAST
    assert cwd == db_dir
