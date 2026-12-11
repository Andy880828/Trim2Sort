"""分析流程的回歸測試: 針對實際發生過、而且可能再發生的錯誤

這些測試會真的執行 cutadapt (由 uv 安裝在 venv 內), 不是模擬。
"""

import importlib.util
from pathlib import Path
import random

import pytest

from src.ngs import (
    OUTPUT_FOLDERS,
    NGSConfig,
    NGSProcessor,
    SampleFiles,
    list_sequence_files,
    pair_samples,
)
from src.sanger import read_primers, trim_with_cutadapt
from src.utils.path_utils import get_primer_path, get_project_root
from src.utils.sequence_utils import reverse_complement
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
    fwd, rev = config.forward_primer, config.reverse_primer
    rng = random.Random(0)
    insert = _random_dna(rng, 60)

    # R1 讀到的是 fwd + insert + rev; R2 是其反向互補
    amplicon = fwd + insert + rev
    dimer = fwd + rev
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


def test_sanger_cutadapt_trims_primer_in_both_orientations(tmp_path: Path, cutadapt: Path) -> None:
    """Sanger read 可能從任一端定序: 兩個方向的 read 尾端 primer 都要被切掉"""
    primer_path = get_primer_path("MiFish.fa")
    fwd, rev = read_primers(primer_path)
    rng = random.Random(1)
    insert = _random_dna(rng, 120)
    tail = _random_dna(rng, 25)

    # 正向定序: insert 之後接 rev primer 的反向互補; 反向定序: insert 的反向互補之後接 fwd 的反向互補
    forward_read = insert + reverse_complement(rev) + tail
    reverse_read = reverse_complement(insert) + reverse_complement(fwd) + tail

    input_fastq = tmp_path / "in.fastq"
    _write_fastq(input_fastq, [("fwd_read", forward_read, 40), ("rev_read", reverse_read, 40)])
    output_fastq = tmp_path / "out.fastq"
    trim_with_cutadapt(cutadapt, input_fastq, output_fastq, tmp_path / "report.json", primer_path)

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
    primer_path = get_primer_path("MiFish.fa")
    fwd, rev = read_primers(primer_path)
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
    trim_with_cutadapt(cutadapt, input_fastq, output_fastq, tmp_path / "report.json", primer_path)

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
        cutadapt, input_fastq, output_fastq, tmp_path / "report.json", get_primer_path("MiFish.fa")
    )
    assert set(_read_fastq(output_fastq)) == {"good"}


def _load_helper():
    path = get_project_root() / "scripts" / "make_blastndb_helper.py"
    spec = importlib.util.spec_from_file_location("make_blastndb_helper", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_makeblastdb_helper_flags_ids_makeblastdb_rejects(tmp_path: Path) -> None:
    """MitoFish 式標頭 (多個 accession 以 ; 連接) 要在建庫前就被找出來

    實際事故: 這種標頭讓 makeblastdb 在載入 taxid 對照表十幾分鐘後才失敗,
    而且當時錯誤原因沒有進到 log。
    """
    helper = _load_helper()
    long_id = ";".join(f"OM9343{i:02d}" for i in range(17))
    fasta = tmp_path / "db.fa"
    fasta.write_text(f">MN473720\nACGT\n>KF929850;HQ987855\nACGT\n>{long_id}\nACGT\n")

    total, too_long, multi_accession, first_too_long = helper.scan_fasta_ids(fasta)

    assert (total, too_long, multi_accession) == (3, 1, 2)
    assert first_too_long == long_id
    assert len(long_id) > helper.MAX_LOCAL_ID_LENGTH


def test_sanger_cutadapt_rejects_empty_primer_file(tmp_path: Path, cutadapt: Path) -> None:
    """primer 檔是空的時候不可照常執行: cutadapt 不會報錯, 序列會帶著 primer 進 BLAST"""
    empty = tmp_path / "empty.fa"
    empty.write_text("")
    input_fastq = tmp_path / "in.fastq"
    _write_fastq(input_fastq, [("r", "ACGT" * 20, 40)])
    with pytest.raises(ValueError, match="沒有任何序列"):
        trim_with_cutadapt(
            cutadapt, input_fastq, tmp_path / "out.fastq", tmp_path / "r.json", empty
        )


def _capture_vsearch_commands(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> list[list[str]]:
    """執行 NGSProcessor 呼叫 vsearch 的步驟但不真的執行, 回傳它組出來的指令"""
    from src import ngs

    commands: list[list[str]] = []
    monkeypatch.setattr(ngs, "run_command", lambda cmd, **_kwargs: commands.append(list(cmd)))
    monkeypatch.setattr(
        ngs.NGSProcessor, "_require_output", staticmethod(lambda _path, _what: None)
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
