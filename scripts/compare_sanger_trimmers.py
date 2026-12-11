"""Sanger 修剪方法比對: Trimmomatic (舊) vs cutadapt (新)

Compare the legacy Trimmomatic trimming with the new cutadapt trimming on the same ab1 files.

拿同一批 ab1 分別用兩種方法修剪, 比較每條序列修剪後的長度與 BLAST 結果,
用來決定是否可以移除 Trimmomatic (與 Java 相依)。兩種修剪都直接呼叫 src/sanger.py
裡正式流程使用的函式, 不是另外抄一份指令。

用法 / Usage:
    uv run python scripts/compare_sanger_trimmers.py --samples <ab1 資料夾> --primer MiFish.fa --output <輸出資料夾>
    加上 --db-dir <資料庫資料夾> --db-name <資料庫名稱> 會連 BLAST 結果一起比較

輸出 / Outputs (位於 --output):
    comparison.csv   每條序列一列: 兩種方法的長度、序列是否相同、BLAST 最佳比對
    summary.txt      總結數字 (畫面上也會印出)
"""

import argparse
import csv
from dataclasses import dataclass
from pathlib import Path
import sys

from Bio import SeqIO

_project_root = Path(__file__).resolve().parent.parent
if str(_project_root) not in sys.path:
    sys.path.insert(0, str(_project_root))

from src.sanger import (  # noqa: E402
    SANGER_BLAST_COLUMNS,
    convert_fastq_to_fasta,
    get_sanger_tools,
    merge_ab1_to_fastq,
    run_sanger_blast,
    trim_with_cutadapt,
    trim_with_trimmomatic,
)
from src.utils.logger_utils import get_logger, init_logger  # noqa: E402
from src.utils.path_utils import get_primer_path  # noqa: E402
from src.utils.tools import check_tools, format_problems, tool_paths  # noqa: E402

logger = get_logger("compare_sanger_trimmers")

METHODS = ("trimmomatic", "cutadapt")


@dataclass(frozen=True)
class BlastHit:
    """單一序列的 BLAST 最佳比對"""

    identity: str
    coverage: str
    species: str
    accession: str


def read_sequences(fastq: Path) -> dict[str, str]:
    """讀取 FASTQ, 回傳 {序列名稱: 序列}"""
    return {record.id: str(record.seq) for record in SeqIO.parse(fastq, "fastq")}


def read_blast(blast_txt: Path) -> dict[str, BlastHit]:
    """讀取 BLAST 表格輸出, 每條序列只保留第一筆 (最佳比對)"""
    hits: dict[str, BlastHit] = {}
    columns = {name: index for index, name in enumerate(SANGER_BLAST_COLUMNS)}
    for line in blast_txt.read_text(encoding="utf-8", errors="replace").splitlines():
        parts = line.split("\t")
        if len(parts) < len(SANGER_BLAST_COLUMNS) or parts[0] in hits:
            continue
        hits[parts[columns["No"]]] = BlastHit(
            identity=parts[columns["Identity"]],
            coverage=parts[columns["Coverage"]],
            species=parts[columns["Scientific_name"]],
            accession=parts[columns["Accession_number"]],
        )
    return hits


def relation(old: str | None, new: str | None) -> str:
    """描述兩種方法修剪結果的關係"""
    if old is None and new is None:
        return "兩者皆丟棄"
    if old is None:
        return "僅 cutadapt 保留"
    if new is None:
        return "僅 Trimmomatic 保留"
    if old == new:
        return "完全相同"
    if new in old:
        return "cutadapt 較短 (為 Trimmomatic 結果的一部分)"
    if old in new:
        return "cutadapt 較長 (包含 Trimmomatic 結果)"
    return "部分重疊或不同"


def blast_relation(old: BlastHit | None, new: BlastHit | None) -> str:
    """描述兩種方法 BLAST 結果的關係"""
    if old is None and new is None:
        return "兩者皆無比對"
    if old is None:
        return "僅 cutadapt 有比對"
    if new is None:
        return "僅 Trimmomatic 有比對"
    if old.species == new.species:
        return "物種相同"
    return "物種不同"


def parse_args() -> argparse.Namespace:
    """解析命令列參數"""
    parser = argparse.ArgumentParser(description="比較 Trimmomatic 與 cutadapt 的 Sanger 修剪結果")
    parser.add_argument("--samples", required=True, help="含 .ab1 檔的資料夾")
    parser.add_argument(
        "--primer", required=True, help="static/primers/ 內的 primer 檔名, 例如 MiFish.fa"
    )
    parser.add_argument("--output", required=True, help="輸出資料夾")
    parser.add_argument("--db-dir", help="BLAST 資料庫資料夾 (省略則不比較 BLAST)")
    parser.add_argument("--db-name", help="BLAST 資料庫名稱")
    return parser.parse_args()


def main() -> int:
    """主函式

    Returns:
        int: 0 表示比對完成, 1 表示無法執行 / 0 if the comparison ran, 1 otherwise.
    """
    args = parse_args()
    init_logger(level="INFO")

    samples_dir = Path(args.samples)
    output_dir = Path(args.output)
    primer_path = get_primer_path(args.primer)
    with_blast = bool(args.db_dir and args.db_name)
    if bool(args.db_dir) != bool(args.db_name):
        logger.error("--db-dir 與 --db-name 必須同時提供")
        return 1
    if not primer_path.is_file():
        logger.error(f"找不到 primer 檔: {primer_path}")
        return 1

    ab1_files = sorted(samples_dir.glob("*.ab1"))
    if not ab1_files:
        logger.error(f"資料夾內沒有 .ab1 檔: {samples_dir}")
        return 1

    # 兩種方法都要跑, 所以兩邊需要的工具都要齊全
    tool_names = sorted({name for method in METHODS for name in get_sanger_tools(method)})
    statuses = check_tools(tool_names)
    problems = format_problems(statuses)
    if problems:
        logger.error(problems)
        return 1
    tools = tool_paths(statuses)

    output_dir.mkdir(parents=True, exist_ok=True)
    merged_fastq = output_dir / "merged.fastq"
    merge_ab1_to_fastq(ab1_files, merged_fastq)
    raw = read_sequences(merged_fastq)
    logger.info(f"共 {len(ab1_files)} 個 ab1 檔, {len(raw)} 條序列")

    trimmed_fastq = {method: output_dir / f"{method}_trimmed.fastq" for method in METHODS}
    trim_with_trimmomatic(
        tools["java"],
        merged_fastq,
        trimmed_fastq["trimmomatic"],
        output_dir / "trimmomatic_trimlog.log",
        primer_path,
    )
    trim_with_cutadapt(
        tools["cutadapt"],
        merged_fastq,
        trimmed_fastq["cutadapt"],
        output_dir / "cutadapt_report.json",
        primer_path,
    )
    trimmed = {method: read_sequences(trimmed_fastq[method]) for method in METHODS}

    hits: dict[str, dict[str, BlastHit]] = {method: {} for method in METHODS}
    if with_blast:
        for method in METHODS:
            fasta = output_dir / f"{method}_trimmed.fasta"
            blast_txt = output_dir / f"{method}_blasted.txt"
            convert_fastq_to_fasta(trimmed_fastq[method], fasta)
            run_sanger_blast(tools["blastn"], fasta, blast_txt, Path(args.db_dir), args.db_name)
            hits[method] = read_blast(blast_txt)

    rows: list[dict[str, str | int]] = []
    diffs: list[int] = []
    for name, raw_seq in raw.items():
        old_seq = trimmed["trimmomatic"].get(name)
        new_seq = trimmed["cutadapt"].get(name)
        old_hit = hits["trimmomatic"].get(name)
        new_hit = hits["cutadapt"].get(name)
        if old_seq is not None and new_seq is not None:
            diffs.append(len(new_seq) - len(old_seq))
        row: dict[str, str | int] = {
            "序列": name,
            "原始長度": len(raw_seq),
            # 被丟棄的 read 留空白, 不寫 0 —— 0 會被誤讀成「修剪後剩 0 bp」
            "Trimmomatic 長度": "" if old_seq is None else len(old_seq),
            "cutadapt 長度": "" if new_seq is None else len(new_seq),
            "長度差 (cutadapt - Trimmomatic)": ""
            if old_seq is None or new_seq is None
            else len(new_seq) - len(old_seq),
            "修剪結果": relation(old_seq, new_seq),
        }
        if with_blast:
            row |= {
                "Trimmomatic 物種": old_hit.species if old_hit else "",
                "Trimmomatic Identity": old_hit.identity if old_hit else "",
                "Trimmomatic Coverage": old_hit.coverage if old_hit else "",
                "cutadapt 物種": new_hit.species if new_hit else "",
                "cutadapt Identity": new_hit.identity if new_hit else "",
                "cutadapt Coverage": new_hit.coverage if new_hit else "",
                "BLAST 結果": blast_relation(old_hit, new_hit),
            }
        rows.append(row)

    csv_path = output_dir / "comparison.csv"
    # utf-8-sig: 讓 Excel 直接開啟時中文欄名不會變亂碼
    with csv_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0]))
        writer.writeheader()
        writer.writerows(rows)

    def tally(key: str) -> dict[str, int]:
        counts: dict[str, int] = {}
        for row in rows:
            counts[str(row[key])] = counts.get(str(row[key]), 0) + 1
        return dict(sorted(counts.items(), key=lambda item: -item[1]))

    summary = [
        f"ab1 檔數: {len(ab1_files)}   序列數: {len(raw)}   primer: {args.primer}",
        f"Trimmomatic 保留: {len(trimmed['trimmomatic'])}   cutadapt 保留: {len(trimmed['cutadapt'])}",
        "",
        "[修剪結果]",
        *(f"  {label}: {count}" for label, count in tally("修剪結果").items()),
    ]
    if diffs:
        summary += [
            "",
            f"[兩者皆保留的 {len(diffs)} 條序列的長度差 (cutadapt - Trimmomatic)]",
            f"  平均 {sum(diffs) / len(diffs):+.1f} bp, 最小 {min(diffs):+d} bp, 最大 {max(diffs):+d} bp",
        ]
    if with_blast:
        summary += [
            "",
            "[BLAST 結果]",
            *(f"  {label}: {count}" for label, count in tally("BLAST 結果").items()),
        ]
        changed = [row for row in rows if row["BLAST 結果"] not in ("物種相同", "兩者皆無比對")]
        if changed:
            summary += ["", "[BLAST 結果不一致的序列]"]
            summary += [
                f"  {row['序列']}: Trimmomatic={row['Trimmomatic 物種'] or '(無)'} "
                f"({row['Trimmomatic Identity'] or '-'}%) → cutadapt={row['cutadapt 物種'] or '(無)'} "
                f"({row['cutadapt Identity'] or '-'}%)"
                for row in changed
            ]
    else:
        summary += ["", "未提供 --db-dir / --db-name, 沒有比較 BLAST 結果。"]
    summary += ["", f"逐條明細: {csv_path}"]

    summary_text = "\n".join(summary)
    (output_dir / "summary.txt").write_text(summary_text + "\n", encoding="utf-8")
    print("\n" + summary_text)
    return 0


if __name__ == "__main__":
    sys.exit(main())
