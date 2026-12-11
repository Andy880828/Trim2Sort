"""NGS 流程比對: USEARCH (現行) vs VSEARCH (評估中)

Compare the current USEARCH pipeline with the VSEARCH pipeline on the same samples.

同一批樣本分別用 NGSProcessor (usearch) 與 VsearchProcessor (vsearch) 跑完整流程
(修剪與 BLAST 兩邊相同), 比較各步驟的讀數、合併率、ZOTU 數量與序列、最後的物種結果。
兩邊都直接使用 src/ngs.py 的正式流程程式碼。

用法 / Usage:
    uv run python scripts/compare_usearch_vsearch.py --samples <樣本資料夾> --db-dir <資料庫資料夾> --db-name "<資料庫名稱>" --output <輸出資料夾>

    --db-name 與 GUI 下拉選單顯示的名稱相同, 合併型資料庫要含 "(Combined) " 前綴。

輸出 / Outputs (位於 --output):
    usearch/ vsearch/     兩邊各自的完整流程輸出
    summary.txt           各步驟數字與物種差異 (畫面上也會印出)
    species.csv           每個樣本每個物種在兩邊的讀數
"""

import argparse
import csv
from dataclasses import dataclass
from pathlib import Path
import sys

import natsort
import pandas as pd

_project_root = Path(__file__).resolve().parent.parent
if str(_project_root) not in sys.path:
    sys.path.insert(0, str(_project_root))

from src.ngs import NGSConfig, NGSProcessor, VsearchProcessor  # noqa: E402
from src.utils.logger_utils import get_logger, init_logger  # noqa: E402
from src.utils.tools import check_tools, format_problems, tool_paths  # noqa: E402

logger = get_logger("compare_usearch_vsearch")

BACKENDS = ("usearch", "vsearch")
# 流程各步驟的輸出資料夾, 依執行順序; 值為摘要中顯示的名稱
STEP_FOLDERS = {
    "A_primer_trimming": "修剪後 read 對數",
    "B_merged": "合併成功",
    "C_quality": "品質截尾後",
    "D_length": "長度過濾後",
    "E_uniques": "unique 序列數",
    "F_OTUs": "ZOTU 數",
}
OUTPUT_FOLDERS = [*STEP_FOLDERS, "G_OTUtable", "H_blasts", "I_sorted_blasts"]


@dataclass(frozen=True)
class SampleResult:
    """單一樣本在某個後端的結果"""

    counts: dict[str, int]  # 步驟資料夾 → 序列數
    mapped_reads: int  # OTU 表格的讀數總和 (對應得到 ZOTU 的 read)
    zotus: frozenset[str]  # ZOTU 序列
    species_reads: dict[str, int]  # 物種 → 讀數 (只含通過 Identity 門檻、未被標記的列)
    filtered_reads: int  # 被標記 *FILTERED* 的 ZOTU 讀數總和


def count_records(path: Path) -> int:
    """計算 FASTQ / FASTA 的序列數"""
    with path.open("rb") as f:
        if path.suffix == ".fastq":
            return sum(1 for _ in f) // 4
        return sum(1 for line in f if line.startswith(b">"))


def read_fasta_sequences(path: Path) -> frozenset[str]:
    """讀取 FASTA 的序列集合 (忽略名稱與換行)"""
    sequences: list[str] = []
    current: list[str] = []
    for line in path.read_text().splitlines():
        if line.startswith(">"):
            if current:
                sequences.append("".join(current).upper())
            current = []
        else:
            current.append(line.strip())
    if current:
        sequences.append("".join(current).upper())
    return frozenset(sequences)


def run_pipeline(
    backend: str, tools: dict[str, Path], args: argparse.Namespace, output_dir: Path
) -> None:
    """用指定後端跑完整 NGS 流程"""
    folders: dict[str, Path] = {}
    for name in OUTPUT_FOLDERS:
        folders[name] = output_dir / name
        folders[name].mkdir(parents=True, exist_ok=True)

    samples_dir = Path(args.samples)
    input_files = natsort.natsorted(
        [f for f in samples_dir.iterdir() if f.is_file() and f.suffix.lower() == ".fastq"]
    )
    common = {
        "cutadapt_path": str(tools["cutadapt"]),
        "blastn_path": str(tools["blastn"]),
        "database_path": args.db_dir,
        "database_selector": args.db_name,
        "config": NGSConfig(),
        "folders": folders,
    }
    if backend == "usearch":
        processor: NGSProcessor = NGSProcessor(usearch_path=str(tools["usearch"]), **common)
    else:
        processor = VsearchProcessor(vsearch_path=str(tools["vsearch"]), **common)
    processor.run_analysis(samples_dir, input_files, len(input_files) // 2)


def collect(output_dir: Path) -> dict[str, SampleResult]:
    """整理某個後端的輸出, 回傳 {樣本名稱: 結果}"""
    files = {
        folder: natsort.natsorted(f for f in (output_dir / folder).iterdir() if f.is_file())
        for folder in STEP_FOLDERS
    }
    # 修剪資料夾每個樣本有 R1 / R2 兩個檔, 只取 R1 (兩者 read 數相同)
    files["A_primer_trimming"] = files["A_primer_trimming"][0::2]
    tables = natsort.natsorted((output_dir / "G_OTUtable").glob("*_table.txt"))
    results: dict[str, SampleResult] = {}
    for index, table in enumerate(tables):
        # 樣本名稱的取法與 NGSProcessor 產生 xlsx 檔名時相同
        sample = table.stem.split(".")[0]
        reads = pd.read_csv(table, sep="\t", comment="#", header=None, names=["OTU", "Reads"])
        xlsx = pd.read_excel(output_dir / "I_sorted_blasts" / f"{sample}.xlsx")
        with_reads = xlsx[xlsx["Reads"].notna()]
        valid = with_reads[with_reads["Stat"].isna()]
        filtered = with_reads[with_reads["Stat"] == "*FILTERED*"]
        results[sample] = SampleResult(
            counts={folder: count_records(files[folder][index]) for folder in STEP_FOLDERS},
            mapped_reads=int(reads["Reads"].sum()),
            zotus=read_fasta_sequences(files["F_OTUs"][index]),
            species_reads={
                str(name): int(total)
                for name, total in valid.groupby("Scientific_name")["Reads"].sum().items()
            },
            filtered_reads=int(filtered["Reads"].sum()),
        )
    return results


def parse_args() -> argparse.Namespace:
    """解析命令列參數"""
    parser = argparse.ArgumentParser(description="比較 USEARCH 與 VSEARCH 的 NGS 流程結果")
    parser.add_argument("--samples", required=True, help="含配對 FASTQ 的樣本資料夾")
    parser.add_argument("--db-dir", required=True, help="BLAST 資料庫資料夾")
    parser.add_argument(
        "--db-name", required=True, help='資料庫名稱, 合併型要含 "(Combined) " 前綴'
    )
    parser.add_argument("--output", required=True, help="輸出資料夾 (需為空或不存在)")
    return parser.parse_args()


def main() -> int:
    """主函式

    Returns:
        int: 0 表示比對完成, 1 表示無法執行 / 0 if the comparison ran, 1 otherwise.
    """
    args = parse_args()
    init_logger(level="INFO")
    output_dir = Path(args.output)
    if output_dir.exists() and any(output_dir.iterdir()):
        logger.error(f"輸出資料夾不是空的, 為避免混到舊結果請換一個: {output_dir}")
        return 1

    statuses = check_tools(["cutadapt", "blastn", *BACKENDS])
    problems = format_problems(statuses)
    if problems:
        logger.error(problems)
        return 1
    tools = tool_paths(statuses)
    versions = {status.name: status.version for status in statuses}

    results: dict[str, dict[str, SampleResult]] = {}
    for backend in BACKENDS:
        logger.info(f"===== 以 {backend} 執行完整流程 =====")
        run_pipeline(backend, tools, args, output_dir / backend)
        results[backend] = collect(output_dir / backend)

    old, new = results["usearch"], results["vsearch"]
    if set(old) != set(new):
        logger.error(f"兩邊產出的樣本不一致: usearch={sorted(old)} vsearch={sorted(new)}")
        return 1

    lines = [
        f"usearch {versions['usearch']}  vs  vsearch {versions['vsearch']}",
        f"cutadapt {versions['cutadapt']}, blastn {versions['blastn']} (兩邊相同)",
        f"資料庫: {args.db_name}",
    ]
    species_rows: list[dict[str, str | int]] = []
    for sample in sorted(old):
        u, v = old[sample], new[sample]
        pairs = u.counts["A_primer_trimming"]
        lines += [
            "",
            f"===== {sample} =====",
            f"{'步驟':<14}{'usearch':>10}{'vsearch':>10}{'差異':>8}",
        ]
        for folder, label in STEP_FOLDERS.items():
            a, b = u.counts[folder], v.counts[folder]
            lines.append(f"{label:<14}{a:>10}{b:>10}{b - a:>+8}")
        lines.append(
            f"{'合併率':<14}{u.counts['B_merged'] / pairs:>10.2%}{v.counts['B_merged'] / pairs:>10.2%}"
        )
        lines.append(
            f"{'對應到 ZOTU 的讀數':<14}{u.mapped_reads:>10}{v.mapped_reads:>10}{v.mapped_reads - u.mapped_reads:>+8}"
        )
        lines.append(
            f"ZOTU 序列: 兩邊相同 {len(u.zotus & v.zotus)}, 只在 usearch {len(u.zotus - v.zotus)}, "
            f"只在 vsearch {len(v.zotus - u.zotus)}"
        )

        all_species = sorted(set(u.species_reads) | set(v.species_reads))
        only_u = [s for s in all_species if s not in v.species_reads]
        only_v = [s for s in all_species if s not in u.species_reads]
        both = [s for s in all_species if s in u.species_reads and s in v.species_reads]
        same_reads = [s for s in both if u.species_reads[s] == v.species_reads[s]]
        lines.append(
            f"物種 (通過 Identity 門檻): usearch {len(u.species_reads)} 種, vsearch {len(v.species_reads)} 種; "
            f"共同 {len(both)} 種 (其中讀數完全相同 {len(same_reads)} 種)"
        )
        lines.append(
            f"物種讀數總和: usearch {sum(u.species_reads.values())}, vsearch {sum(v.species_reads.values())}; "
            f"*FILTERED* 讀數: usearch {u.filtered_reads}, vsearch {v.filtered_reads}"
        )
        for label, names, source in (("只在 usearch", only_u, u), ("只在 vsearch", only_v, v)):
            for name in names:
                lines.append(f"  {label}: {name} ({source.species_reads[name]} reads)")
        changed = sorted(
            (s for s in both if s not in same_reads),
            key=lambda s: -abs(v.species_reads[s] - u.species_reads[s]),
        )
        for name in changed[:10]:
            a, b = u.species_reads[name], v.species_reads[name]
            lines.append(f"  讀數不同: {name}: {a} → {b} ({b - a:+d}, {(b - a) / a:+.2%})")
        if len(changed) > 10:
            lines.append(f"  … 另有 {len(changed) - 10} 種讀數不同, 見 species.csv")

        for name in all_species:
            # 某一邊沒有這個物種時留空白, 不寫 0 —— 0 是「有偵測到但讀數為 0」, 這裡是「沒出現」
            a, b = u.species_reads.get(name), v.species_reads.get(name)
            species_rows.append(
                {
                    "樣本": sample,
                    "物種": name,
                    "usearch 讀數": "" if a is None else a,
                    "vsearch 讀數": "" if b is None else b,
                    "差異 (vsearch - usearch)": "" if a is None or b is None else b - a,
                }
            )

    csv_path = output_dir / "species.csv"
    with csv_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=["樣本", "物種", "usearch 讀數", "vsearch 讀數", "差異 (vsearch - usearch)"],
        )
        writer.writeheader()
        writer.writerows(species_rows)
    lines += ["", f"逐物種明細: {csv_path}"]

    summary = "\n".join(lines)
    (output_dir / "summary.txt").write_text(summary + "\n", encoding="utf-8")
    print("\n" + summary)
    return 0


if __name__ == "__main__":
    sys.exit(main())
