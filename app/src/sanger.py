"""Sanger 定序分析模組

Sanger sequencing analysis module.
"""

from collections.abc import Mapping, Sequence
import copy
from dataclasses import dataclass, field
from datetime import datetime
import json
import os
from pathlib import Path
import threading

from Bio import SeqIO
import pandas as pd

from src.ngs import blast_database_problem, get_database_name
from src.primers import DEFAULT_SET, PrimerSet, display_name, sanger_adapter_args
from src.utils.background import PreflightError, ProgressReporter, TaskCancelled
from src.utils.excel_utils import load_reference
from src.utils.i18n import N_, join_items, tr
from src.utils.logger_utils import get_logger
from src.utils.path_utils import find_latest_ref_file, get_user_ref_path, get_workspace_root
from src.utils.subprocess_utils import WORKER_THREADS, run_command
from src.utils.tools import check_tools, format_problems, tool_paths, write_versions_file

logger = get_logger(__name__)

# Sanger 流程需要的外部工具 (名稱對應 dependencies/tools.toml); 啟動前檢查與版本記錄都以此為準
SANGER_TOOLS = ("cutadapt", "blastn")

# run_sanger_analysis() 的步驟名稱 (N_ 標記, 顯示時用 tr()); 總步數用 len(SANGER_STEPS)
SANGER_STEPS: tuple[str, ...] = (
    N_("讀取 ab1 檔"),
    N_("修剪 primer 與低品質端"),
    N_("BLAST 比對"),
    N_("整理結果"),
)

# 兩端低品質鹼基的修剪門檻預設值 (Phred 分數); 設定對話框可改, 只在這次執行有效
SANGER_QUALITY_CUTOFF = 30


@dataclass
class SangerConfig:
    """Sanger 分析設定 (Primer 組合與品質修剪門檻); 預設值是唯一決定點, 設定對話框的「還原預設」也取這裡"""

    primer_set: PrimerSet = DEFAULT_SET
    quality_cutoff: int = SANGER_QUALITY_CUTOFF


def trim_with_cutadapt(
    cutadapt_exe: Path,
    input_fastq: Path,
    output_fastq: Path,
    report_json: Path,
    primer_set: PrimerSet,
    quality_cutoff: int,
) -> None:
    """使用 cutadapt 修剪 primer 與低品質端

    Trim primers and low-quality ends with cutadapt.

    - -g <primer>: primer 出現在 read 中時, 移除 primer 與它「之前」的所有序列 (5' 端)。
    - -a <primer 的反向互補>: 移除它與「之後」的所有序列 (3' 端)。
      每條 primer 兩種都列入, 因為 Sanger read 可能從任一端定序:
      正向 read 是 [雜訊][F primer][目標片段][R primer 的反向互補][雜訊], 反向 read 則 F / R 對調。
    - --times 2: 一條 read 最多移除兩個 primer (頭尾各一), 預設只會移除一個。
      (不用 -b: 它只有在 read 開頭就落在 primer 內時才當 5' 端處理, primer 前面只要多幾個鹼基,
      就會從 primer 一路切到尾端, 實測整條 read 只剩開頭那幾個鹼基。)
    - -q 30,30 (預設門檻 30): 修剪兩端低品質鹼基。cutadapt 以累計分數決定切點, 會比「遇到第一個達標鹼基就停」
      的作法 (原本 Trimmomatic 的 LEADING/TRAILING:30) 切得多一些。
    - --minimum-length 1: 丟棄修剪後變成空的 read, 否則後續 BLAST 會收到空序列。

    Args:
        cutadapt_exe (Path): cutadapt 執行檔路徑 / cutadapt executable path.
        input_fastq (Path): 輸入 FASTQ 檔案路徑 / Input FASTQ file path.
        output_fastq (Path): 輸出 FASTQ 檔案路徑 / Output FASTQ file path.
        report_json (Path): cutadapt JSON 報告路徑 / cutadapt JSON report path.
        primer_set (PrimerSet): 使用的 Primer 組合 / Primer set.
        quality_cutoff (int): 兩端品質修剪門檻 / Quality cutoff for both ends.
    """
    # --cores 1: Sanger 一次只有幾十到幾百條 read, 單行程 0.3 秒內做完 (96 條實測; 20 核心要 2 秒,
    # 輸出逐位元組相同)。多核心模式下任一個 worker 行程沒起來, cutadapt 5.2 的 reader 會永遠等它報到,
    # 主行程也跟著等: 測試曾因此卡住 8 小時 (py-spy 堆疊停在 ReaderProcess.shutdown 的 queue.get)。
    trimming_cmd = [str(cutadapt_exe), "--cores", "1", *sanger_adapter_args(primer_set)]
    trimming_cmd += [
        "--times",
        "2",
        "-q",
        f"{quality_cutoff},{quality_cutoff}",
        "--minimum-length",
        "1",
        "--json",
        str(report_json),
        "-o",
        str(output_fastq),
        str(input_fastq),
    ]
    run_command(trimming_cmd)


def primer_found_note(report_json: Path, primer_set: PrimerSet) -> str:
    """從 cutadapt 的 JSON 報告整理「幾條序列找到 Primer」(給結果的提醒)

    read_counts.read1_with_adapter 是至少找到一個 Primer (任一條、任一方向) 的序列數。
    程式無法從資料判斷 Primer 組合與 BLAST 資料庫的片段對不對, 所以不擋也不設比例門檻:
    只列數字; 一條都沒找到時 (零不是挑出來的門檻) 才加一句請使用者確認組合。
    報告讀不到時明講不知道, 不寫成 0。
    """
    name = display_name(primer_set)
    try:
        counts = json.loads(report_json.read_text(encoding="utf-8"))["read_counts"]
        total, found = int(counts["input"]), int(counts["read1_with_adapter"])
    except (OSError, ValueError, KeyError, TypeError) as e:
        logger.warning(tr("無法讀取 cutadapt 報告：{path} ({error})", path=report_json, error=e))
        return tr("讀不到 cutadapt 報告，不知道幾條序列找到 Primer（{name}）", name=name)
    logger.info(tr("cutadapt：{total} 條序列中 {found} 條找到 Primer", total=total, found=found))
    if total > 0 and found == 0:
        return tr(
            "{total} 條序列都沒有找到 Primer（{name}），請確認 Primer 組合與定序的基因片段相符",
            total=total,
            name=name,
        )
    return tr(
        "{total} 條序列中 {found} 條找到 Primer（{name}）", total=total, found=found, name=name
    )


def merge_ab1_to_fastq(ab1_files: Sequence[Path], output_fastq: Path) -> None:
    """合併所有 AB1 檔案為單一 FASTQ 檔案

    Merge all AB1 files into a single FASTQ file.

    Args:
        ab1_files (Sequence[Path]): AB1 檔案列表 / List of AB1 files.
        output_fastq (Path): 輸出 FASTQ 檔案路徑 / Output FASTQ file path.
    """
    with output_fastq.open("w") as output_handle:
        for ab1_file in ab1_files:
            for record in SeqIO.parse(ab1_file, "abi"):
                record.id = sanger_sample_id(ab1_file)
                record.description = ""
                SeqIO.write(record, output_handle, "fastq")


def convert_fastq_to_fasta(input_fastq: Path, output_fasta: Path) -> None:
    """將 FASTQ 轉換為 FASTA 格式

    Convert FASTQ to FASTA format.

    Args:
        input_fastq (Path): 輸入 FASTQ 檔案路徑 / Input FASTQ file path.
        output_fasta (Path): 輸出 FASTA 檔案路徑 / Output FASTA file path.
    """
    with output_fasta.open("w") as output_handle:
        for record in SeqIO.parse(input_fastq, "fastq"):
            SeqIO.write(record, output_handle, "fasta")


# Sanger 流程的 BLAST 輸出欄位與筆數 (每條序列只取最佳的一筆); 比對腳本共用同一組設定
SANGER_BLAST_OUTFMT = "6 qseqid pident qcovs sscinames sacc qlen"
SANGER_BLAST_COLUMNS = ("No", "Identity", "Coverage", "Scientific_name", "Accession_number", "bp")


def run_sanger_blast(
    blastn_exe: Path, query_fasta: Path, output_txt: Path, db_dir: Path, db_name: str
) -> None:
    """執行 BLASTN 比對

    Run BLASTN alignment.

    Args:
        blastn_exe (Path): blastn 執行檔路徑 / blastn executable path.
        query_fasta (Path): 查詢 FASTA 檔案路徑 / Query FASTA file path.
        output_txt (Path): 輸出文字檔案路徑 / Output text file path.
        db_dir (Path): 資料庫資料夾 (含 taxdb) / Database folder (with taxdb).
        db_name (str): 資料庫名稱 / Database name.
    """
    blast_cmd = [
        str(blastn_exe),
        "-query",
        str(query_fasta),
        "-out",
        str(output_txt),
        "-db",
        # 只給名稱, 靠 cwd 找資料庫: 給完整路徑時, 路徑裡有空白就會被 BLAST 當成兩個資料庫 (實測)
        db_name,
        "-outfmt",
        SANGER_BLAST_OUTFMT,
        "-max_target_seqs",
        "1",
        "-num_threads",
        str(WORKER_THREADS),
    ]
    run_command(blast_cmd, cwd=db_dir)


# 5.0 以前 Sanger 的資料庫固定放在 Trim2Sort 資料夾底下的這兩個資料夾 (依序)。
# 現在與 NGS 一樣自己選資料夾; 這裡只用來在還沒選過時預先帶入 (畫面上會寫明來源), 不再強制。
LEGACY_DATABASE_FOLDERS = ("db-12S", "db-CO1")


def legacy_database_dir() -> Path | None:
    """舊版固定位置中第一個存在的資料庫資料夾; 都沒有回傳 None"""
    root = get_workspace_root()
    return next((root / name for name in LEGACY_DATABASE_FOLDERS if (root / name).is_dir()), None)


class SangerInputError(ValueError):
    """輸入有問題而無法開始分析, 訊息為可直接顯示給使用者的中文"""


@dataclass(frozen=True)
class SangerReport:
    """一次 Sanger 分析的結果"""

    total: int  # ab1 檔數
    matched: int  # 有 BLAST 比對結果的樣本數
    unmatched: tuple[str, ...]  # 沒有結果的樣本 (修剪後被丟棄或沒有任何比對)
    result_file: Path
    zh_file: Path | None  # None 表示沒有產生含中文名的版本, 原因在 warnings
    warnings: tuple[str, ...]
    # 單純的提醒 (例如對照表該更新了): 顯示在總結裡, 但不把結果變成警告
    notes: tuple[str, ...] = ()

    @property
    def all_ok(self) -> bool:
        """是否每個樣本都有結果且沒有任何注意事項"""
        return not self.unmatched and not self.warnings

    def summary(self) -> str:
        """給使用者看的中文總結"""
        lines = [
            tr(
                "共 {total} 個樣本：有比對結果 {matched}，沒有結果 {unmatched}",
                total=self.total,
                matched=self.matched,
                unmatched=len(self.unmatched),
            )
        ]
        if self.unmatched:
            shown = join_items(self.unmatched[:10])
            more = (
                tr(" … 等 {count} 個", count=len(self.unmatched))
                if len(self.unmatched) > 10
                else ""
            )
            lines.append(
                tr(
                    "● 沒有結果（修剪後沒有序列，或 BLAST 沒有比對結果）：{shown}{more}",
                    shown=shown,
                    more=more,
                )
            )
        lines.extend(tr("※ {warning}", warning=warning) for warning in self.warnings)
        lines.extend(f"・ {note}" for note in self.notes)
        lines.append(tr("結果檔：{path}", path=self.result_file))
        return "\n".join(lines)


def sanger_sample_id(ab1_file: Path) -> str:
    """由 ab1 檔名取得樣本編號 (FASTQ 的 read 名稱、BLAST 的 qseqid 與結果表的 No 都用它)

    去掉定序公司加上的 `_Primer-Added`; 空白換成底線, 因為 read 名稱遇到空白就會被截斷,
    BLAST 結果會對不回原本的樣本。
    """
    return "_".join(ab1_file.stem.replace("_Primer-Added", "").split())


def list_ab1_files(input_folder: Path) -> list[Path]:
    """列出資料夾內的 ab1 檔 (依樣本編號排序)

    Raises:
        SangerInputError: 沒有 ab1 檔, 或有多個檔案的樣本編號相同 / No files or duplicate sample ids.
    """
    files = sorted(input_folder.glob("*.ab1"), key=sanger_sample_id)
    if not files:
        raise SangerInputError(tr("資料夾內沒有 .ab1 檔：\n{folder}", folder=input_folder))
    ids = [sanger_sample_id(f) for f in files]
    duplicated = sorted({i for i in ids if ids.count(i) > 1})
    if duplicated:
        raise SangerInputError(
            tr("以下樣本編號對應到多個 ab1 檔，結果會分不出是哪一個，請修改檔名：\n")
            + "\n".join(duplicated)
        )
    return files


def choose_output_prefix(output_folder: Path, sample_count: int, now: datetime) -> Path:
    """決定這次輸出檔的共同前綴 (月.日_N=樣本數)

    同一天、同樣本數再跑一次時加上時間, 避免蓋掉前一次的結果。
    """
    base = f"{now.month}.{now.day}_N={sample_count}"
    # 只比對這個前綴自己的檔案 (base.xlsx、base_xxx): 不可讓 N=1 被 N=10 的檔案誤判為已存在
    if any(output_folder.glob(f"{base}.*")) or any(output_folder.glob(f"{base}_*")):
        base = f"{base}_{now:%H%M%S}"
    return output_folder / base


def build_sanger_result(
    blast_txt: Path, sample_ids: Sequence[str]
) -> tuple[pd.DataFrame, list[str]]:
    """把 BLAST 結果整理成結果表, 沒有結果的樣本列在最前面 (只有 No 欄)

    Returns:
        tuple[pd.DataFrame, list[str]]: (結果表, 沒有結果的樣本編號)
    """
    if blast_txt.stat().st_size == 0:
        hits = pd.DataFrame(columns=pd.Index(SANGER_BLAST_COLUMNS)).astype({"No": str})
    else:
        # keep_default_na=False: BLAST 查不到物種名時輸出的 "N/A" 要原樣保留
        # dtype No=str: 檔名是純數字 (例如 001.ab1) 時 pandas 會把編號讀成整數, 前導 0 不見,
        # 也對不回樣本, 該樣本會同時被列為「沒有結果」和另一列數字。
        hits = pd.read_csv(
            blast_txt,
            header=None,
            sep="\t",
            names=list(SANGER_BLAST_COLUMNS),
            keep_default_na=False,
            dtype={"No": str},
        )
    found = set(hits["No"])
    unmatched = [sample_id for sample_id in sample_ids if sample_id not in found]
    table = pd.concat([pd.DataFrame({"No": unmatched}), hits], ignore_index=True)
    return table, unmatched


def run_sanger_analysis(
    ab1_files: Sequence[Path],
    config: SangerConfig,
    db_dir: Path,
    db_selector: str,
    output_prefix: Path,
    tools: dict[str, Path],
    report: ProgressReporter | None = None,
    cancel: threading.Event | None = None,
    ref_path: str | None = None,
) -> SangerReport:
    """執行 Sanger 分析流程 (不碰介面, 可在背景執行緒執行)

    Run the Sanger workflow (GUI-free, safe to run in a background thread).

    Args:
        ab1_files (Sequence[Path]): list_ab1_files() 的結果 / ab1 files.
        config (SangerConfig): Primer 組合與品質修剪門檻 / Primer set and quality cutoff.
        db_dir (Path): BLAST 資料庫資料夾 (含 taxdb) / BLAST database folder.
        db_selector (str): scan_databases() 回傳的名稱 / Database name from scan_databases().
        output_prefix (Path): choose_output_prefix() 的結果 / Common prefix of the output files.
        tools (dict[str, Path]): 啟動前檢查通過的工具路徑 / Tool paths from the preflight check.
        report (ProgressReporter | None): 進度回報 (文字與完成比例) / Progress callback.
        cancel (threading.Event | None): 被 set 時在下一個步驟開始前停止 / Cancellation flag.
        ref_path (str | None): 中文名對照表; None 表示用最新的 / Reference table, None for the latest.

    Returns:
        SangerReport: 分析結果 / Analysis report.

    Raises:
        TaskCancelled: 使用者取消 / Cancelled by the user.
    """

    def progress(step: int) -> None:
        if cancel is not None and cancel.is_set():
            raise TaskCancelled
        # 佔位不可命名為 text: 會與 tr() 的第一個參數同名
        message = tr(
            "步驟 {step}/{total} {name}",
            step=step,
            total=len(SANGER_STEPS),
            name=tr(SANGER_STEPS[step - 1]),
        )
        logger.info(message)
        if report is not None:
            report(message, (step - 1) / len(SANGER_STEPS))

    merged_fastq = Path(f"{output_prefix}_merged.fastq")
    trimmed_fastq = Path(f"{output_prefix}_trimmed.fastq")
    trimmed_fasta = Path(f"{output_prefix}_trimmed.fasta")
    trim_report = Path(f"{output_prefix}_cutadapt.json")
    blasted_txt = Path(f"{output_prefix}_blasted.txt")
    result_file = Path(f"{output_prefix}.xlsx")
    zh_file = Path(f"{output_prefix}_zh.xlsx")

    progress(1)
    merge_ab1_to_fastq(ab1_files, merged_fastq)

    progress(2)
    trim_with_cutadapt(
        tools["cutadapt"],
        merged_fastq,
        trimmed_fastq,
        trim_report,
        config.primer_set,
        config.quality_cutoff,
    )
    primer_note = primer_found_note(trim_report, config.primer_set)
    convert_fastq_to_fasta(trimmed_fastq, trimmed_fasta)

    progress(3)
    if trimmed_fasta.stat().st_size == 0:
        # 所有序列都在修剪時被丟棄: blastn 收到空的查詢會報錯, 直接當成沒有任何比對
        blasted_txt.write_text("")
    else:
        run_sanger_blast(
            tools["blastn"], trimmed_fasta, blasted_txt, db_dir, get_database_name(db_selector)
        )

    progress(4)
    table, unmatched = build_sanger_result(blasted_txt, [sanger_sample_id(f) for f in ab1_files])
    table.to_excel(result_file, engine="openpyxl", index=False)

    reference, warnings_ = load_reference(
        find_latest_ref_file() if ref_path is None else ref_path, get_user_ref_path()
    )
    info = reference.info_notes() if reference is not None else []
    if reference is None:
        zh_path: Path | None = None
    else:
        # 與 .xlsx 同一個順序 (沒有結果的樣本在最前面): 兩個檔逐列對得起來
        table_zh = reference.annotate(table)
        table_zh.to_excel(zh_file, engine="openpyxl", index=False)
        zh_path = zh_file

    return SangerReport(
        total=len(ab1_files),
        matched=len(ab1_files) - len(unmatched),
        unmatched=tuple(unmatched),
        result_file=result_file,
        zh_file=zh_path,
        warnings=tuple(warnings_),
        notes=(primer_note, *info),
    )


@dataclass(frozen=True)
class SangerRequest:
    """開始 Sanger 分析所需的全部輸入

    database_selector 是 scan_databases() 回傳的其中一個 (與 NGS 同一套選法)。
    tool_overrides 的鍵是 SANGER_TOOLS 的工具名稱; 空字串或缺鍵代表自動偵測。
    ref_path 為 None 表示自動用最新的對照表。
    """

    database_dir: Path
    database_selector: str
    samples_dir: Path
    outputs_dir: Path
    config: SangerConfig = field(default_factory=SangerConfig)
    tool_overrides: Mapping[str, str] = field(default_factory=dict)
    ref_path: str | None = None


@dataclass
class SangerRun:
    """通過檢查、可以執行的一次分析 (prepare_sanger_run 的結果); 其餘欄位是內部用的"""

    sample_count: int
    output_prefix: Path
    ab1_files: list[Path] = field(repr=False)
    config: SangerConfig = field(repr=False)
    db_dir: Path = field(repr=False)
    db_selector: str = field(repr=False)
    tools: dict[str, Path] = field(repr=False)
    ref_path: str | None = field(repr=False)

    def run(
        self, report: ProgressReporter | None = None, cancel: threading.Event | None = None
    ) -> SangerReport:
        """執行分析 (耗時, 介面應在背景執行緒呼叫); cancel 被 set 時丟出 TaskCancelled"""
        return run_sanger_analysis(
            self.ab1_files,
            self.config,
            self.db_dir,
            self.db_selector,
            self.output_prefix,
            self.tools,
            report,
            cancel,
            self.ref_path,
        )


def prepare_sanger_run(request: SangerRequest) -> SangerRun:
    """開始分析前的檢查與準備, 通過後回傳可執行的 SangerRun

    Raises:
        PreflightError: 任何一項檢查沒過 (field 指出是哪個欄位)。
    """

    def fail(field_name: str, title: str, message: str) -> PreflightError:
        logger.error(message)
        return PreflightError(field_name, title, message)

    samples_dir, outputs_dir = request.samples_dir, request.outputs_dir
    if not samples_dir.is_dir():
        raise fail(
            "samples",
            tr("資料夾不存在"),
            tr("樣本資料夾不存在，請重新選擇：{path}", path=samples_dir),
        )
    if not outputs_dir.is_dir():
        raise fail(
            "outputs",
            tr("資料夾不存在"),
            tr("輸出資料夾不存在，請重新選擇：{path}", path=outputs_dir),
        )

    try:
        ab1_files = list_ab1_files(samples_dir)
    except SangerInputError as e:
        raise fail("samples", tr("無法開始分析"), str(e)) from e
    except OSError as e:
        raise fail(
            "samples", tr("無法讀取樣本資料夾"), tr("無法讀取樣本資料夾：{error}", error=e)
        ) from e

    database_dir = request.database_dir
    problem = blast_database_problem(database_dir, request.database_selector)
    if problem is not None:
        raise fail("database", *problem)

    explicit = {name: path for name, path in request.tool_overrides.items() if path}
    tool_statuses = check_tools(SANGER_TOOLS, explicit=explicit)
    problems = format_problems(tool_statuses)
    if problems:
        raise fail("tools", tr("工具檢查失敗"), problems)

    # 結果檔會寫在輸出資料夾; 與樣本同一個資料夾時會和 ab1 混在一起
    if os.path.samefile(samples_dir, outputs_dir):
        raise fail(
            "outputs",
            tr("輸出資料夾不可用"),
            tr("輸出資料夾不可與樣本資料夾相同，請改選其他資料夾：{path}", path=outputs_dir),
        )

    # 複製一份設定: 分析期間使用者仍可能修改原本的設定
    config = copy.copy(request.config)
    output_prefix = choose_output_prefix(outputs_dir, len(ab1_files), datetime.now())
    ref_path = find_latest_ref_file() if request.ref_path is None else request.ref_path
    database_name = get_database_name(request.database_selector)
    write_versions_file(
        Path(f"{output_prefix}_versions.txt"),
        tool_statuses,
        parameters={
            tr("樣本數"): len(ab1_files),
            tr("Primer 組合"): display_name(config.primer_set),
            tr("正向 Primer（5'→3'）"): config.primer_set.forward,
            tr("反向 Primer（5'→3'）"): config.primer_set.reverse,
            tr("品質修剪門檻"): config.quality_cutoff,
            tr("BLAST 資料庫"): f"{database_name} ({database_dir})",
            tr("中文名對照表（ref）"): ref_path or tr("未設定"),
        },
    )
    return SangerRun(
        sample_count=len(ab1_files),
        output_prefix=output_prefix,
        ab1_files=ab1_files,
        config=config,
        db_dir=database_dir,
        db_selector=request.database_selector,
        tools=tool_paths(tool_statuses),
        ref_path=ref_path,
    )
