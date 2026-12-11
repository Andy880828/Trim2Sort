"""Sanger 定序分析模組

Sanger sequencing analysis module.
"""

from collections.abc import Sequence
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

from Bio import SeqIO
import customtkinter
import pandas as pd
from PIL import Image

from src.utils.background import BackgroundTask, ProgressReporter
from src.utils.excel_utils import load_reference
from src.utils.i18n import tr
from src.utils.logger_utils import get_logger
from src.utils.path_utils import (
    find_latest_ref_file,
    get_icon_path,
    get_primer_path,
    get_project_root,
    get_user_ref_path,
)
from src.utils.sequence_utils import reverse_complement
from src.utils.subprocess_utils import WORKER_THREADS, describe_error, run_command
from src.utils.tools import (
    check_tools,
    format_problems,
    get_window_title,
    tool_paths,
    write_versions_file,
)
from src.utils.ui_config import COLORS, FONTS, LAYOUT, TEXT
from src.utils.ui_helpers import (
    add_header_links,
    ask_open_folder,
    first_line,
    show_error,
    show_warning,
)
from src.utils.ui_state import (
    SANGER_FOLDER_KEYS,
    SANGER_SECTION,
    SANGER_TEXT_KEYS,
    load_state,
    save_state,
)

logger = get_logger(__name__)

# Sanger 流程需要的外部工具 (名稱對應 dependencies/tools.toml); 啟動前檢查與版本記錄都以此為準
SANGER_TOOLS = ("cutadapt", "blastn")

# run_sanger_analysis() 回報進度時的步驟總數
SANGER_STEPS = 4

# 兩端低品質鹼基的修剪門檻 (Phred 分數)
SANGER_QUALITY_CUTOFF = 30


def read_primers(primer_path: Path) -> list[str]:
    """讀取 primer FASTA 中的所有序列

    Read all primer sequences from a FASTA file.

    Args:
        primer_path (Path): Primer FASTA 檔案路徑 / Primer FASTA file path.

    Returns:
        list[str]: Primer 序列 / Primer sequences.
    """
    return [str(record.seq).upper() for record in SeqIO.parse(primer_path, "fasta")]


def trim_with_cutadapt(
    cutadapt_exe: Path, input_fastq: Path, output_fastq: Path, report_json: Path, primer_path: Path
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
    - -q 30,30: 修剪兩端低品質鹼基。cutadapt 以累計分數決定切點, 會比「遇到第一個達標鹼基就停」
      的作法 (原本 Trimmomatic 的 LEADING/TRAILING:30) 切得多一些。
    - --minimum-length 1: 丟棄修剪後變成空的 read, 否則後續 BLAST 會收到空序列。

    Args:
        cutadapt_exe (Path): cutadapt 執行檔路徑 / cutadapt executable path.
        input_fastq (Path): 輸入 FASTQ 檔案路徑 / Input FASTQ file path.
        output_fastq (Path): 輸出 FASTQ 檔案路徑 / Output FASTQ file path.
        report_json (Path): cutadapt JSON 報告路徑 / cutadapt JSON report path.
        primer_path (Path): Primer FASTA 檔案路徑 / Primer FASTA file path.
    """
    primers = read_primers(primer_path)
    if not primers:
        # 沒有 primer 時 cutadapt 仍會執行 (只做品質修剪) 而不報錯, 結果會悄悄帶著 primer 去 BLAST
        raise ValueError(tr("primer 檔沒有任何序列: {path}", path=primer_path))
    trimming_cmd = [str(cutadapt_exe), "--cores", str(WORKER_THREADS)]
    # dict.fromkeys 去重且保留順序 (primer 檔內若有重複序列, cutadapt 會拒絕重複的 adapter)
    for primer in dict.fromkeys(primers):
        trimming_cmd += ["-g", primer, "-a", reverse_complement(primer)]
    trimming_cmd += [
        "--times",
        "2",
        "-q",
        f"{SANGER_QUALITY_CUTOFF},{SANGER_QUALITY_CUTOFF}",
        "--minimum-length",
        "1",
        "--json",
        str(report_json),
        "-o",
        str(output_fastq),
        str(input_fastq),
    ]
    run_command(trimming_cmd)


def load_app_image() -> customtkinter.CTkImage:
    """載入應用程式圖示

    Load application icon.

    Returns:
        customtkinter.CTkImage: 應用程式圖示 / Application icon.
    """
    icon_path = get_icon_path()
    return customtkinter.CTkImage(light_image=Image.open(icon_path), size=(128, 72))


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
        str(db_dir / db_name),
        "-outfmt",
        SANGER_BLAST_OUTFMT,
        "-max_target_seqs",
        "1",
        "-num_threads",
        str(WORKER_THREADS),
    ]
    run_command(blast_cmd, cwd=db_dir)


@dataclass(frozen=True)
class SangerDatabase:
    """Sanger 流程的一組資料庫設定 (GUI 下拉選單的一個選項)"""

    primer_file: str  # static/primers/ 內的 primer 檔名
    folder: str  # 專案根目錄下的資料庫資料夾
    name: str  # 資料庫名稱 (blastn -db)


# GUI 選項 → primer 與資料庫的唯一對照表。資料庫資料夾需自行放在專案根目錄 (不進 git)。
SANGER_DATABASES = {
    "Teleostei-12S": SangerDatabase("MiFish.fa", "db-12S", "12S_Osteichthyes_db"),
    "Teleostei-COI": SangerDatabase("COIF1R1.fa", "db-CO1", "CO1_Osteichthyes_db"),
}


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
                "共 {total} 個樣本: 有比對結果 {matched}, 沒有結果 {unmatched}",
                total=self.total,
                matched=self.matched,
                unmatched=len(self.unmatched),
            )
        ]
        if self.unmatched:
            shown = ", ".join(self.unmatched[:10])
            more = (
                tr(" … 等 {count} 個", count=len(self.unmatched))
                if len(self.unmatched) > 10
                else ""
            )
            lines.append(
                tr(
                    "● 沒有結果 (修剪後沒有剩下序列, 或 BLAST 沒有比對): {shown}{more}",
                    shown=shown,
                    more=more,
                )
            )
        lines.extend(tr("※ {warning}", warning=warning) for warning in self.warnings)
        lines.extend(f"・ {note}" for note in self.notes)
        lines.append(tr("結果檔: {path}", path=self.result_file))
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
        raise SangerInputError(tr("資料夾內沒有 .ab1 檔:\n{folder}", folder=input_folder))
    ids = [sanger_sample_id(f) for f in files]
    duplicated = sorted({i for i in ids if ids.count(i) > 1})
    if duplicated:
        raise SangerInputError(
            tr("以下樣本編號對應到多個 ab1 檔, 結果會分不出是哪一個, 請修改檔名:\n")
            + "\n".join(duplicated)
        )
    return files


def check_sanger_database(database: SangerDatabase) -> Path:
    """確認資料庫存在並回傳其資料夾

    Raises:
        SangerInputError: 找不到資料庫 / Database not found.
    """
    db_dir = get_project_root() / database.folder
    if not any((db_dir / f"{database.name}{ext}").is_file() for ext in (".nal", ".ndb", ".nsq")):
        raise SangerInputError(
            tr(
                "找不到資料庫 {name}。\nSanger 分析的資料庫需放在專案資料夾下的 {folder}\\ :\n{path}",
                name=database.name,
                folder=database.folder,
                path=db_dir,
            )
        )
    return db_dir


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
    database: SangerDatabase,
    db_dir: Path,
    output_prefix: Path,
    tools: dict[str, Path],
    report: ProgressReporter | None = None,
) -> SangerReport:
    """執行 Sanger 分析流程 (不碰 GUI, 可在背景執行緒執行)

    Run the Sanger workflow (GUI-free, safe to run in a background thread).

    Args:
        ab1_files (Sequence[Path]): list_ab1_files() 的結果 / ab1 files.
        database (SangerDatabase): 選擇的資料庫設定 / Selected database.
        db_dir (Path): check_sanger_database() 回傳的資料夾 / Database folder.
        output_prefix (Path): choose_output_prefix() 的結果 / Common prefix of the output files.
        tools (dict[str, Path]): 啟動前檢查通過的工具路徑 / Tool paths from the preflight check.
        report (ProgressReporter | None): 進度回報 (文字與完成比例) / Progress callback.

    Returns:
        SangerReport: 分析結果 / Analysis report.
    """

    def progress(step: int, text: str) -> None:
        # 佔位不可命名為 text: 會與 tr() 的第一個參數同名
        message = tr("步驟 {step}/{total} {name}", step=step, total=SANGER_STEPS, name=text)
        logger.info(message)
        if report is not None:
            report(message, (step - 1) / SANGER_STEPS)

    merged_fastq = Path(f"{output_prefix}_merged.fastq")
    trimmed_fastq = Path(f"{output_prefix}_trimmed.fastq")
    trimmed_fasta = Path(f"{output_prefix}_trimmed.fasta")
    blasted_txt = Path(f"{output_prefix}_blasted.txt")
    result_file = Path(f"{output_prefix}.xlsx")
    zh_file = Path(f"{output_prefix}_zh.xlsx")

    progress(1, tr("讀取 {count} 個 ab1 檔", count=len(ab1_files)))
    merge_ab1_to_fastq(ab1_files, merged_fastq)

    progress(2, tr("修剪 primer 與低品質端"))
    trim_with_cutadapt(
        tools["cutadapt"],
        merged_fastq,
        trimmed_fastq,
        Path(f"{output_prefix}_cutadapt.json"),
        get_primer_path(database.primer_file),
    )
    convert_fastq_to_fasta(trimmed_fastq, trimmed_fasta)

    progress(3, tr("BLAST 比對"))
    if trimmed_fasta.stat().st_size == 0:
        # 所有序列都在修剪時被丟棄: blastn 收到空的查詢會報錯, 直接當成沒有任何比對
        blasted_txt.write_text("")
    else:
        run_sanger_blast(tools["blastn"], trimmed_fasta, blasted_txt, db_dir, database.name)

    progress(4, tr("整理結果"))
    table, unmatched = build_sanger_result(blasted_txt, [sanger_sample_id(f) for f in ab1_files])
    table.to_excel(result_file, engine="openpyxl", index=False)

    reference, warnings_ = load_reference(find_latest_ref_file(), get_user_ref_path())
    info = reference.info_notes() if reference is not None else []
    if reference is None:
        zh_path: Path | None = None
    else:
        table_zh = reference.annotate(table).sort_values(by="No")
        table_zh.to_excel(zh_file, engine="openpyxl", index=False)
        zh_path = zh_file

    return SangerReport(
        total=len(ab1_files),
        matched=len(ab1_files) - len(unmatched),
        unmatched=tuple(unmatched),
        result_file=result_file,
        zh_file=zh_path,
        warnings=tuple(warnings_),
        notes=tuple(info),
    )


class Sanger(customtkinter.CTkToplevel):
    """Sanger 分析主視窗

    Sanger analysis main window.
    """

    def __init__(self, *args, **kwargs) -> None:
        """初始化 Sanger 分析視窗

        Initialize Sanger analysis window.

        Args:
            *args: 位置參數 / Positional arguments.
            **kwargs: 關鍵字參數 / Keyword arguments.
        """
        super().__init__(*args, **kwargs)
        self.title(get_window_title("Sanger Analysis - Trim2Sort"))
        self.geometry("500x440")
        self.configure(fg_color=COLORS.PRIMARY_BG)
        self.resizable(False, False)
        self.grid_rowconfigure(0, weight=0)
        self.grid_columnconfigure(0, weight=1)

        # 不可命名為 frame: 那是 tkinter 視窗本身的方法, 會被蓋掉
        self.header_frame = SangerHeaderFrame(master=self)
        self.header_frame.configure(fg_color=COLORS.PRIMARY_BG)
        self.header_frame.grid(row=1, column=0, padx=10, pady=(0, 15))

        self.content_frame = SangerContentFrame(master=self)
        self.content_frame.configure(fg_color=COLORS.PRIMARY_BG, height=470)
        self.content_frame.grid(row=2, column=0, padx=20, pady=0, sticky="nsew")


class SangerHeaderFrame(customtkinter.CTkFrame):
    """Sanger 標題框架

    Sanger header frame.
    """

    def __init__(self, master: tk.Misc, **kwargs) -> None:
        """初始化標題框架

        Initialize header frame.

        Args:
            master: 父視窗 / Parent window.
            **kwargs: 關鍵字參數 / Keyword arguments.
        """
        super().__init__(master, **kwargs)

        my_image = load_app_image()

        logo = customtkinter.CTkLabel(self, image=my_image, text="")
        logo.grid(row=0, column=2, padx=10)

        add_header_links(self)


class SangerContentFrame(customtkinter.CTkFrame):
    """Sanger 內容框架

    Sanger content frame.
    """

    def __init__(self, master: tk.Misc, **kwargs) -> None:
        """初始化內容框架

        Initialize content frame.

        Args:
            master: 父視窗 / Parent window.
            **kwargs: 關鍵字參數 / Keyword arguments.
        """
        super().__init__(master, **kwargs)

        self.samples_path = tk.StringVar()
        self.outputs_path = tk.StringVar()
        self.task: BackgroundTask[SangerReport] | None = None

        self._setup_ui()
        self._restore_state()

    def _restore_state(self) -> None:
        """把上次選的資料庫、樣本與輸出資料夾填回去 (已不存在的資料夾不會填)"""
        state = load_state(SANGER_SECTION, SANGER_FOLDER_KEYS, SANGER_TEXT_KEYS)
        if state.get("database") in SANGER_DATABASES:
            self.database_combobox.set(state["database"])
        if "samples_path" in state:
            self.samples_path.set(state["samples_path"])
            self._show_samples_feedback()
        if "outputs_path" in state:
            self.outputs_path.set(state["outputs_path"])
        self._check_fields()

    def _save_state(self) -> None:
        """記下目前選的資料庫、樣本與輸出資料夾, 下次開視窗時填回去"""
        save_state(
            SANGER_SECTION,
            {
                "database": self.database_combobox.get(),
                "samples_path": self.samples_path.get(),
                "outputs_path": self.outputs_path.get(),
            },
        )

    def _setup_ui(self) -> None:
        """設定使用者介面

        Setup user interface.
        """
        database_info = tk.StringVar(value=tr("步驟 1: 選擇要比對的資料庫"))
        samples_info = tk.StringVar(value=tr("步驟 2: 選擇樣本 (.ab1) 所在的資料夾"))
        outputs_info = tk.StringVar(value=tr("步驟 3: 選擇輸出結果的資料夾"))
        self.instruction = tk.StringVar(value=tr(TEXT.DEFAULT_INSTRUCTION))

        database_info_label = customtkinter.CTkLabel(
            self,
            textvariable=database_info,
            text_color=COLORS.TEXT_PRIMARY,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        database_info_label.grid(row=0, column=0, padx=0, sticky="w")

        self.database_combobox = customtkinter.CTkOptionMenu(
            self,
            values=list(SANGER_DATABASES),
            width=370,
            height=LAYOUT.ENTRY_HEIGHT,
            corner_radius=LAYOUT.CORNER_RADIUS,
            fg_color=COLORS.SECONDARY_BG,
            button_color=COLORS.SECONDARY_BG,
            text_color=COLORS.TEXT_PRIMARY,
            dropdown_fg_color=COLORS.DROPDOWN_BG,
            dropdown_text_color=COLORS.TEXT_PRIMARY,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
            dropdown_font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        self.database_combobox.set(tr("請選擇資料庫"))
        self.database_combobox.grid(row=1, column=0, padx=0, pady=(0, 10), sticky="w")

        samples_info_label = customtkinter.CTkLabel(
            self,
            textvariable=samples_info,
            text_color=COLORS.TEXT_PRIMARY,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        samples_info_label.grid(row=2, column=0, padx=0, sticky="w")

        samples_entry = customtkinter.CTkEntry(
            self,
            textvariable=self.samples_path,
            text_color=COLORS.TEXT_PRIMARY,
            width=370,
            height=LAYOUT.ENTRY_HEIGHT,
            border_width=LAYOUT.BORDER_WIDTH,
            corner_radius=LAYOUT.CORNER_RADIUS,
            fg_color=COLORS.SECONDARY_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        samples_entry.grid(row=3, column=0, padx=0, pady=(0, 10), sticky="w")

        samples_button = customtkinter.CTkButton(
            self,
            width=80,
            height=LAYOUT.BUTTON_HEIGHT,
            border_width=0,
            corner_radius=LAYOUT.CORNER_RADIUS,
            text=tr(TEXT.SELECT),
            fg_color=COLORS.SECONDARY_BG,
            text_color=COLORS.TEXT_PRIMARY,
            hover_color=COLORS.HOVER_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_NORMAL, FONTS.STYLE_BOLD),
            command=self.browse_samples,
        )
        samples_button.grid(row=3, column=1, padx=(10, 0), pady=(0, 10), sticky="w")

        outputs_info_label = customtkinter.CTkLabel(
            self,
            textvariable=outputs_info,
            text_color=COLORS.TEXT_PRIMARY,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        outputs_info_label.grid(row=4, column=0, padx=0, sticky="w")

        outputs_entry = customtkinter.CTkEntry(
            self,
            textvariable=self.outputs_path,
            text_color=COLORS.TEXT_PRIMARY,
            width=370,
            height=LAYOUT.ENTRY_HEIGHT,
            border_width=LAYOUT.BORDER_WIDTH,
            corner_radius=LAYOUT.CORNER_RADIUS,
            fg_color=COLORS.SECONDARY_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
        )
        outputs_entry.grid(row=5, column=0, padx=0, pady=(0, 10), sticky="w")

        outputs_button = customtkinter.CTkButton(
            self,
            width=80,
            height=LAYOUT.BUTTON_HEIGHT,
            border_width=0,
            corner_radius=LAYOUT.CORNER_RADIUS,
            text=tr(TEXT.SELECT),
            fg_color=COLORS.SECONDARY_BG,
            text_color=COLORS.TEXT_PRIMARY,
            hover_color=COLORS.HOVER_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_NORMAL, FONTS.STYLE_BOLD),
            command=self.browse_outputs,
        )
        outputs_button.grid(row=5, column=1, padx=(10, 0), pady=(0, 10), sticky="w")

        instruction_label = customtkinter.CTkLabel(
            self,
            textvariable=self.instruction,
            text_color=COLORS.TEXT_PRIMARY,
            font=(FONTS.FAMILY, FONTS.SIZE_MEDIUM, FONTS.STYLE_BOLD),
            wraplength=LAYOUT.INSTRUCTION_WRAP_PX,
        )
        instruction_label.grid(row=6, column=0, columnspan=2, padx=0, pady=(10, 0), sticky="ew")

        self.progress_bar = customtkinter.CTkProgressBar(
            self,
            height=LAYOUT.PROGRESS_BAR_HEIGHT,
            fg_color=COLORS.SECONDARY_BG,
            progress_color=COLORS.ACCENT,
        )
        self.progress_bar.set(0)
        self.progress_bar.grid(row=7, column=0, columnspan=2, padx=0, pady=(6, 10), sticky="ew")

        self.analyse_button = customtkinter.CTkButton(
            self,
            width=80,
            height=LAYOUT.BUTTON_HEIGHT,
            border_width=0,
            corner_radius=LAYOUT.CORNER_RADIUS,
            text=tr(TEXT.ANALYSE),
            fg_color=COLORS.SECONDARY_BG,
            text_color=COLORS.TEXT_PRIMARY,
            hover_color=COLORS.HOVER_BG,
            font=(FONTS.FAMILY, FONTS.SIZE_NORMAL, FONTS.STYLE_BOLD),
            command=self.analysis,
            state="disabled",
        )
        self.analyse_button.grid(row=8, column=0, columnspan=2, padx=0, sticky="ew")

        self._setup_field_validation()

    def _setup_field_validation(self) -> None:
        """設定欄位驗證

        Setup field validation.
        """
        self.database_combobox.configure(command=self._on_database_chosen)
        self.samples_path.trace_add("write", lambda *_args: self._check_fields())
        self.outputs_path.trace_add("write", lambda *_args: self._check_fields())
        self._check_fields()

    def _on_database_chosen(self, _choice: str) -> None:
        """選了資料庫: 重新檢查欄位並記住這次的選擇"""
        self._check_fields()
        self._save_state()

    def _check_fields(self) -> None:
        """檢查所有必要欄位是否已填寫

        Check if all required fields are filled.
        """
        if self.task is not None and self.task.running:
            return  # 分析進行中按鈕維持停用, 不可被欄位變動重新啟用

        all_filled = (
            self.database_combobox.get() in SANGER_DATABASES
            and bool(self.samples_path.get())
            and bool(self.outputs_path.get())
        )

        if all_filled:
            self.analyse_button.configure(state="normal")
        else:
            self.analyse_button.configure(state="disabled")

    def browse_samples(self) -> None:
        """瀏覽選擇樣本資料夾

        Browse to select samples folder.
        """
        foldername = filedialog.askdirectory()
        if foldername:
            self.samples_path.set(foldername)
            self._show_samples_feedback()
            self._save_state()
        self._check_fields()

    def _show_samples_feedback(self) -> None:
        """選完樣本資料夾就在提示文字顯示找到幾個 ab1 檔, 或問題的第一行原因

        不跳對話框: 使用者可能還沒選完其他欄位; 完整說明在按「開始分析」時才顯示。
        """
        samples_dir = Path(self.samples_path.get())
        try:
            ab1_files = list_ab1_files(samples_dir)
        except SangerInputError as e:
            self.instruction.set(first_line(str(e)))
        except OSError as e:
            logger.error(tr("無法讀取樣本資料夾 {folder}: {error}", folder=samples_dir, error=e))
            self.instruction.set(tr("無法讀取樣本資料夾: {error}", error=e))
        else:
            self.instruction.set(tr("找到 {count} 個 ab1 檔", count=len(ab1_files)))

    def browse_outputs(self) -> None:
        """瀏覽選擇輸出資料夾

        Browse to select outputs folder.
        """
        foldername = filedialog.askdirectory()
        if foldername:
            self.outputs_path.set(foldername)
            self._save_state()
        self._check_fields()

    def analysis(self) -> None:
        """執行 Sanger 分析

        Execute Sanger analysis.

        會擋下分析的檢查都先在這裡做完並以對話框說明, 通過後才把流程交給背景執行緒
        (原本檢查沒過只寫 log 就返回, 畫面上沒有任何反應)。
        """
        if self.task is not None and self.task.running:
            return
        if BackgroundTask.any_running():
            show_warning(tr("上一個分析還在進行"), tr("另一個分析還在執行中, 請等它結束後再開始。"))
            return

        input_folder = Path(self.samples_path.get())
        output_folder = Path(self.outputs_path.get())
        if not input_folder.is_dir() or not output_folder.is_dir():
            logger.error(tr("輸入或輸出資料夾不存在"))
            show_error(tr("資料夾不存在"), tr("樣本或輸出資料夾不存在, 請重新選擇。"))
            return

        database = SANGER_DATABASES.get(self.database_combobox.get())
        if database is None:
            show_error(tr("未選擇資料庫"), tr("請先在「步驟 1」選擇資料庫。"))
            return

        try:
            ab1_files = list_ab1_files(input_folder)
            db_dir = check_sanger_database(database)
        except SangerInputError as e:
            logger.error(str(e))
            show_error(tr("無法開始分析"), str(e))
            return

        tool_statuses = check_tools(SANGER_TOOLS)
        problems = format_problems(tool_statuses)
        if problems:
            show_error(tr("工具檢查失敗"), problems)
            return

        # 檢查都通過了才記住這次的選擇: 沒過的組合 (例如缺資料庫) 不值得下次填回去
        self._save_state()

        output_prefix = choose_output_prefix(output_folder, len(ab1_files), datetime.now())
        write_versions_file(
            Path(f"{output_prefix}_versions.txt"),
            tool_statuses,
            parameters={
                tr("樣本數"): len(ab1_files),
                tr("Primer 檔"): database.primer_file,
                tr("品質修剪門檻"): SANGER_QUALITY_CUTOFF,
                tr("資料庫"): f"{database.name} ({db_dir})",
                tr("中文名對照表 (ref)"): find_latest_ref_file() or tr("未設定"),
            },
        )
        tools = tool_paths(tool_statuses)

        self.task = BackgroundTask(
            self,
            work=lambda report, _cancel: run_sanger_analysis(
                ab1_files, database, db_dir, output_prefix, tools, report
            ),
            on_progress=self._on_progress,
            on_done=self._on_analysis_done,
            on_error=self._on_analysis_error,
            on_cancelled=lambda: self._reset_after_analysis(tr("分析已取消")),
        )
        self.analyse_button.configure(state="disabled")
        self.progress_bar.set(0)
        self.instruction.set(tr("開始分析 {count} 個樣本", count=len(ab1_files)))
        self.task.start()

    def _on_progress(self, text: str, fraction: float | None) -> None:
        """更新提示文字與進度條; fraction 為 None (這一步無法估計) 時進度條維持原值"""
        self.instruction.set(text)
        if fraction is not None:
            self.progress_bar.set(min(max(fraction, 0.0), 1.0))

    def _reset_after_analysis(self, text: str, succeeded: bool = False) -> None:
        """分析結束後把按鈕、提示文字與進度條復原; 成功時進度條填滿, 其他情況歸零"""
        self.analyse_button.configure(state="normal")
        self.progress_bar.set(1 if succeeded else 0)
        self.instruction.set(text)

    def _on_analysis_done(self, report: SangerReport) -> None:
        """分析完成: 顯示總結 (原本成功時畫面沒有任何提示)"""
        has_result = report.matched > 0
        self._reset_after_analysis(tr("分析結束"), succeeded=has_result)
        summary = report.summary()
        logger.info(tr("分析結束:\n{summary}", summary=summary))
        if report.all_ok:
            messagebox.showinfo(tr("分析完成"), summary)
        else:
            show_warning(tr("分析結束, 但有需要注意的項目"), summary)
        if has_result:
            ask_open_folder(report.result_file.parent)

    def _on_analysis_error(self, error: BaseException) -> None:
        """分析流程出錯"""
        self._reset_after_analysis(tr("分析失敗"))
        logger.error(tr("Sanger 分析過程發生錯誤: {error}", error=error))
        show_error(
            tr("分析失敗"),
            tr(
                "Sanger 分析失敗, 詳細內容請看 logs/trim2sort.log\n\n{detail}",
                detail=describe_error(error),
            ),
        )
