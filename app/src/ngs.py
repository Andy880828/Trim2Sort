"""NGS(次世代定序)分析模組

NGS (Next Generation Sequencing) analysis module.
"""

from collections.abc import Callable, Mapping, Sequence
import copy
import ctypes
import dataclasses
from dataclasses import dataclass, field
from datetime import datetime
from enum import StrEnum
import json
import os
from pathlib import Path
import re
import shutil
import tempfile
import threading
import time
from typing import cast

import natsort
import numpy as np
import pandas as pd

from src.primers import (
    DEFAULT_SET,
    FORWARD_LABEL,
    REVERSE_LABEL,
    PrimerSet,
    display_name,
    ngs_adapters,
    normalize_sequence,
)
from src.run_config import (
    RecordedSample,
    RunSettings,
    absolute,
    write_run_file,
)
from src.sample_info import SampleInfo, load_sample_info
from src.utils.background import PreflightError, ProgressReporter, TaskCancelled
from src.utils.excel_utils import (
    STAT_DUPE,
    STAT_FILTERED,
    STAT_NO_HIT,
    Reference,
    highlight_row,
    load_reference,
)
from src.utils.i18n import N_, join_items, tr
from src.utils.logger_utils import get_logger
from src.utils.path_utils import (
    blast_path_problem,
    find_latest_ref_file,
    get_user_ref_path,
    is_windows,
)
from src.utils.subprocess_utils import WORKER_THREADS, describe_error, run_command
from src.utils.tools import (
    ToolStatus,
    check_tools,
    format_problems,
    tool_paths,
    write_versions_file,
)

logger = get_logger(__name__)

# NGS 流程需要的外部工具 (名稱對應 dependencies/tools.toml); 啟動前檢查與版本記錄都以此為準
NGS_TOOLS = ("cutadapt", "vsearch", "blastn")


class NGSConfig:
    """NGS 分析設定

    NGS analysis configuration.
    """

    def __init__(self) -> None:
        """初始化 NGS 設定

        Initialize NGS configuration.
        """
        # 正反向都是 5'→3' (訂購方向); 修剪時的反向互補由 primers.ngs_adapters 產生
        self.primer_set: PrimerSet = DEFAULT_SET
        self.quality_threshold: int = 20
        self.length_threshold: int = 150
        self.ref_path: str = find_latest_ref_file()
        # 樣本資訊表 (src/sample_info.py) 的路徑; 空字串 = 沒有使用
        self.sample_info_path: str = ""


def validate_config_values(
    forward_primer: str, reverse_primer: str, quality_text: str, length_text: str
) -> tuple[str, str, int, int]:
    """檢查設定對話框輸入的值, 回傳整理後的 (forward, reverse, 品質門檻, 長度門檻)

    Validate the values entered in the config window.

    Raises:
        ValueError: 有欄位無效, 訊息為可直接顯示給使用者的中文 / Invalid input.
    """
    primers = [
        normalize_sequence(FORWARD_LABEL, forward_primer),
        normalize_sequence(REVERSE_LABEL, reverse_primer),
    ]
    quality = parse_threshold(N_("品質門檻"), quality_text)
    length = parse_threshold(N_("長度門檻"), length_text)
    return primers[0], primers[1], quality, length


def parse_threshold(label: str, text: str) -> int:
    """設定對話框的門檻欄 (NGS 與 Sanger 共用): 非負整數; label 是 N_() 標記的欄位名稱

    Raises:
        ValueError: 不是整數或為負數, 訊息可直接顯示給使用者 / Invalid input.
    """
    try:
        value = int(str(text).strip())
    except ValueError:
        raise ValueError(
            tr("{label}須為整數（目前：{entered}）", label=tr(label), entered=text)
        ) from None
    if value < 0:
        raise ValueError(tr("{label} 不可為負數：{value}", label=tr(label), value=value))
    return value


# 合併門檻沿用原流程 usearch 12 的 fastq_mergepairs 預設值 (vsearch 自己的預設較寬鬆),
# 讓換成 vsearch 前後的結果可以直接比較; 2026-12 以 3 個樣本比對, 物種清單完全相同。
VSEARCH_MERGE_OPTIONS = (
    "--fastq_maxdiffs",
    "5",  # usearch 預設 5, vsearch 預設 10
    "--fastq_maxdiffpct",
    "10",  # usearch 預設重疊區相似度 90%, vsearch 預設不限
    "--fastq_minovlen",
    "16",  # usearch 預設 16, vsearch 預設 10
    "--fastq_allowmergestagger",  # usearch 預設會合併交錯的配對, vsearch 預設丟棄
)
# 刻意不加 --fastq_truncqual 2 / --fastq_minlen 64 來對應 usearch 的 fastq_trunctail 2:
# usearch 只截掉「尾端連續」的低品質鹼基, vsearch 的 truncqual 是在「第一個」低品質鹼基就截斷,
# read 中段只要有一個 Q2 就會被截到不足 64 而丟棄 (實測 3CH 樣本因此少合併 6.5% 的 read;
# 拿掉後兩者合併數完全相同)。太短的 read 本來就湊不出 16 bp 重疊, 不需要另外過濾。
# 沿用 usearch -unoise3 的預設值
UNOISE_MINSIZE = "8"
UNOISE_ALPHA = "2.0"
# 沿用 usearch -otutab 的預設相似度門檻
OTUTAB_IDENTITY = "0.97"
# 每條 ZOTU 保留的 BLAST 比對筆數 (blastn -max_target_seqs); 彙整表的方法段落也從這裡取
BLAST_MAX_TARGET_SEQS = 3


# 流程各步驟的輸出資料夾, 依執行順序 (唯一決定點)
OUTPUT_FOLDERS = (
    "A_primer_trimming",
    "B_merged",
    "C_quality",
    "D_length",
    "E_uniques",
    "F_OTUs",
    "G_OTUtable",
    "H_blasts",
    "I_sorted_blasts",
)

# 全部樣本跑完後寫在輸出資料夾根目錄的跨樣本彙整檔 (內容見 src/summary.py) 與報告 (src/report.py);
# 開始分析時與步驟資料夾一起清掉, 避免上一次的彙整與報告被當成這一次的
SUMMARY_XLSX = "summary.xlsx"
SUMMARY_CSV = "summary_long.csv"
REPORT_HTML = "report.html"
SUMMARY_FILES = (SUMMARY_XLSX, SUMMARY_CSV, REPORT_HTML)

# 各步驟的名稱 (N_ 標記, 顯示時用 tr()), 順序與 OUTPUT_FOLDERS 一一對應
_STEP_LABELS = (
    N_("修剪 Primers"),
    N_("合併配對序列"),
    N_("品質控制"),
    N_("過濾長度"),
    N_("序列去重"),
    N_("建立 ZOTU"),
    N_("建立 OTU 表格"),
    N_("BLAST 比對"),
    N_("整理結果"),
)


@dataclass(frozen=True)
class NGSStep:
    """流程的一個步驟: letter 是輸出資料夾開頭的字母, label 是 N_ 標記過的名稱 (顯示前要 tr())"""

    letter: str
    label: str
    folder: str


# 流程步驟的唯一決定點: 由 OUTPUT_FOLDERS 與步驟名稱組成; run_analysis 與介面都從這裡取
NGS_STEPS: tuple[NGSStep, ...] = tuple(
    NGSStep(folder[0], label, folder)
    for folder, label in zip(OUTPUT_FOLDERS, _STEP_LABELS, strict=True)
)

# 可當作樣本輸入的副檔名; 只有修剪 (cutadapt) 會讀原始檔, 它能直接讀 .gz
SEQUENCE_SUFFIXES = (".fastq", ".fq", ".fastq.gz", ".fq.gz")

# Identity 低於此值的比對標記為 *FILTERED*
IDENTITY_THRESHOLD = 97

BLAST_COLUMNS = ["OTU", "Identity", "Coverage", "Scientific_name", "Accession_number"]
RESULT_COLUMNS = [
    "OTU",
    "Identity",
    "Coverage",
    "Scientific_name",
    "Stat",
    "Reads",
    "Ratio",
    "Accession_number",
]

# 檔名中標示 R1 / R2 的寫法: 前後不是英數字的 R1 / R2 (例: _R1.fastq, .R1.clean.fastq)
_MATE_TOKEN = re.compile(r"(?<![A-Za-z0-9])R([12])(?![A-Za-z0-9])")
# 另一種常見寫法: 檔名結尾的 _1 / _2 (例: sample_1.fastq)
_MATE_SUFFIX = re.compile(r"(?<=[._-])([12])$")


class SamplePairingError(ValueError):
    """樣本檔案無法配成 R1 / R2, 訊息為可直接顯示給使用者的中文

    problems 是逐項的原因 (每個有問題的檔案一項), 供介面在空間有限的地方只顯示第一項。
    """

    def __init__(self, message: str, problems: Sequence[str] = ()) -> None:
        super().__init__(message)
        self.problems = tuple(problems) or (message,)


class OutputFolderError(OSError):
    """輸出資料夾無法清空, 訊息為可直接顯示給使用者的中文"""


class EmptyResultError(Exception):
    """某個步驟之後沒有剩下任何序列 (不是程式錯誤, 是這個樣本沒有資料可往下做)"""


class PrimerOrientationError(ValueError):
    """反向 Primer 在 R2 開頭幾乎都找不到: 多半是照 5.0 以前的填法填成了反向互補 (訊息可直接顯示)"""


# 反向 Primer 在 R2 開頭被找到的對數, 少於正向 Primer 在 R1 開頭被找到的這個比例時, 當成方向填反而停下。
# 實測 3CH (2026-12-13): 填對時 14933 / 14921 (100%); 反向填成反向互補時 0 / 14921 (0%),
# 而且分析照樣跑完、物種少一種、讀數少 3% (沒有任何錯誤)。10% 離兩邊都很遠, 只用來擋這種填法錯誤。
REVERSE_PRIMER_MIN_RATIO = 0.1


@dataclass(frozen=True)
class Sample:
    """一個樣本的配對輸入檔"""

    name: str
    r1: Path
    r2: Path


class SampleStatus(StrEnum):
    """樣本的分析結果, 分類依據是「使用者接下來該做什麼」"""

    OK = N_("完成")  # 不用做任何事
    EMPTY = N_("沒有結果")  # 流程沒出錯, 但這個樣本沒有資料: 檢查樣本或 Primer 設定
    FAILED = N_("失敗")  # 流程出錯: 看 log


@dataclass(frozen=True)
class SpeciesShare:
    """一個物種在結果表中的讀數 (重點摘要用)

    chinese_name 取自這次分析使用的對照表; 查不到 (或沒有對照表) 是 None, 不是空字串。
    """

    scientific_name: str
    chinese_name: str | None
    reads: int


@dataclass(frozen=True)
class SampleOutcome:
    """單一樣本的結果與原因

    後六個欄位只在 status 為 OK 時有值; None 代表「沒有算」, 不是 0。
    otus: 結果表 OTU 欄的不重複值個數, 也就是 ZOTU 數 (同一條 ZOTU 在結果表可能佔好幾列: BLAST 每條取
        前 3 筆, 還有 *DUPE*; 這些只算一條。*NO HIT*、*FILTERED* 的 ZOTU 也是存在的序列, 都算)。
    species: 通過 Identity 門檻 (IDENTITY_THRESHOLD) 的不同學名數。結果表 Stat 欄為空白的列才是
        通過門檻的代表列 (*DUPE* 是同一條 ZOTU 的其他比對, *FILTERED* 未達門檻, *NO HIT* 沒有比對);
        只數代表列的 Scientific_name, 去重, 並排除 BLAST 查不到物種名時的 "N/A" 與空值。
    reads: 結果表 Reads 欄的總和 (沒有讀數的列不計)。
    result_file: 該樣本的結果檔; 有中文名版本時指向它, 否則是不含中文名的版本。
    no_hit_reads: Stat 為 *NO HIT* 的列的讀數總和 (量出來是 0 就是 0)。
    top_species: 讀數最多的物種, 至多 TOP_SPECIES_COUNT 個, 由多到少; 定義見 summarize_result()。
    stopped_at: 沒有完成的樣本停在哪一步 (OUTPUT_FOLDERS 的資料夾名稱); 完成的樣本為 None。
        彙整表的各步讀數靠它決定從哪一步起寫「—」。
    """

    sample: str
    status: SampleStatus
    detail: str = ""
    otus: int | None = None
    species: int | None = None
    reads: int | None = None
    result_file: Path | None = None
    no_hit_reads: int | None = None
    top_species: tuple[SpeciesShare, ...] | None = None
    stopped_at: str | None = None


@dataclass(frozen=True)
class AnalysisReport:
    """整次分析的結果"""

    outcomes: tuple[SampleOutcome, ...]
    warnings: tuple[str, ...]  # 不屬於單一樣本的注意事項 (例如沒有產生中文名版本)
    result_dir: Path
    # 單純的提醒 (例如對照表該更新了): 會顯示在總結裡, 但不把「全部完成」變成警告
    notes: tuple[str, ...] = ()
    # 跨樣本彙整檔 (NGSRun.run 寫出); 沒有產生時為 None, 原因寫在 warnings
    summary_xlsx: Path | None = None
    summary_csv: Path | None = None
    # 報告 (彙整成功後寫出); 沒有產生時為 None, 原因寫在 warnings
    report_html: Path | None = None

    @property
    def all_ok(self) -> bool:
        """是否每個樣本都完成且沒有任何注意事項"""
        return not self.warnings and all(o.status is SampleStatus.OK for o in self.outcomes)

    def summary(self) -> str:
        """給使用者看的中文總結"""
        counts = dict.fromkeys(SampleStatus, 0)
        for outcome in self.outcomes:
            counts[outcome.status] += 1
        breakdown = join_items(f"{tr(status.value)} {count}" for status, count in counts.items())
        lines = [
            tr("共 {total} 個樣本：{breakdown}", total=len(self.outcomes), breakdown=breakdown)
        ]
        for status in (SampleStatus.FAILED, SampleStatus.EMPTY):
            for outcome in self.outcomes:
                if outcome.status is status:
                    lines.append(
                        tr(
                            "● {sample} {status}: {detail}",
                            sample=outcome.sample,
                            status=tr(status.value),
                            detail=outcome.detail,
                        )
                    )
        lines.extend(f"※ {warning}" for warning in self.warnings)
        lines.extend(f"・ {note}" for note in self.notes)
        if counts[SampleStatus.OK]:
            lines.append(tr("結果位於：{path}", path=self.result_dir))
        if counts[SampleStatus.FAILED]:
            lines.append(tr("失敗的詳細原因請看 app/logs/trim2sort.log"))
        return "\n".join(lines)


def list_sequence_files(samples_dir: Path) -> list[Path]:
    """列出樣本資料夾內的序列檔 (依檔名自然排序)"""
    return natsort.natsorted(
        f
        for f in samples_dir.iterdir()
        if f.is_file() and f.name.lower().endswith(SEQUENCE_SUFFIXES)
    )


def _split_mate(file: Path) -> tuple[str, str, str] | None:
    """把檔名拆成 (R1/R2 標記之前, "1" 或 "2", 標記之後); 找不到標記時回傳 None"""
    name = file.name
    stem = name
    for suffix in SEQUENCE_SUFFIXES:
        if name.lower().endswith(suffix):
            stem = name[: -len(suffix)]
            break
    # 檔名中出現多個 R1 / R2 時以最後一個為準 (樣本名本身可能含 R1)
    matches = list(_MATE_TOKEN.finditer(stem)) or list(_MATE_SUFFIX.finditer(stem))
    if not matches:
        return None
    match = matches[-1]
    return name[: match.start()], match.group(1), name[match.end() :]


def pair_samples(files: Sequence[Path]) -> list[Sample]:
    """依檔名把序列檔配成 R1 / R2

    Pair sequence files into R1 / R2 by file name.

    以「去掉 R1 / R2 標記後檔名完全相同」作為同一個樣本的依據, 不依賴檔案在資料夾中的排列順序;
    任何檔案配不上都整批拒絕, 因為靜靜跳過或錯位會讓讀數算到別的樣本頭上。
    樣本名稱取 R1 / R2 標記之前的部分 (例: `Site.1_R1.fastq` → `Site.1`)。

    Args:
        files (Sequence[Path]): 序列檔列表 / Sequence files.

    Returns:
        list[Sample]: 配對後的樣本 (依名稱自然排序) / Paired samples.

    Raises:
        SamplePairingError: 沒有檔案、有檔案配不上, 或樣本名稱重複 / Unpaired files or duplicate names.
    """
    if not files:
        raise SamplePairingError(
            tr(
                "資料夾內沒有序列檔（支援的副檔名：{suffixes}）。",
                suffixes=join_items(SEQUENCE_SUFFIXES),
            )
        )

    problems: list[str] = []
    groups: dict[tuple[str, str], dict[str, Path]] = {}
    for file in files:
        parts = _split_mate(file)
        if parts is None:
            problems.append(tr("{name}：檔名中找不到 R1／R2（或結尾的 _1／_2）", name=file.name))
            continue
        prefix, mate, rest = parts
        mates = groups.setdefault((prefix, rest), {})
        if mate in mates:
            problems.append(tr("{name}：與 {other} 重複", name=file.name, other=mates[mate].name))
        mates[mate] = file

    samples: list[Sample] = []
    for (prefix, _rest), mates in groups.items():
        if set(mates) != {"1", "2"}:
            only = next(iter(mates.values()))
            missing = "R2" if "1" in mates else "R1"
            problems.append(
                tr("{name}：找不到對應的 {missing} 檔", name=only.name, missing=missing)
            )
            continue
        name = prefix.rstrip("._- ")
        if not name:
            problems.append(tr("{name}：R1／R2 標記之前沒有樣本名稱", name=mates["1"].name))
            continue
        samples.append(Sample(name=name, r1=mates["1"], r2=mates["2"]))

    names = [sample.name for sample in samples]
    for name in sorted({n for n in names if names.count(n) > 1}):
        problems.append(tr("有多組檔案的樣本名稱都是「{name}」，輸出會互相覆蓋", name=name))

    if problems:
        raise SamplePairingError(
            tr(
                "以下檔案無法配成 R1／R2，請修正檔名或移出樣本資料夾後再分析：\n\n{problems}",
                problems="\n".join(problems),
            ),
            problems,
        )
    return natsort.natsorted(samples, key=lambda sample: sample.name)


def prepare_output_folders(outputs_dir: Path) -> dict[str, Path]:
    """清空並建立各步驟的輸出資料夾, 並刪掉上一次的彙整檔 (SUMMARY_FILES)

    Clear and create the per-step output folders and remove the previous summary files.

    清不掉 (最常見是上一次的 xlsx 還開在 Excel 裡) 就整個停下來:
    殘留的舊檔會讓使用者把上一次的結果當成這一次的。

    Raises:
        OutputFolderError: 有檔案或資料夾刪不掉 / Something could not be removed.
    """
    failed: list[str] = []
    folders: dict[str, Path] = {}
    for name in OUTPUT_FOLDERS:
        folder = outputs_dir / name
        if folder.exists():
            shutil.rmtree(folder, onexc=lambda _func, path, _exc: failed.append(str(path)))
        folders[name] = folder
    for name in SUMMARY_FILES:
        try:
            (outputs_dir / name).unlink(missing_ok=True)
        except OSError:
            failed.append(str(outputs_dir / name))
    if failed:
        extra = tr("\n… 另有 {extra} 個", extra=len(failed) - 10) if len(failed) > 10 else ""
        raise OutputFolderError(
            tr(
                "以下檔案無法刪除，請先關閉使用中的程式（如 Excel）再試：\n\n{files}",
                files="\n".join(failed[:10]) + extra,
            )
        )
    for folder in folders.values():
        folder.mkdir(parents=True, exist_ok=True)
    return folders


def get_database_name(selector: str) -> str:
    """把下拉選單顯示的名稱轉成實際的資料庫名稱 (去掉合併型資料庫的前綴)"""
    return selector.removeprefix("(Combined) ")


def scan_databases(database_dir: Path) -> list[str]:
    """列出資料庫資料夾內可選的資料庫名稱 (下拉選單用)

    .nal 顯示為 "(Combined) 名稱", .ndb 顯示為檔名; 排除 .NN.ndb 附屬檔。
    舊格式 (BLAST 資料庫第 4 版, 沒有 .ndb) 以 .nin 辨識: 舊版 Sanger 接受這種資料庫, 實驗室原有的
    db-12S 可能就是, 升級後要仍然選得到 (blastn 2.17.0 實測讀得了第 4 版)。分卷 (.NN.nin) 由它的 .nal 代表。

    Raises:
        OSError: 資料夾讀不到 / Folder cannot be read.
    """
    names: list[str] = []
    for file_path in database_dir.iterdir():
        if not file_path.is_file():
            continue
        if file_path.suffix == ".nal":
            names.append(f"(Combined) {file_path.stem}")
        elif (file_path.suffix == ".ndb" and not re.search(r"\.\d{2}\.ndb$", file_path.name)) or (
            file_path.suffix == ".nin"
            and not re.search(r"\.\d{2}\.nin$", file_path.name)
            and not file_path.with_suffix(".ndb").exists()
        ):
            names.append(file_path.stem)
    return names


# 預讀的檔案副檔名。依據: BLAST+ 資料庫格式 (v5), blastn 比對時用到
#   .nsq 序列 (佔絕大部分大小, 掃描比對主要讀它)、.nin 索引、.nhr 標頭 (輸出比對結果時讀)、
#   .nog / .ndb / .not / .nos / .nto / .ntf 序號對應與物種對應等 metadata (很小, 順便讀)。
# 另外 taxdb.btd / taxdb.bti 在輸出學名 (sscinames) 時讀。
# 沒有用 Process Monitor 等工具實測 blastn 實際開了哪些檔; 讀多了只是多佔一點快取, 不影響結果。
DATABASE_EXTENSIONS = ("nsq", "nin", "nhr", "nog", "ndb", "not", "nos", "nto", "ntf")
TAXDB_FILES = ("taxdb.btd", "taxdb.bti")
WARM_CHUNK_BYTES = 8 * 1024 * 1024
WARM_REPORT_INTERVAL = 0.1  # 秒


def _alias_members(nal: Path) -> list[str]:
    """解析 .nal 別名檔 DBLIST 列出的資料庫名稱 (可加雙引號)"""
    names: list[str] = []
    for line in nal.read_text(encoding="utf-8", errors="replace").splitlines():
        if line.startswith("DBLIST"):
            names += [q or u for q, u in re.findall(r'"([^"]*)"|(\S+)', line[len("DBLIST") :])]
    return names


def database_files(database_dir: Path, selector: str) -> list[Path]:
    """這個資料庫比對時會讀到的檔案 (序列、索引、標頭等各分卷檔), 找不到任何檔案回傳空清單

    selector 是 scan_databases() 回傳的名稱。"(Combined) 名稱" 對應 .nal 別名檔: 解析 DBLIST,
    成員若又是別名檔就遞迴展開 (已展開過的略過, 防止循環); 單一資料庫則是 `名稱.副檔名` 與分卷
    `名稱.NN.副檔名` 的各檔。副檔名見 DATABASE_EXTENSIONS。資料庫資料夾有 taxdb 時一併列入。

    Raises:
        OSError: 資料夾或別名檔讀不到 / Folder or alias file cannot be read.
    """
    present = {f.name: f for f in database_dir.iterdir() if f.is_file()}
    found: dict[str, Path] = {}

    def add_files(name: str) -> None:
        pattern = re.compile(rf"{re.escape(name)}(\.\d{{2}})?\.({'|'.join(DATABASE_EXTENSIONS)})")
        found.update({n: f for n, f in present.items() if pattern.fullmatch(n)})

    def expand(name: str, seen: set[str]) -> None:
        if f"{name}.nal" not in present:
            add_files(name)
        elif name not in seen:  # 已展開過的別名檔略過, 防止循環
            seen.add(name)
            for member in _alias_members(present[f"{name}.nal"]):
                expand(member, seen)

    name = get_database_name(selector)
    if not selector.startswith("(Combined) "):
        add_files(name)
    elif f"{name}.nal" in present:
        expand(name, set())
    if found:
        found.update({n: present[n] for n in TAXDB_FILES if n in present})
    return [found[name] for name in sorted(found)]


# 資料庫檔案總大小超過實體記憶體的這個比例就不預讀: 檔案快取放不下的話, 預讀只會讓硬碟白忙,
# 並把其他程式的快取擠掉; 前面讀的還會被後面的擠出去, 比對時一樣要重讀。
WARM_MEMORY_RATIO = 0.5


def total_physical_memory() -> int | None:
    """實體記憶體總量 (位元組); 取不到時回傳 None, 不當成 0

    Windows 用 GlobalMemoryStatusEx; macOS 與 Linux 用 sysconf 的實體頁數乘以頁大小。
    """
    if not is_windows():
        sysconf = getattr(os, "sysconf", None)  # Windows 的 os 沒有這個函式
        if sysconf is None:
            return None
        try:
            pages = int(sysconf("SC_PHYS_PAGES"))
            page_size = int(sysconf("SC_PAGE_SIZE"))
        except (ValueError, OSError):
            return None
        # sysconf 取不到時回 -1, 不可當成有效數字
        return pages * page_size if pages > 0 and page_size > 0 else None

    class MemoryStatus(ctypes.Structure):
        _fields_ = (
            ("dwLength", ctypes.c_ulong),
            ("dwMemoryLoad", ctypes.c_ulong),
            ("ullTotalPhys", ctypes.c_ulonglong),
            ("ullAvailPhys", ctypes.c_ulonglong),
            ("ullTotalPageFile", ctypes.c_ulonglong),
            ("ullAvailPageFile", ctypes.c_ulonglong),
            ("ullTotalVirtual", ctypes.c_ulonglong),
            ("ullAvailVirtual", ctypes.c_ulonglong),
            ("ullAvailExtendedVirtual", ctypes.c_ulonglong),
        )

    try:
        status = MemoryStatus()
        status.dwLength = ctypes.sizeof(MemoryStatus)
        if not ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(status)):  # type: ignore[attr-defined]
            return None
        return int(status.ullTotalPhys) or None
    except (AttributeError, OSError):
        return None


def should_warm(database_bytes: int, memory_bytes: int | None) -> bool:
    """要不要預讀: 資料庫大小超過 WARM_MEMORY_RATIO 倍的實體記憶體就不預讀; 取不到記憶體時照常預讀"""
    if memory_bytes is None:
        return True
    return database_bytes <= memory_bytes * WARM_MEMORY_RATIO


def warm_database(
    files: Sequence[Path],
    cancel: threading.Event | None = None,
    report: Callable[[int, int], None] | None = None,
) -> int:
    """循序把檔案讀過一遍 (固定大小區塊, 讀了就丟), 讓作業系統先把資料放進檔案快取; 回傳讀了多少位元組

    只讀不寫, 不啟動任何外部程式。cancel 被 set 時在下一個區塊前停止, 回傳已讀的量 (不丟例外)。
    report(已讀位元組, 總位元組) 最多約每 WARM_REPORT_INTERVAL 秒呼叫一次, 結束時再呼叫一次。
    單一檔案讀取失敗記 log 後繼續下一個; 總位元組取自讀取前的檔案大小, 讀不到大小的檔案不計。
    """
    sizes: dict[Path, int] = {}
    for path in files:
        try:
            sizes[path] = path.stat().st_size
        except OSError as e:
            logger.warning(tr("預讀略過 {name}：{error}", name=path.name, error=describe_error(e)))
    total = sum(sizes.values())
    done = 0
    last_report = time.monotonic()

    def notify(force: bool = False) -> None:
        nonlocal last_report
        now = time.monotonic()
        if report is not None and (force or now - last_report >= WARM_REPORT_INTERVAL):
            last_report = now
            report(done, total)

    for path in sizes:
        try:
            with path.open("rb", buffering=0) as handle:
                while not (cancel is not None and cancel.is_set()):
                    chunk = handle.read(WARM_CHUNK_BYTES)
                    if not chunk:
                        break
                    done += len(chunk)
                    notify()
        except OSError as e:
            logger.warning(tr("預讀失敗 {name}：{error}", name=path.name, error=describe_error(e)))
        if cancel is not None and cancel.is_set():
            break
    notify(force=True)
    return done


def has_taxdb(database_dir: Path) -> bool:
    """資料庫資料夾內是否有物種名稱資料 (taxdb.btd 與 taxdb.bti 都在); 沒有時學名會是 N/A"""
    return (database_dir / "taxdb.btd").exists() and (database_dir / "taxdb.bti").exists()


def blast_database_problem(database_dir: Path, selector: str) -> tuple[str, str] | None:
    """開始前檢查選到的 BLAST 資料庫 (NGS 與 Sanger 共用); 有問題回傳 (標題, 說明), 沒問題回傳 None

    selector 是 scan_databases() 回傳的其中一個。路徑 BLAST 讀不到時一定要在開始前擋下:
    否則要跑到 BLAST 步驟才失敗 (NGS 前面幾分鐘白做), 錯誤訊息還是亂碼。
    """
    name = get_database_name(selector)
    if not any((database_dir / f"{name}{ext}").is_file() for ext in (".nal", ".ndb", ".nin")):
        return (
            tr("找不到 BLAST 資料庫"),
            tr(
                "在 BLAST 資料庫資料夾中找不到 {name}：\n{directory}\n請重新選擇資料庫。",
                name=name,
                directory=database_dir,
            ),
        )
    # 路徑 BLAST 讀不到 (Windows 上含中文): 判斷與文字只在 path_utils.blast_path_problem, 與欄位上的即時檢查相同
    return blast_path_problem(database_dir, tr("BLAST 資料庫資料夾"))


def find_previous_outputs(outputs_dir: Path) -> list[str]:
    """輸出資料夾內開始分析時會被清除的東西: 步驟資料夾 (依流程順序), 再來是彙整檔與報告

    與 prepare_output_folders 刪的範圍相同 (OUTPUT_FOLDERS 加 SUMMARY_FILES): 只剩彙整表或報告的
    資料夾也要提醒, 否則它們會在沒有任何提示下被刪掉。
    """
    return [name for name in (*OUTPUT_FOLDERS, *SUMMARY_FILES) if (outputs_dir / name).exists()]


@dataclass(frozen=True)
class SampleFiles:
    """一個樣本在各步驟的輸入與輸出路徑

    每個步驟要讀寫哪個檔案都在這裡由樣本決定, 不再靠「列舉資料夾後取第幾個」來對應。
    """

    sample: Sample
    trim_report: Path
    trimmed_r1: Path
    trimmed_r2: Path
    merged: Path
    quality: Path
    length: Path
    uniques: Path
    zotus: Path
    otu_table: Path
    otu_map: Path
    blast: Path
    xlsx: Path
    xlsx_zh: Path

    @classmethod
    def plan(cls, sample: Sample, folders: dict[str, Path]) -> "SampleFiles":
        """由樣本推導出各步驟的檔案路徑"""
        trimmed_r1 = folders["A_primer_trimming"] / f"{sample.r1.name}_TRIMMED_R1.fastq"
        merged = folders["B_merged"] / f"{trimmed_r1.name}_merged.fastq"
        quality = folders["C_quality"] / f"{merged.name}_QUAL.fastq"
        length = folders["D_length"] / f"{quality.name}_LENG.fasta"
        uniques = folders["E_uniques"] / f"{length.name}_UNIQ.fasta"
        zotus = folders["F_OTUs"] / f"{uniques.name}_ZOTU.fasta"
        return cls(
            sample=sample,
            trim_report=folders["A_primer_trimming"] / "report" / f"{sample.name}.cutadapt.json",
            trimmed_r1=trimmed_r1,
            trimmed_r2=folders["A_primer_trimming"] / f"{sample.r2.name}_TRIMMED_R2.fastq",
            merged=merged,
            quality=quality,
            length=length,
            uniques=uniques,
            zotus=zotus,
            otu_table=folders["G_OTUtable"] / f"{zotus.name}_table.txt",
            otu_map=folders["G_OTUtable"] / f"{zotus.name}_map.txt",
            blast=folders["H_blasts"] / f"{zotus.name}_blasted.txt",
            xlsx=folders["I_sorted_blasts"] / f"{sample.name}.xlsx",
            xlsx_zh=folders["I_sorted_blasts"] / f"{sample.name}_zh_added.xlsx",
        )


def read_blast_table(path: Path) -> pd.DataFrame:
    """讀取 blastn 的表格輸出; 沒有任何比對時回傳空表

    keep_default_na=False: BLAST 查不到物種名時輸出的文字就是 "N/A",
    讓 pandas 自動轉成缺值的話, Excel 裡會變成看不出原因的 "nan"。
    """
    if path.stat().st_size == 0:
        empty = pd.DataFrame(columns=pd.Index(BLAST_COLUMNS))
        return empty.astype({"Identity": float, "Coverage": float})
    return pd.read_csv(
        path, sep="\t", header=None, names=BLAST_COLUMNS, encoding="utf-8", keep_default_na=False
    )


def read_otu_table(path: Path) -> pd.DataFrame:
    """讀取 OTU 表格 (第一列是標題)"""
    return pd.read_csv(
        path, sep="\t", header=None, names=["OTU", "Reads"], skiprows=1, encoding="utf-8"
    )


def build_result_table(blast: pd.DataFrame, reads: pd.DataFrame) -> pd.DataFrame:
    """把 BLAST 比對結果與 ZOTU 讀數整理成輸出表格

    Combine BLAST hits and ZOTU read counts into the result table.

    每條 ZOTU 最多有三筆比對 (blastn -max_target_seqs 3):
    - Identity 達門檻的第一筆是代表列, 帶 Reads 與 Ratio; 其餘物種名不同的列標 *DUPE*。
    - 沒有任何一筆達門檻的 ZOTU, 第一筆帶 Reads 並標 *FILTERED*。
    - 有讀數但 BLAST 完全沒有比對的 ZOTU 標 *NO HIT* —— 它們的讀數本來就算在 Ratio 的分母裡,
      不列出來的話, 各列 Ratio 加總不到 1, 使用者也不知道少掉的讀數去了哪裡。

    Args:
        blast (pd.DataFrame): read_blast_table() 的結果 / BLAST hits.
        reads (pd.DataFrame): read_otu_table() 的結果 / ZOTU read counts.

    Returns:
        pd.DataFrame: 欄位為 RESULT_COLUMNS 的結果表 / Result table.
    """
    total_reads = float(reads.Reads.sum())

    grouped_otu = blast[blast.Identity >= IDENTITY_THRESHOLD].reset_index(drop=True)
    drop_filtered = blast[blast.Identity < IDENTITY_THRESHOLD].copy()
    drop_filtered["Stat"] = STAT_FILTERED
    drop_filtered = drop_filtered.drop_duplicates(subset=["OTU", "Scientific_name"], keep="first")

    grouped_otu["Stat"] = np.where(grouped_otu["OTU"].duplicated(), STAT_DUPE, "")
    drop_dupe = grouped_otu[grouped_otu.Stat == STAT_DUPE]
    drop_dupe = drop_dupe.drop_duplicates(subset=["OTU", "Scientific_name"], keep="first")
    clean_data = grouped_otu.drop_duplicates(subset=["OTU"], keep="first")

    csv_data = pd.merge(clean_data, reads, on="OTU")
    csv_data["Ratio"] = csv_data.Reads / total_reads

    main_data = pd.concat([csv_data, drop_dupe], axis=0, ignore_index=True)
    main_data = main_data.sort_values(["OTU", "Stat"], ignore_index=True)
    # 同一條 ZOTU 內物種名相同的列只留第一筆 (代表列排在 *DUPE* 之前, 所以留下的是代表列)
    main_data = main_data.drop_duplicates(subset=["OTU", "Scientific_name"], keep="first")
    main_data = main_data.reset_index(drop=True)

    otus_with_valid_data = set(main_data["OTU"].unique())
    all_filtered_otus = set(drop_filtered["OTU"].unique()) - otus_with_valid_data

    filtered_with_reads = drop_filtered[drop_filtered["OTU"].isin(all_filtered_otus)].copy()
    filtered_with_reads = filtered_with_reads.drop_duplicates(subset=["OTU"], keep="first")
    filtered_with_reads = pd.merge(filtered_with_reads, reads, on="OTU")
    filtered_with_reads["Ratio"] = filtered_with_reads.Reads / total_reads

    filtered_without_reads = drop_filtered[~drop_filtered["OTU"].isin(all_filtered_otus)].copy()
    filtered_without_reads["Reads"] = np.nan
    filtered_without_reads["Ratio"] = np.nan

    no_hit = reads[~reads["OTU"].isin(set(blast["OTU"]))].copy()
    no_hit["Stat"] = STAT_NO_HIT
    no_hit["Ratio"] = no_hit.Reads / total_reads
    no_hit["Scientific_name"] = ""
    no_hit["Accession_number"] = ""

    parts = [main_data, filtered_with_reads, filtered_without_reads, no_hit]
    final = pd.concat([part for part in parts if not part.empty], axis=0, ignore_index=True)
    final = final.reindex(columns=RESULT_COLUMNS)
    # 穩定排序: 同一條 ZOTU 內維持「代表列 → *DUPE* → *FILTERED*」的順序
    # (原本用預設的不穩定排序, 同一條 ZOTU 內各列的先後是隨機的)
    final = final.sort_values("OTU", key=natsort.natsort_keygen(), kind="stable")
    final["Scientific_name"] = final["Scientific_name"].astype(str)
    return final


TOP_SPECIES_COUNT = 5


def count_zotus(table: pd.DataFrame) -> int:
    """結果表有幾條 ZOTU: OTU 欄的不重複值個數 (一條 ZOTU 可以有多列; 空值不算)"""
    return int(table["OTU"].nunique())


def summarize_result(
    table: pd.DataFrame, table_zh: pd.DataFrame | None = None
) -> tuple[int, tuple[SpeciesShare, ...]]:
    """從結果表算出重點摘要: (NO HIT 讀數, 讀數最多的物種)

    Summarize a result table: (reads of *NO HIT* rows, top species by reads).

    - no_hit_reads: Stat 為 *NO HIT* 的列的 Reads 總和 (沒有這種列就是 0)。
    - top_species: 只算代表列 (Stat 空白, 即通過 Identity 門檻的最佳比對); 同一個學名出現在多條
      ZOTU 時讀數相加; 排除學名為 "N/A"、空值的列。依讀數由多到少, 讀數相同時依學名排序,
      取前 TOP_SPECIES_COUNT 個。
    - 中文名取自 table_zh (Reference.annotate 的結果, 即寫進 _zh_added.xlsx 的同一份資料) 的
      Scientific_name_cn; 查不到、空白或沒有 table_zh 時為 None。
    讀數只用 table (table_zh 的合併可能讓列重複)。
    """
    stat = table["Stat"].fillna("")
    reads = pd.to_numeric(table["Reads"], errors="coerce").fillna(0)
    no_hit_reads = int(reads[stat == STAT_NO_HIT].sum())

    names = table["Scientific_name"].astype(str)
    representative = (stat == "") & ~names.isin(["", "N/A", "nan"])
    totals = reads[representative].groupby(names[representative]).sum()
    ranked = sorted(totals.items(), key=lambda item: (-item[1], item[0]))[:TOP_SPECIES_COUNT]

    chinese: dict[str, str] = {}
    if table_zh is not None and "Scientific_name_cn" in table_zh.columns:
        for name, cn in zip(
            table_zh["Scientific_name"], table_zh["Scientific_name_cn"], strict=True
        ):
            if isinstance(name, str) and isinstance(cn, str) and cn.strip():
                chinese.setdefault(name, cn.strip())
    top = tuple(SpeciesShare(name, chinese.get(name), int(count)) for name, count in ranked)
    return no_hit_reads, top


def _report_progress(
    report: ProgressReporter,
    text: str,
    fraction: float,
    position: tuple[int, int, int],
) -> None:
    """回報進度; 回報者宣告 accepts_position 時多附 (步驟編號, 這一步已處理的樣本數, 這一步的樣本總數)

    只是多給介面一個資訊 (每樣本進度), 不影響分析; 其他回報者 (測試的假函式) 仍只收到文字與比例。
    """
    if getattr(report, "accepts_position", False):
        cast("Callable[..., None]", report)(text, fraction, position)
    else:
        report(text, fraction)


class NGSProcessor:
    """NGS 分析處理器

    NGS analysis processor.
    """

    def __init__(
        self,
        cutadapt_path: str,
        vsearch_path: str,
        blastn_path: str,
        database_path: str,
        database_selector: str,
        config: NGSConfig,
        folders: dict[str, Path],
    ) -> None:
        """初始化 NGS 處理器

        Initialize NGS processor.

        Args:
            cutadapt_path (str): Cutadapt 執行檔路徑 / Cutadapt executable path.
            vsearch_path (str): Vsearch 執行檔路徑 / Vsearch executable path.
            blastn_path (str): Blastn 執行檔路徑 / Blastn executable path.
            database_path (str): 資料庫路徑 / Database path.
            database_selector (str): 資料庫選擇器 / Database selector.
            config (NGSConfig): NGS 設定 / NGS configuration.
            folders (dict[str, Path]): 資料夾路徑字典 / Folder paths dictionary.
        """
        self.cutadapt_path = cutadapt_path
        self.vsearch_path = vsearch_path
        self.blastn_path = blastn_path
        self.database_path = database_path
        self.database_selector = database_selector
        self.config = config
        self.folders = folders
        self.reference: Reference | None = None
        # _write_result 算出的結果摘要 (樣本名稱 → 摘要); 只有走到最後一步的樣本才有
        self._results: dict[str, SampleOutcome] = {}

    def _ok_outcome(self, name: str) -> SampleOutcome:
        """完成的樣本: 取 _write_result 記下的摘要; 沒有 (例如該步驟被替換) 就只有狀態"""
        return self._results.get(name) or SampleOutcome(name, SampleStatus.OK)

    def run_analysis(
        self,
        samples: Sequence[Sample],
        report: ProgressReporter | None = None,
        cancel: threading.Event | None = None,
    ) -> AnalysisReport:
        """執行完整分析流程

        Execute complete analysis workflow.

        一個樣本在某個步驟失敗或沒有剩下任何序列時, 只有那個樣本停下來並記錄原因,
        其他樣本繼續; 最後回傳每個樣本的結果, 由呼叫端決定如何呈現。

        Args:
            samples (Sequence[Sample]): pair_samples() 配好的樣本 / Paired samples.
            report (ProgressReporter | None): 進度回報 (文字與完成比例) / Progress callback.
            cancel (threading.Event | None): 被 set 時在下一個步驟前停止 / Cancellation flag.

        Returns:
            AnalysisReport: 每個樣本的結果與全域注意事項 / Per-sample outcomes and warnings.

        Raises:
            TaskCancelled: 使用者取消 / Cancelled by the user.
        """
        logger.info(tr("開始 NGS 分析（共 {count} 個樣本）", count=len(samples)))
        methods: tuple[Callable[[SampleFiles], None], ...] = (
            self._trim_primers,
            self._merge_pairs,
            self._quality_control,
            self._filter_length,
            self._cluster,
            self._create_otu,
            self._create_otu_table,
            self._run_blast,
            self._write_result,
        )
        steps = [
            (ngs_step.label, method) for ngs_step, method in zip(NGS_STEPS, methods, strict=True)
        ]
        self._results.clear()
        self.reference, ref_notes = load_reference(self.config.ref_path, get_user_ref_path())
        warnings_: list[str] = list(ref_notes)
        info = self.reference.info_notes() if self.reference is not None else []
        active = [SampleFiles.plan(sample, self.folders) for sample in samples]
        stopped: dict[str, SampleOutcome] = {}

        for number, (marked_label, step) in enumerate(steps, 1):
            label = tr(marked_label)
            folder = NGS_STEPS[number - 1].folder
            logger.info(
                tr(
                    "步驟 {number}/{total}：{label}（共 {count} 個樣本）",
                    number=number,
                    total=len(steps),
                    label=label,
                    count=len(active),
                )
            )
            step_started = time.perf_counter()
            step_samples = list(active)
            for position, files in enumerate(step_samples):
                if cancel is not None and cancel.is_set():
                    raise TaskCancelled
                name = files.sample.name
                if report is not None:
                    # 每個步驟視為等長 (實際上 BLAST 與修剪最久), 只用來讓使用者看到有在前進
                    fraction = (number - 1 + position / len(step_samples)) / len(steps)
                    _report_progress(
                        report,
                        tr(
                            "步驟 {number}/{total} {label}：{name}",
                            number=number,
                            total=len(steps),
                            label=label,
                            name=name,
                        ),
                        fraction,
                        (number, position, len(step_samples)),
                    )
                try:
                    step(files)
                except EmptyResultError as e:
                    logger.warning(f"{name}: {e}")
                    stopped[name] = SampleOutcome(
                        name, SampleStatus.EMPTY, str(e), stopped_at=folder
                    )
                    active.remove(files)
                except Exception as e:
                    # 完整的錯誤與 stack 寫進 log; 總結裡只放一行原因
                    logger.exception(tr("{name}：步驟「{label}」失敗", name=name, label=label))
                    stopped[name] = SampleOutcome(
                        name,
                        SampleStatus.FAILED,
                        tr("步驟「{label}」：{error}", label=label, error=describe_error(e)),
                        stopped_at=folder,
                    )
                    active.remove(files)
            logger.info(
                tr(
                    "步驟 {number}/{total}：{label} 耗時 {elapsed:.1f} 秒",
                    number=number,
                    total=len(steps),
                    label=label,
                    elapsed=time.perf_counter() - step_started,
                )
            )

        outcomes = tuple(
            stopped.get(sample.name) or self._ok_outcome(sample.name) for sample in samples
        )
        logger.info(tr("NGS 分析流程結束"))
        return AnalysisReport(
            outcomes=outcomes,
            warnings=tuple(warnings_),
            notes=tuple(info),
            result_dir=self.folders["I_sorted_blasts"],
        )

    @staticmethod
    def _require_output(path: Path, what: str) -> None:
        """確認步驟的輸出不是空的; 空的就讓這個樣本停在這裡並說明原因"""
        if not path.is_file() or path.stat().st_size == 0:
            raise EmptyResultError(what)

    def _trim_primers(self, files: SampleFiles) -> None:
        """修剪 Primers

        Trim primers.

        Args:
            files (SampleFiles): 樣本的檔案路徑 / File paths of the sample.
        """
        r1_adapter, r2_adapter = ngs_adapters(self.config.primer_set)
        files.trim_report.parent.mkdir(parents=True, exist_ok=True)

        trimming_cmd = [
            self.cutadapt_path,
            "--cores",
            str(WORKER_THREADS),
            "-a",
            r1_adapter,
            "-A",
            r2_adapter,
            "--discard-untrimmed",
            # 丟棄修剪後長度為 0 的 read (例如 primer dimer): 空 read 不可能合併,
            # 而且曾讓合併工具 (usearch) 因空品質字串直接崩潰。
            "--minimum-length",
            "1",
            "--json",
            str(files.trim_report),
            "-o",
            str(files.trimmed_r1),
            "-p",
            str(files.trimmed_r2),
            str(files.sample.r1),
            str(files.sample.r2),
        ]
        run_command(trimming_cmd)
        self._log_trimming_counts(files.sample.name, files.trim_report)
        self._check_primer_orientation(files.trim_report)
        self._require_output(
            files.trimmed_r1,
            tr("修剪後沒有 read：找不到 Primer"),
        )

    def _check_primer_orientation(self, json_report: Path) -> None:
        """反向 Primer 在 R2 開頭幾乎都找不到時停下並說明 (否則分析照樣跑完, 結果悄悄變少)

        cutadapt 的連接序列在 -a / -A 都是「前段必須找到」: R1 前段是正向, R2 前段是反向。
        反向填成反向互補 (5.0 以前的填法) 時, R1 仍然靠正向通過, R2 卻整批沒剪到反向 Primer。
        報告讀不到時只記 log, 不擋 (_log_trimming_counts 已經記過讀不到的原因)。
        """
        try:
            report = json.loads(json_report.read_text(encoding="utf-8"))
            forward_found = report["adapters_read1"][0]["five_prime_end"]["matches"]
            reverse_found = report["adapters_read2"][0]["five_prime_end"]["matches"]
        except (OSError, ValueError, KeyError, IndexError, TypeError) as e:
            logger.warning(
                tr(
                    "無法從 cutadapt 報告檢查 Primer 方向：{path} ({error})",
                    path=json_report,
                    error=e,
                )
            )
            return
        if forward_found and reverse_found < forward_found * REVERSE_PRIMER_MIN_RATIO:
            raise PrimerOrientationError(
                tr(
                    "反向 Primer 在 R2 開頭幾乎找不到（{reverse}／{forward} 對）："
                    "可能填成了反向互補，請照訂購或文獻上的 5'→3' 序列填",
                    reverse=reverse_found,
                    forward=forward_found,
                )
            )

    def _log_trimming_counts(self, sample_name: str, json_report: Path) -> None:
        """把 cutadapt 丟棄的 read 數寫進 log

        Log how many read pairs cutadapt discarded.

        --discard-untrimmed 與 --minimum-length 都會丟資料; 數量不寫出來的話,
        使用者看不出樣本是「本來就少」還是「被濾掉了」。

        Args:
            sample_name (str): 樣本名稱 / Sample name.
            json_report (Path): cutadapt --json 報告路徑 / cutadapt JSON report path.
        """
        try:
            counts = json.loads(json_report.read_text(encoding="utf-8"))["read_counts"]
            total = counts["input"]
            kept = counts["output"]
            too_short = counts["filtered"]["too_short"]
            untrimmed = counts["filtered"]["discard_untrimmed"]
        except (OSError, ValueError, KeyError) as e:
            logger.warning(
                tr(
                    "無法讀取 cutadapt 報告，未取得丟棄數量：{path} ({error})",
                    path=json_report,
                    error=e,
                )
            )
            return
        logger.info(
            tr(
                "{sample} cutadapt：輸入 {total} 對，保留 {kept} 對；"
                "丟棄 {too_short} 對（修剪後長度為 0），{untrimmed} 對（找不到 primer）",
                sample=sample_name,
                total=total,
                kept=kept,
                too_short=too_short,
                untrimmed=untrimmed,
            )
        )

    def _merge_pairs(self, files: SampleFiles) -> None:
        """合併配對序列 (原本的 usearch -fastq_mergepairs)"""
        run_command(
            [
                self.vsearch_path,
                "--fastq_mergepairs",
                str(files.trimmed_r1),
                "--reverse",
                str(files.trimmed_r2),
                "--fastqout",
                str(files.merged),
                *VSEARCH_MERGE_OPTIONS,
            ]
        )
        self._require_output(files.merged, tr("沒有任何 read 對合併成功"))

    def _quality_control(self, files: SampleFiles) -> None:
        """品質控制: 在第一個品質低於門檻的鹼基截斷 (原本的 usearch -fastq_filter -fastq_truncqual)"""
        run_command(
            [
                self.vsearch_path,
                "--fastq_filter",
                str(files.merged),
                "--fastq_truncqual",
                str(self.config.quality_threshold),
                "--fastqout",
                str(files.quality),
            ]
        )
        self._require_output(files.quality, tr("品質截尾後沒有任何序列"))

    def _filter_length(self, files: SampleFiles) -> None:
        """過濾長度 (原本的 usearch -fastq_filter -fastq_minlen)"""
        run_command(
            [
                self.vsearch_path,
                "--fastq_filter",
                str(files.quality),
                "--fastq_minlen",
                str(self.config.length_threshold),
                "--fastaout",
                str(files.length),
                "--fasta_width",
                "0",
            ]
        )
        self._require_output(
            files.length,
            tr("沒有任何序列的長度達到 {length} bp", length=self.config.length_threshold),
        )

    def _cluster(self, files: SampleFiles) -> None:
        """序列去重 (原本的 usearch -fastx_uniques)"""
        run_command(
            [
                self.vsearch_path,
                "--fastx_uniques",
                str(files.length),
                "--fastaout",
                str(files.uniques),
                "--sizeout",
                "--relabel",
                "Uniq",
                "--fasta_width",
                "0",
            ]
        )
        self._require_output(files.uniques, tr("去重後沒有任何序列"))

    def _create_otu(self, files: SampleFiles) -> None:
        """建立 ZOTU (原本的 usearch -unoise3 → vsearch --cluster_unoise + --uchime3_denovo)

        usearch 的 unoise3 一個指令同時去噪與去嵌合體; vsearch 拆成兩步。
        兩步都必須加 --sizein: 少了它 vsearch 會把每條 unique 序列的豐度當成 1,
        去噪後的 size 變成「序列條數」而不是讀數, 依豐度比判斷的嵌合體偵測會完全失效
        (實測: 沒加時 0 個嵌合體, 加了之後 1 個, usearch 為 2 個)。
        """
        with tempfile.TemporaryDirectory() as tmp:
            denoised = Path(tmp) / "denoised.fasta"
            run_command(
                [
                    self.vsearch_path,
                    "--cluster_unoise",
                    str(files.uniques),
                    "--sizein",
                    "--minsize",
                    UNOISE_MINSIZE,
                    "--unoise_alpha",
                    UNOISE_ALPHA,
                    "--centroids",
                    str(denoised),
                    "--sizeout",
                    "--fasta_width",
                    "0",
                ]
            )
            self._require_output(
                denoised,
                tr(
                    "沒有任何 ZOTU：沒有序列重複出現達 {minsize} 次（讀數太少）",
                    minsize=UNOISE_MINSIZE,
                ),
            )
            run_command(
                [
                    self.vsearch_path,
                    "--uchime3_denovo",
                    str(denoised),
                    "--sizein",
                    "--nonchimeras",
                    str(files.zotus),
                    "--relabel",
                    "Zotu",
                    "--fasta_width",
                    "0",
                ]
            )
        self._require_output(files.zotus, tr("去除嵌合體後沒有任何 ZOTU"))

    def _create_otu_table(self, files: SampleFiles) -> None:
        """建立 OTU 表格 (原本的 usearch -otutab → vsearch --usearch_global --otutabout)

        vsearch 沒有 -mapout, 以 --userout query+target 產生相同內容的 read → ZOTU 對照表。
        """
        run_command(
            [
                self.vsearch_path,
                "--usearch_global",
                str(files.merged),
                "--db",
                str(files.zotus),
                "--id",
                OTUTAB_IDENTITY,
                "--strand",
                "plus",
                "--otutabout",
                str(files.otu_table),
                "--userout",
                str(files.otu_map),
                "--userfields",
                "query+target",
            ]
        )
        self._require_output(files.otu_table, tr("沒有任何 read 對應到 ZOTU"))
        # 沒有任何 read 對應到時 vsearch 仍會寫出只有標題列的表格, 檔案大小不是 0
        if read_otu_table(files.otu_table).empty:
            raise EmptyResultError(tr("沒有任何 read 對應到 ZOTU"))

    def _run_blast(self, files: SampleFiles) -> None:
        """執行 BLAST

        Run BLAST.

        Args:
            files (SampleFiles): 樣本的檔案路徑 / File paths of the sample.
        """
        blast_cmd = [
            self.blastn_path,
            "-query",
            str(files.zotus),
            "-out",
            str(files.blast),
            "-db",
            get_database_name(self.database_selector),
            "-outfmt",
            "6 qseqid pident qcovs sscinames sacc",
            "-max_target_seqs",
            str(BLAST_MAX_TARGET_SEQS),
            "-num_threads",
            str(WORKER_THREADS),
        ]
        run_command(blast_cmd, cwd=self.database_path)

    def _write_result(self, files: SampleFiles) -> None:
        """整理 BLAST 結果與讀數, 輸出 Excel

        Combine BLAST hits with read counts and write the Excel files.

        Args:
            files (SampleFiles): 樣本的檔案路徑 / File paths of the sample.
        """
        table = build_result_table(read_blast_table(files.blast), read_otu_table(files.otu_table))
        with pd.ExcelWriter(files.xlsx, engine="openpyxl") as writer:
            table.style.apply(highlight_row, axis=1).to_excel(
                writer, index=False, sheet_name="Sheet1"
            )

        table_zh = None
        if self.reference is not None:
            table_zh = self.reference.annotate(table)
            with pd.ExcelWriter(files.xlsx_zh, engine="openpyxl") as writer:
                table_zh.style.apply(highlight_row, axis=1).to_excel(
                    writer, index=False, sheet_name="Sheet1"
                )
        logger.info(tr("已輸出結果：{name}", name=files.xlsx.name))
        names = table.loc[table["Stat"].fillna("") == "", "Scientific_name"].astype(str)
        no_hit_reads, top_species = summarize_result(table, table_zh)
        self._results[files.sample.name] = SampleOutcome(
            files.sample.name,
            SampleStatus.OK,
            otus=count_zotus(table),
            species=len(set(names) - {"", "N/A", "nan"}),
            reads=int(table["Reads"].sum()),
            result_file=files.xlsx_zh if self.reference is not None else files.xlsx,
            no_hit_reads=no_hit_reads,
            top_species=top_species,
        )


@dataclass(frozen=True)
class NGSRequest:
    """開始 NGS 分析所需的全部輸入

    database_selector 是 scan_databases() 回傳的其中一個。
    tool_overrides 的鍵是 NGS_TOOLS 的工具名稱; 空字串或缺鍵代表自動偵測。
    """

    database_dir: Path
    database_selector: str
    samples_dir: Path
    outputs_dir: Path
    config: NGSConfig
    tool_overrides: Mapping[str, str] = field(default_factory=dict)


@dataclass
class NGSRun:
    """通過檢查、可以執行的一次分析 (prepare_ngs_run 的結果); processor 是內部用的"""

    samples: list[Sample]
    outputs_dir: Path
    processor: NGSProcessor = field(repr=False)
    # 開始前的工具檢查結果 (寫 versions.txt 的同一份); 彙整表的方法段落從這裡取版本
    tool_statuses: tuple[ToolStatus, ...] = ()
    # 開始前讀好並檢查過的樣本資訊表 (沒有使用時是 None); 彙整表與報告用這一份, 不再讀檔
    sample_info: SampleInfo | None = None

    def run(
        self, report: ProgressReporter | None = None, cancel: threading.Event | None = None
    ) -> AnalysisReport:
        """執行分析 (耗時, 介面應在背景執行緒呼叫); cancel 被 set 時丟出 TaskCancelled

        全部樣本跑完後寫一次跨樣本彙整 (src/summary.py), 彙整成功再寫報告 (src/report.py)。
        彙整或報告失敗不影響已寫好的各樣本結果: 完整錯誤記 log, 總結的注意事項明講
        「彙整表沒有產生」或「報告沒有產生」與原因。
        """
        started_at = datetime.now()
        result = self.processor.run_analysis(self.samples, report, cancel)
        # 延後 import: summary、report 模組要用本模組的常數與資料結構, 放在模組層級會循環 import
        from src.report import write_ngs_report
        from src.summary import write_ngs_summary

        try:
            files = write_ngs_summary(self, result)
        except Exception as e:
            logger.exception(tr("彙整表沒有產生：{path}", path=self.outputs_dir))
            return dataclasses.replace(
                result,
                warnings=(
                    *result.warnings,
                    tr("彙整表沒有產生：{error}", error=describe_error(e)),
                    # 報告取自彙整的資料, 一起沒有產生: 明講, 不讓使用者以為報告還在
                    tr("報告沒有產生：彙整表沒有產生"),
                ),
            )
        # 報告用彙整算好的同一份資料; 報告失敗只是少一個檔, 彙整與各樣本結果照常
        report_html: Path | None = None
        report_warnings: tuple[str, ...] = ()
        try:
            report_html = write_ngs_report(files.data, self.outputs_dir, started_at)
        except Exception as e:
            logger.exception(tr("報告沒有產生：{path}", path=self.outputs_dir))
            report_warnings = (tr("報告沒有產生：{error}", error=describe_error(e)),)
        return dataclasses.replace(
            result,
            warnings=(*result.warnings, *files.problems, *report_warnings),
            summary_xlsx=files.xlsx,
            summary_csv=files.csv,
            report_html=report_html,
        )


def _is_inside(path: Path, parent: Path) -> bool:
    """path 是否等於 parent 或在它底下 (解析 symlink 與大小寫後比較)"""
    resolved, resolved_parent = path.resolve(), parent.resolve()
    return resolved == resolved_parent or resolved_parent in resolved.parents


def versions_parameters(settings: RunSettings) -> dict[str, object]:
    """versions.txt 的 [參數] 段; 與 run.json 同出自 RunSettings, 不另外組一遍"""
    return {
        tr("樣本數"): len(settings.samples),
        tr("Primer 組合"): display_name(settings.primer_set),
        tr("正向 Primer（5'→3'）"): settings.primer_set.forward,
        tr("反向 Primer（5'→3'）"): settings.primer_set.reverse,
        tr("品質門檻"): settings.quality_threshold,
        tr("長度門檻"): settings.length_threshold,
        tr("Identity 門檻（%）"): IDENTITY_THRESHOLD,
        tr("BLAST 資料庫"): (
            f"{get_database_name(settings.database_selector)} ({settings.database_dir})"
        ),
        tr("中文名對照表（ref）"): settings.ref_path or tr("未設定"),
        tr("樣本資訊表"): settings.sample_info_path or tr("未使用"),
    }


def prepare_ngs_run(request: NGSRequest) -> NGSRun:
    """開始分析前的檢查與準備, 通過後回傳可執行的 NGSRun

    Raises:
        PreflightError: 任何一項檢查沒過 (field 指出是哪個欄位); 清空輸出資料夾放在所有檢查之後,
            前面任何一項沒過, 都不會刪掉上一次的結果。
    """
    samples_dir, outputs_dir = request.samples_dir, request.outputs_dir

    def fail(field_name: str, title: str, message: str) -> PreflightError:
        logger.error(message)
        return PreflightError(field_name, title, message)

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
    # 清空輸出時會刪掉各步驟子資料夾; 樣本放在輸出資料夾或其中一個子資料夾內就會被刪到
    if samples_dir.resolve() == outputs_dir.resolve() or any(
        _is_inside(samples_dir, outputs_dir / name) for name in OUTPUT_FOLDERS
    ):
        raise fail(
            "outputs",
            tr("輸出資料夾不可用"),
            tr(
                "輸出資料夾不可用，請改選其他資料夾\n"
                "輸出資料夾與樣本資料夾相同，或樣本位於會被清除的子資料夾內。"
                "分析開始時會清除輸出資料夾內的步驟資料夾（A 到 I）：{path}",
                path=outputs_dir,
            ),
        )

    try:
        samples = pair_samples(list_sequence_files(samples_dir))
    except SamplePairingError as e:
        raise fail("samples", tr("樣本檔案無法配對"), str(e)) from e
    except OSError as e:
        raise fail(
            "samples", tr("無法讀取樣本資料夾"), tr("無法讀取樣本資料夾：{error}", error=e)
        ) from e

    # 樣本資訊表: 與介面同一個檢查 (檔案可能在選了之後被改); 有錯誤就不開始, 且在清空輸出資料夾之前
    info: SampleInfo | None = None
    if request.config.sample_info_path:
        info = load_sample_info(request.config.sample_info_path, [s.name for s in samples])
        if info.errors:
            raise fail(
                "sample_info",
                tr("樣本資訊表有問題"),
                "\n".join(
                    [
                        tr(
                            "樣本資訊表有 {count} 個問題，修好或移除這張表才能開始：",
                            count=len(info.errors),
                        ),
                        *info.errors,
                    ]
                ),
            )

    explicit = {name: path for name, path in request.tool_overrides.items() if path}
    tool_statuses = check_tools(NGS_TOOLS, explicit=explicit)
    problems = format_problems(tool_statuses)
    if problems:
        raise fail("tools", tr("工具檢查失敗"), problems)

    database_dir = request.database_dir
    problem = blast_database_problem(database_dir, request.database_selector)
    if problem is not None:
        raise fail("database", *problem)

    try:
        folders = prepare_output_folders(outputs_dir)
    except OutputFolderError as e:
        raise fail("outputs", tr("輸出資料夾有檔案被占用"), str(e)) from e

    # 複製一份設定: 分析期間使用者仍可能修改原本的設定
    config = copy.copy(request.config)
    # versions.txt 與 run.json 的參數都由這一份產生 (src/run_config.py)
    settings = RunSettings(
        database_dir=absolute(database_dir),
        database_selector=request.database_selector,
        samples_dir=absolute(samples_dir),
        outputs_dir=absolute(outputs_dir),
        primer_set=config.primer_set,
        quality_threshold=config.quality_threshold,
        length_threshold=config.length_threshold,
        tools=explicit,
        ref_path=config.ref_path or None,
        sample_info_path=absolute(info.path) if info is not None else None,
        samples=tuple(RecordedSample(s.name, s.r1.name, s.r2.name) for s in samples),
    )
    write_versions_file(
        outputs_dir / "versions.txt", tool_statuses, parameters=versions_parameters(settings)
    )
    try:
        write_run_file(settings)
    except OSError as e:
        raise fail(
            "outputs", tr("無法寫入設定紀錄"), tr("無法寫入 run.json：{error}", error=e)
        ) from e

    tools = tool_paths(tool_statuses)
    processor = NGSProcessor(
        cutadapt_path=str(tools["cutadapt"]),
        vsearch_path=str(tools["vsearch"]),
        blastn_path=str(tools["blastn"]),
        database_path=str(database_dir),
        database_selector=request.database_selector,
        config=config,
        folders=folders,
    )
    return NGSRun(
        samples=samples,
        outputs_dir=outputs_dir,
        processor=processor,
        tool_statuses=tuple(tool_statuses),
        sample_info=info,
    )
