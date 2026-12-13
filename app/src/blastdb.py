"""BLAST 核酸資料庫的建立與合併

Building and merging BLAST nucleotide databases.

這個模組不依賴任何介面 (scripts/make_blastndb_helper.py 與介面的「資料庫」頁都呼叫它),
寫法與 src/ngs.py 相同: 先檢查, 通過才回傳可執行的物件。

    prepare_build(BuildRequest) -> BuildRun     .summary 是「將要做什麼」, .run() 才開始建庫
    prepare_merge(MergeRequest) -> MergeRun     .summary 同上, .run() 才複製並產生別名檔

- 檢查沒過丟出 DatabasePreflightError (PreflightError 的子類別), 其 problems 逐欄位列出所有問題。
- 執行中的失敗丟出 DatabaseJobError (訊息為可直接顯示的 what / where / 輸入 / 原始錯誤);
  使用者取消丟出 TaskCancelled。失敗與取消都不留下這次產生的半成品。
- 序列對照: 每條序列都必須對得到 taxid (先查使用者的序列對照表, 再查 accession2taxid),
  對不到的一律列出並拒絕建庫, 不默默丟掉。
"""

import bisect
from collections.abc import Collection, Iterable, Mapping, Set
import csv
from dataclasses import dataclass, field, replace
from datetime import datetime
import gzip
import os
from pathlib import Path
import re
import shutil
import struct
import subprocess
import tarfile
import tempfile
import threading
from typing import BinaryIO, cast

import pandas as pd

from src.ngs import TAXDB_FILES, _alias_members
from src.utils.background import PreflightError, ProgressReporter, TaskCancelled
from src.utils.i18n import join_items, tr
from src.utils.logger_utils import get_logger
from src.utils.path_utils import blast_path_problem, blast_work_dir
from src.utils.subprocess_utils import describe_error, run_command
from src.utils.tools import (
    ToolStatus,
    check_tools,
    format_problems,
    tool_paths,
    write_versions_file,
)

logger = get_logger(__name__)

# makeblastdb -parse_seqids 對「非 accession 格式的 ID」(local id) 的長度上限
MAX_LOCAL_ID_LENGTH = 50
# 建庫用到的外部工具 (名稱對應 dependencies/tools.toml)
BUILD_TOOLS = ("makeblastdb",)
MERGE_TOOLS = ("blastdb_aliastool",)
# 資料庫名稱 (同時是輸出檔名): 不含 "."、空白與非 ASCII, 才不會與分卷檔名 (名稱.00.ndb) 混淆
NAME_PATTERN = re.compile(r"[A-Za-z0-9][A-Za-z0-9_-]{0,59}")
# 訊息內最多列出幾條; 完整清單在 FieldProblem.items 與報告檔
MESSAGE_LIST_LIMIT = 20
# 欄位代號 (FieldProblem.field): 介面把訊息顯示在對應欄位下方
BUILD_FIELDS = ("fasta", "seq_table", "accession2taxid", "taxdb", "title", "output", "tools")
MERGE_FIELDS = ("sources", "name", "output", "tools")
# 輸出資料夾已有同名資料庫 (介面應詢問使用者, 同意後以 allow_overwrite=True 重新檢查)
CODE_EXISTS = "exists"
# 有序列對不到 taxid
CODE_UNMAPPED = "unmapped"
ACCESSION2TAXID_NAMES = ("nucl_gb.accession2taxid.gz", "nucl_gb.accession2taxid")
TAXDB_EXTRA_FILES = ("taxonomy4blast.sqlite3",)
# 估計建庫要用的磁碟空間 = FASTA 大小的幾倍 (正規化後的副本、資料庫檔、暫存) 加 taxdb
BUILD_SPACE_FACTOR = 3
COPY_CHUNK_BYTES = 8 * 1024 * 1024
LOOKUP_REPORT_INTERVAL = 1 << 20  # 每讀幾行回報一次進度並檢查取消


class DatabaseJobError(Exception):
    """建庫或合併執行中失敗; 訊息為可直接顯示給使用者的 what / where / 輸入 / 原始錯誤"""


class TaxdbError(OSError):
    """taxdb 檔案缺少或格式不符"""


class TableReadError(Exception):
    """序列對照表讀不了 (訊息為可直接顯示的中文)"""


@dataclass(frozen=True)
class FieldProblem:
    """某個欄位的一項檢查結果

    field: 欄位代號 (BUILD_FIELDS 或 MERGE_FIELDS)
    code: 機器可判讀的種類 (例如 CODE_EXISTS); 沒有特別意義的是 "invalid"
    title: 短標題
    message: 完整說明 (可多行, 已含前 MESSAGE_LIST_LIMIT 條清單)
    items: 完整清單 (例如所有對不到 taxid 的序列編號); 沒有清單時是空 tuple
    """

    field: str
    code: str
    title: str
    message: str
    items: tuple[str, ...] = ()


class DatabasePreflightError(PreflightError):
    """建庫或合併開始前的檢查沒過

    problems: 所有欄位的問題 (至少一項, 欄位各自獨立檢查, 不會只回報第一個)。
    field / title / message / code 取第一項, message 則是全部問題串起來, 給只認 PreflightError 的呼叫端用。
    """

    def __init__(self, problems: Iterable[FieldProblem]) -> None:
        self.problems = tuple(problems)
        first = self.problems[0]
        super().__init__(
            first.field, first.title, "\n\n".join(problem.message for problem in self.problems)
        )
        self.code = first.code

    def for_field(self, field_name: str) -> list[FieldProblem]:
        """某個欄位的所有問題"""
        return [problem for problem in self.problems if problem.field == field_name]


def _check_cancel(cancel: threading.Event | None) -> None:
    if cancel is not None and cancel.is_set():
        raise TaskCancelled


def _say(report: ProgressReporter | None, text: str, fraction: float | None = None) -> None:
    logger.info(text)
    if report is not None:
        report(text, fraction)


def _list_message(header: str, items: Collection[str]) -> str:
    """標題加上條列; 超過 MESSAGE_LIST_LIMIT 條的部分只寫數量 (完整清單在 FieldProblem.items)"""
    shown = [f"  {item}" for item in list(items)[:MESSAGE_LIST_LIMIT]]
    if len(items) > MESSAGE_LIST_LIMIT:
        shown.append(tr("  …另有 {count} 條", count=len(items) - MESSAGE_LIST_LIMIT))
    return "\n".join([header, *shown])


def _mtime_text(path: Path) -> str:
    return datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")


def _free_bytes(path: Path) -> int | None:
    """path 所在磁碟的可用空間; 路徑還不存在就往上找到存在的資料夾。查不到回傳 None (不是 0)"""
    candidate = path
    while not candidate.exists() and candidate != candidate.parent:
        candidate = candidate.parent
    try:
        return shutil.disk_usage(candidate).free
    except OSError:
        return None


def _creatable_dir(path: Path) -> bool:
    """資料夾已存在, 或可在最近的上層資料夾建立它"""
    candidate = path
    while not candidate.exists() and candidate != candidate.parent:
        candidate = candidate.parent
    return candidate.is_dir() and os.access(candidate, os.W_OK)


def _database_file_pattern(name: str) -> re.Pattern[str]:
    """名稱.副檔名 與分卷 名稱.NN.副檔名 (BLAST 資料庫各種檔案都是 n 開頭的三個字母副檔名)"""
    return re.compile(rf"{re.escape(name)}(\.\d{{2}})?\.n[a-z]{{2}}", re.IGNORECASE)


def _existing_database_files(directory: Path, name: str) -> list[Path]:
    """directory 裡屬於資料庫 name 的檔案 (資料夾不存在回傳空清單)"""
    if not directory.is_dir():
        return []
    pattern = _database_file_pattern(name)
    return sorted(f for f in directory.iterdir() if f.is_file() and pattern.fullmatch(f.name))


# ---------------------------------------------------------------------------
# taxdb
# ---------------------------------------------------------------------------


def extract_tar_gz_file(tar_gz_path: Path, output_dir: Path) -> None:
    """解壓縮 tar.gz 檔案(可能需解兩層)

    Extract tar.gz file (may need to extract twice).

    Args:
        tar_gz_path (Path): tar.gz 檔案路徑 / Tar.gz file path.
        output_dir (Path): 輸出目錄 / Output directory.
    """
    logger.info(
        tr("解壓縮 tar.gz 檔案：{source} -> {target}", source=tar_gz_path, target=output_dir)
    )
    with tarfile.open(tar_gz_path, "r:gz") as tar:
        tar.extractall(path=output_dir, filter="data")
    logger.info(tr("第一層解壓縮完成，檔案已解壓到：{path}", path=output_dir))

    # 檢查是否需要解第二層(尋找解壓後的 .tar.gz 檔案)
    nested_tar_gz = list(output_dir.glob("*.tar.gz"))
    if nested_tar_gz:
        logger.info(tr("發現嵌套的 tar.gz 檔案，進行第二層解壓縮"))
        for nested_tar in nested_tar_gz:
            with tarfile.open(nested_tar, "r:gz") as tar:
                tar.extractall(path=output_dir, filter="data")
            logger.info(tr("第二層解壓縮完成：{path}", path=nested_tar))
    logger.info(tr("解壓縮完成，檔案已解壓到：{path}", path=output_dir))


def _read_taxdb_index(db_dir: Path) -> tuple[list[tuple[int, int]], Path]:
    """讀 taxdb.bti, 回傳 (依 taxid 排序的 (taxid, offset) 清單, taxdb.btd 路徑)

    Raises:
        TaxdbError: 檔案缺少、讀不到或格式不符。
    """
    bti_path, btd_path = db_dir / "taxdb.bti", db_dir / "taxdb.btd"
    try:
        index = bti_path.read_bytes()
        if not btd_path.is_file():
            raise TaxdbError(tr("找不到 taxdb.btd：{path}", path=btd_path))
        magic, count = struct.unpack(">II", index[:8])
        if magic != 0x8739 or len(index) < 24 + count * 8:
            raise TaxdbError(tr("taxdb.bti 格式不符：{path}", path=bti_path))
        return list(struct.iter_unpack(">ii", index[24 : 24 + count * 8])), btd_path
    except TaxdbError:
        raise
    except (OSError, struct.error) as e:
        raise TaxdbError(
            tr("讀取 taxdb 失敗：{path}（{error}）", path=bti_path, error=describe_error(e))
        ) from e


def read_taxdb_names(db_dir: Path, taxids: Set[str], strict: bool = False) -> dict[str, str]:
    """從 NCBI taxdb (taxdb.bti / taxdb.btd) 查 taxid 的學名

    Look up scientific names of taxids in the NCBI taxdb files.

    taxdb.bti: 24 bytes 標頭 (magic 0x8739、筆數、保留欄位), 之後每筆 8 bytes (taxid、offset),
    依 taxid 排序; taxdb.btd: 每筆為「學名\\t俗名\\tBLAST 名\\t界」, 範圍由相鄰兩個 offset 決定。
    回傳的字典只含查得到的 taxid (查不到的不在裡面, 呼叫端要自己分辨)。

    Args:
        strict (bool): False 時 (只是輔助資訊) 檔案有問題就記警告並回傳空字典;
            True 時丟出 TaxdbError, 用在「必須確認 taxdb 可用」的檢查。

    Raises:
        TaxdbError: strict=True 且 taxdb 缺少或格式不符。
    """
    try:
        records, btd_path = _read_taxdb_index(db_dir)
        keys = [taxid for taxid, _ in records]
        names: dict[str, str] = {}
        btd_size = btd_path.stat().st_size
        with btd_path.open("rb") as f:
            for text in taxids:
                position = bisect.bisect_left(keys, int(text))
                if position == len(keys) or keys[position] != int(text):
                    continue
                start = records[position][1]
                end = records[position + 1][1] if position + 1 < len(records) else btd_size
                f.seek(start)
                names[text] = f.read(end - start).decode("utf-8", errors="replace").split("\t")[0]
        return names
    except (TaxdbError, OSError, ValueError) as e:
        if strict:
            raise
        logger.warning(tr("讀取 taxdb 失敗，清單中不會有物種名：{error}", error=e))
        return {}


@dataclass
class StagedTaxdb:
    """檢查階段準備好的 taxdb: files 之後會放進輸出資料夾; temp_dir 是解壓用的暫存資料夾 (用完要刪)"""

    files: tuple[Path, ...]
    directory: Path
    temp_dir: Path | None = None

    def cleanup(self) -> None:
        if self.temp_dir is not None:
            shutil.rmtree(self.temp_dir, ignore_errors=True)
            self.temp_dir = None


def stage_taxdb(source: Path) -> StagedTaxdb:
    """taxdb 來源 (taxdb.tar.gz 或已解開的資料夾) → 確認可用並列出要安裝的檔案

    Raises:
        TaxdbError: 來源不存在、解不開, 或缺少 taxdb.btd / taxdb.bti、格式不符。
    """
    temp_dir: Path | None = None
    try:
        if source.is_dir():
            directory = source
        elif source.is_file():
            temp_dir = Path(tempfile.mkdtemp(prefix="trim2sort_taxdb_"))
            try:
                extract_tar_gz_file(source, temp_dir)
            except (tarfile.TarError, OSError, EOFError) as e:
                raise TaxdbError(
                    tr("無法解開 taxdb：{path}（{error}）", path=source, error=describe_error(e))
                ) from e
            directory = temp_dir
        else:
            raise TaxdbError(tr("找不到 taxdb：{path}", path=source))
        for name in TAXDB_FILES:
            if not (directory / name).is_file():
                raise TaxdbError(
                    tr("{path} 裡沒有 {name}，請確認選的是 taxdb.tar.gz", path=source, name=name)
                )
        read_taxdb_names(directory, set(), strict=True)
        files = tuple(
            directory / name
            for name in (*TAXDB_FILES, *TAXDB_EXTRA_FILES)
            if (directory / name).is_file()
        )
        return StagedTaxdb(files=files, directory=directory, temp_dir=temp_dir)
    except BaseException:
        if temp_dir is not None:
            shutil.rmtree(temp_dir, ignore_errors=True)
        raise


# ---------------------------------------------------------------------------
# accession2taxid 與 FASTA
# ---------------------------------------------------------------------------


def resolve_accession2taxid(path: Path) -> Path | None:
    """accession2taxid 的檔案路徑 (給資料夾時找裡面的 nucl_gb.accession2taxid(.gz)); 找不到回傳 None"""
    if path.is_file():
        return path
    if path.is_dir():
        for name in ACCESSION2TAXID_NAMES:
            if (path / name).is_file():
                return path / name
    return None


def parse_accession2taxid(
    accession2taxid_path: Path,
    output_path: Path,
    wanted: frozenset[str],
    report: ProgressReporter | None = None,
    cancel: threading.Event | None = None,
) -> dict[str, str]:
    """從 accession2taxid 取出 FASTA 用得到的 accession, 寫成 makeblastdb 的 taxid 對照表

    Extract the accessions the FASTA needs from accession2taxid into makeblastdb's taxid map.

    這個檔案有數億行 (解壓後超過 10 GB)。原本的作法是先整個解壓到暫存檔、再把每一行都寫進對照表,
    makeblastdb 光是載入那份對照表就要十幾分鐘。現在直接串流讀 .gz、只寫出 FASTA 裡有的 accession:
    不需要暫存檔, 對照表只有 FASTA 的序列數那麼多行。makeblastdb 查得到的內容不變,
    因為它本來就只會用到 FASTA 裡出現的 accession。

    Args:
        accession2taxid_path (Path): nucl_gb.accession2taxid(.gz) 路徑 / Path of the mapping file.
        output_path (Path): 輸出的對照表 (accession.version taxid) / Output taxid map.
        wanted (frozenset[str]): FASTA 中的 accession (不含版本號) / Accessions in the FASTA.
        report: 進度回報; fraction 是已讀的壓縮檔比例 / Progress callback (fraction of file read).
        cancel: 被 set 時丟出 TaskCancelled / Raises TaskCancelled when set.

    Returns:
        dict[str, str]: 查得到的 accession (不含版本號) → taxid / Found accession → taxid.
    """
    logger.info(
        tr(
            "讀取 accession2taxid 並篩出 {count} 個 accession：{path}",
            count=len(wanted),
            path=accession2taxid_path,
        )
    )
    wanted_bytes = {accession.encode() for accession in wanted}
    found: dict[str, str] = {}
    is_gzip = accession2taxid_path.suffix == ".gz"
    total_bytes = max(accession2taxid_path.stat().st_size, 1)
    lines = 0
    with (
        gzip.open(accession2taxid_path, "rb")
        if is_gzip
        else accession2taxid_path.open("rb") as f_in,
        output_path.open("wb") as f_out,
    ):
        raw = cast(
            "BinaryIO", f_in.fileobj if isinstance(f_in, gzip.GzipFile) else f_in
        )  # 壓縮檔本身的讀取位置
        next(f_in)  # 標題列
        for line in f_in:
            lines += 1
            if lines % LOOKUP_REPORT_INTERVAL == 0:
                _check_cancel(cancel)
                if report is not None:
                    done = min(raw.tell() / total_bytes, 1.0)
                    report(
                        tr(
                            "讀取 accession2taxid：已讀 {lines} 行，查到 {found} / {wanted} 個",
                            lines=lines,
                            found=len(found),
                            wanted=len(wanted),
                        ),
                        done,
                    )
            # 欄位: accession、accession.version、taxid、gi
            accession, _, rest = line.partition(b"\t")
            if accession in wanted_bytes:
                versioned, _, rest = rest.partition(b"\t")
                taxid = rest.partition(b"\t")[0].strip()
                f_out.write(versioned + b" " + taxid + b"\n")
                found[accession.decode()] = taxid.decode()
    logger.info(
        tr(
            "共讀取 {lines} 行，查到 {found} / {wanted} 個 accession 的 taxid",
            lines=lines,
            found=len(found),
            wanted=len(wanted),
        )
    )
    return found


@dataclass(frozen=True)
class FastaScan:
    """FASTA 標頭的掃描結果"""

    total: int  # 序列總數
    multi_headers: int  # ID 是多個 accession 以 ; 連接的序列數
    too_long: int  # 單一 ID 卻超過長度上限的序列數 (無法自動處理)
    first_too_long: str
    single_ids: frozenset[str]  # 所有單一 ID (挑代表 accession 時用來避免撞名)
    multi_accessions: frozenset[str]  # 多重標頭涉及的所有 accession (不含版本號)
    multi_ids: tuple[str, ...] = ()  # 多重標頭的 ID 原文 (依檔案順序)
    duplicate_ids: tuple[str, ...] = ()  # 重複出現的單一 ID (makeblastdb -parse_seqids 會拒絕)
    empty_headers: int = 0  # 標頭沒有 ID 的序列數

    @property
    def accessions(self) -> frozenset[str]:
        """FASTA 用得到的所有 accession (不含版本號), 用來篩選 accession2taxid"""
        return self.accessions_excluding(frozenset())

    def accessions_excluding(self, known: Set[str]) -> frozenset[str]:
        """同 accessions, 但不含 known 內的單一 ID (已由序列對照表指定 taxid, 不必再查)

        ID 可能是 `gb|MN473720.1|` 這種以 | 分隔的形式, 所以每一段都列入;
        多列入不是 accession 的字串沒有影響 (在 accession2taxid 裡查不到而已)。
        """
        singles = {
            _strip_version(part)
            for seq_id in self.single_ids - known
            for part in seq_id.split("|")
            if part
        }
        return frozenset(singles) | self.multi_accessions


@dataclass(frozen=True)
class MultiTaxidRecord:
    """一條「同一序列對應多個 taxid」的記錄"""

    representative: str
    accessions: tuple[str, ...]
    taxids: tuple[str, ...]  # 與 accessions 對應; 查不到的是空字串


@dataclass(frozen=True)
class NormalizeResult:
    """多重 accession 標頭正規化的結果"""

    normalized: int  # 改寫的標頭數
    not_first: int  # 第一個 accession 不能用 (沒有 taxid 或已被使用) 而改用後面的
    unmapped: int  # 所有 accession 都查不到 taxid
    multi_taxid: tuple[MultiTaxidRecord, ...]
    unmapped_headers: tuple[str, ...] = ()  # 查不到 taxid 的多重標頭原文
    taxids: tuple[str, ...] = ()  # 每條改寫後的序列採用的 taxid (查不到的不列)


def _strip_version(accession: str) -> str:
    """去掉 accession 的版本號 (MN473720.1 → MN473720); accession2taxid 第一欄不含版本號"""
    return accession.split(".")[0]


def scan_fasta_ids(fasta_path: Path) -> FastaScan:
    """建庫前先掃過 FASTA 標頭, 找出需要處理或 makeblastdb 會拒絕的 ID

    Scan FASTA headers before building, to catch IDs that need handling or that makeblastdb rejects.

    makeblastdb 要先花十幾分鐘載入 taxid 對照表才會讀到 FASTA, 標頭有問題時等於白等;
    這裡幾秒鐘就能先知道。

    Args:
        fasta_path (Path): 序列 FASTA 檔案路徑 / Sequence FASTA file path.

    Returns:
        FastaScan: 掃描結果 / Scan result.
    """
    total = 0
    multi_headers = 0
    too_long = 0
    empty_headers = 0
    first_too_long = ""
    single_ids: set[str] = set()
    duplicates: dict[str, None] = {}
    multi_ids: list[str] = []
    multi_accessions: set[str] = set()
    with fasta_path.open("rb") as f:
        for line in f:
            if not line.startswith(b">"):
                continue
            total += 1
            fields = line[1:].split()
            seq_id = fields[0].decode("utf-8", errors="replace") if fields else ""
            if not seq_id:
                empty_headers += 1
                continue
            if ";" in seq_id:
                multi_headers += 1
                multi_ids.append(seq_id)
                multi_accessions.update(_strip_version(a) for a in seq_id.split(";") if a)
                continue
            if seq_id in single_ids:
                duplicates[seq_id] = None
            single_ids.add(seq_id)
            if len(seq_id) > MAX_LOCAL_ID_LENGTH:
                too_long += 1
                if not first_too_long:
                    first_too_long = seq_id
    return FastaScan(
        total=total,
        multi_headers=multi_headers,
        too_long=too_long,
        first_too_long=first_too_long,
        single_ids=frozenset(single_ids),
        multi_accessions=frozenset(multi_accessions),
        multi_ids=tuple(multi_ids),
        duplicate_ids=tuple(duplicates),
        empty_headers=empty_headers,
    )


def normalize_multi_accession_fasta(
    fasta_path: Path,
    output_path: Path,
    taxids: Mapping[str, str],
    used_ids: frozenset[str],
) -> NormalizeResult:
    """把多重 accession 標頭改成單一 accession, 寫出新的 FASTA

    Rewrite multi-accession headers to a single accession.

    MitoFish 這類資料庫會把完全相同的序列合併成一筆, 標頭列出所有來源 accession
    (`>KF929850;HQ987855`)。makeblastdb 把整串當成一個 ID: 超過 50 字元會拒絕建庫,
    沒超過也對不到 taxid。這裡改以其中一個 accession 當 ID:
    依序取第一個「查得到 taxid 且尚未被其他序列使用」的; 都沒有就用第一個尚未被使用的。
    同一條序列若對應多個 taxid (不同物種的序列完全相同), 回傳清單讓使用者知道
    BLAST 報出的物種只是其中之一。

    Args:
        fasta_path (Path): 原始 FASTA / Original FASTA.
        output_path (Path): 正規化後的 FASTA / Normalized FASTA.
        taxids (Mapping[str, str]): accession (不含版本號) → taxid / Accession → taxid.
        used_ids (frozenset[str]): FASTA 中既有的單一 ID / Existing single IDs.

    Returns:
        NormalizeResult: 處理數量與跨 taxid 的清單 / Counts and the multi-taxid list.

    Raises:
        ValueError: 某條序列的所有 accession 都已被其他序列使用 / Every accession is already taken.
    """
    used = set(used_ids)
    normalized = not_first = unmapped = 0
    multi_taxid: list[MultiTaxidRecord] = []
    unmapped_headers: list[str] = []
    chosen_taxids: list[str] = []
    with fasta_path.open("rb") as f_in, output_path.open("wb") as f_out:
        for line in f_in:
            if not line.startswith(b">"):
                f_out.write(line)
                continue
            fields = line[1:].split()
            seq_id = fields[0].decode("utf-8", errors="replace") if fields else ""
            if ";" not in seq_id:
                f_out.write(line)
                continue

            accessions = tuple(a for a in seq_id.split(";") if a)
            found = tuple(taxids.get(_strip_version(a), "") for a in accessions)
            available = [i for i, a in enumerate(accessions) if a not in used]
            if not available:
                raise ValueError(
                    tr(
                        "標頭 {header} 的所有 accession 都已被其他序列使用，無法挑出代表 ID",
                        header=seq_id[:80],
                    )
                )
            chosen = next((i for i in available if found[i]), available[0])
            representative = accessions[chosen]
            used.add(representative)
            # 沿用原本的換行 (CRLF 的檔案不要改成混合換行)
            newline = b"\r\n" if line.endswith(b"\r\n") else b"\n"
            f_out.write(f">{representative}".encode() + newline)

            normalized += 1
            if chosen != 0:
                not_first += 1
            distinct = {t for t in found if t}
            if not distinct:
                unmapped += 1
                unmapped_headers.append(seq_id)
            else:
                chosen_taxids.append(found[chosen])
                if len(distinct) > 1:
                    multi_taxid.append(MultiTaxidRecord(representative, accessions, found))
    return NormalizeResult(
        normalized,
        not_first,
        unmapped,
        tuple(multi_taxid),
        tuple(unmapped_headers),
        tuple(t for t in chosen_taxids if t),
    )


def write_multi_taxid_report(
    output_file: Path, records: tuple[MultiTaxidRecord, ...], names: Mapping[str, str]
) -> None:
    """輸出「同一條序列對應多個物種」的清單 (Excel 可直接開啟的 TSV)"""

    def label(taxid: str) -> str:
        if not taxid:
            return tr("查不到 taxid")
        return f"{names.get(taxid, tr('查不到名稱'))} ({taxid})"

    with output_file.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f, delimiter="\t")
        writer.writerow(
            [
                tr("資料庫中的 ID"),
                tr("BLAST 會報出的物種"),
                tr("不同物種數"),
                tr("所有 accession"),
                tr("各 accession 的物種"),
            ]
        )
        for record in records:
            chosen = record.taxids[record.accessions.index(record.representative)]
            writer.writerow(
                [
                    record.representative,
                    label(chosen),
                    len({t for t in record.taxids if t}),
                    ";".join(record.accessions),
                    "; ".join(dict.fromkeys(label(t) for t in record.taxids)),
                ]
            )


# ---------------------------------------------------------------------------
# 序列對照表 (自有序列: 序列編號 → taxid)
# ---------------------------------------------------------------------------

_TAXID_PATTERN = re.compile(r"[1-9]\d*")
_EXCEL_NUMBER = re.compile(r"(\d+)\.0+")


@dataclass(frozen=True)
class SequenceTable:
    """序列對照表的讀取結果

    entries: 序列編號 → taxid (重複的編號只留第一筆, 其餘列在 duplicates)
    duplicates: 重複出現的序列編號
    invalid: 無法使用的列 ("第 N 列：原文與原因")
    header: 被當成標題列略過的第一列內容 (沒有則 None)
    """

    entries: dict[str, str]
    duplicates: tuple[str, ...]
    invalid: tuple[str, ...]
    header: tuple[str, ...] | None


def _table_rows(path: Path) -> list[list[str]]:
    """序列對照表的所有列 (每格去頭尾空白; 完全空白的列保留為空列, 讓列號對得上檔案)"""
    suffix = path.suffix.lower()
    try:
        if suffix in (".xlsx", ".xlsm"):
            frame = pd.read_excel(path, header=None, dtype=str, engine="openpyxl")
            raw = frame.fillna("").values.tolist()
        elif suffix in (".csv", ".tsv", ".txt"):
            delimiter = "," if suffix == ".csv" else "\t"
            with path.open("r", encoding="utf-8-sig", newline="") as f:
                raw = list(csv.reader(f, delimiter=delimiter))
        else:
            raise TableReadError(
                tr("不支援的檔案格式 {suffix}，請用 CSV、TSV 或 xlsx", suffix=path.suffix)
            )
    except TableReadError:
        raise
    except UnicodeDecodeError as e:
        raise TableReadError(tr("序列對照表不是 UTF-8 編碼，請另存為 UTF-8 的 CSV 或 xlsx")) from e
    except (OSError, ValueError, csv.Error) as e:
        raise TableReadError(
            tr("無法讀取序列對照表：{path}（{error}）", path=path, error=describe_error(e))
        ) from e
    return [[str(cell).strip() for cell in row] for row in raw]


def read_sequence_table(path: Path) -> SequenceTable:
    """讀序列對照表 (CSV、TSV 或 xlsx): 第一欄序列編號 (FASTA 標頭的第一個詞)、第二欄 taxid

    第一列的第二欄不是數字時視為標題列略過 (並記在 SequenceTable.header 讓介面顯示出來);
    第三欄以後不使用。xlsx 讀第一個工作表。

    Raises:
        TableReadError: 檔案讀不了或格式不支援。
    """
    entries: dict[str, str] = {}
    duplicates: dict[str, None] = {}
    invalid: list[str] = []
    header: tuple[str, ...] | None = None
    for number, row in enumerate(_table_rows(path), start=1):
        if not any(row):
            continue
        seq_id = row[0]
        taxid = row[1] if len(row) > 1 else ""
        if match := _EXCEL_NUMBER.fullmatch(taxid):  # Excel 的數字格有時讀成 9606.0
            taxid = match.group(1)
        if number == 1 and not _TAXID_PATTERN.fullmatch(taxid):
            header = tuple(row)
            continue
        if not seq_id:
            invalid.append(tr("第 {row} 列：沒有序列編號", row=number))
        elif not _TAXID_PATTERN.fullmatch(taxid):
            invalid.append(
                tr(
                    "第 {row} 列：{seq_id} 的 taxid「{taxid}」不是正整數",
                    row=number,
                    seq_id=seq_id,
                    taxid=taxid,
                )
            )
        elif seq_id in entries:
            duplicates[seq_id] = None
        else:
            entries[seq_id] = taxid
    return SequenceTable(entries, tuple(duplicates), tuple(invalid), header)


@dataclass(frozen=True)
class TableEntry:
    """序列對照表的一筆, name 是 taxdb 反查的學名 (taxdb 沒有這個 taxid 時為 None)"""

    seq_id: str
    taxid: str
    name: str | None


# ---------------------------------------------------------------------------
# 建庫
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class BuildRequest:
    """建庫所需的全部輸入 (欄位代號見 BUILD_FIELDS)

    fasta: 序列 FASTA (標頭第一個詞是序列編號)                          → "fasta"
    accession2taxid: nucl_gb.accession2taxid(.gz) 或其所在資料夾; 序列全由對照表涵蓋時可為 None → "accession2taxid"
    taxdb: taxdb.tar.gz 或已解開 taxdb.btd / taxdb.bti 的資料夾             → "taxdb"
    title: 資料庫名稱 (同時是輸出檔名; 半形英數、底線、連字號, 最長 60 字)    → "title"
    output_dir: 輸出資料夾 (不存在會建立; 路徑須為 ASCII)                    → "output"
    seq_table: 選填的序列對照表 (序列編號, taxid)                           → "seq_table"
    allow_overwrite: 輸出資料夾已有同名資料庫時是否覆蓋; 預設 False, 由呼叫端問過使用者才傳 True
    allow_unmapped: 有序列對不到 taxid 時是否仍建庫 (只給命令列腳本維持舊行為; 介面不應傳 True)
    tool_overrides: 工具名稱 → 使用者指定的路徑; 空字串或缺鍵代表自動偵測                → "tools"
    """

    fasta: Path
    accession2taxid: Path | None
    taxdb: Path
    title: str
    output_dir: Path
    seq_table: Path | None = None
    allow_overwrite: bool = False
    allow_unmapped: bool = False
    tool_overrides: Mapping[str, str] = field(default_factory=dict)


@dataclass(frozen=True)
class BuildSummary:
    """檢查通過後「將要做什麼」(給介面在開始前顯示)

    fasta_sequences: FASTA 的序列總數
    from_table: taxid 由序列對照表指定的序列數
    from_accession: 要靠 accession2taxid 查的序列數 (含多重 accession 標頭); 實際查不查得到要等執行才知道,
        查不到的會讓 run() 丟出 CODE_UNMAPPED 的 DatabasePreflightError
    multi_header_sequences: 其中標頭含多個 accession (以 ; 連接) 的序列數, 會改寫成單一 accession
    table_entries: 序列對照表的每一筆與 taxdb 反查的學名, 讓使用者確認 taxid 沒有填錯
    table_header: 被當成標題列略過的第一列 (沒有則 None)
    accession2taxid_path / accession2taxid_bytes: 實際會讀的檔案與大小 (不需要查時 None / 0)
    planned_files: 完成後輸出資料夾會有的檔案 (名稱, 資料很大時 BLAST 會分卷, 多出 名稱.NN.副檔名)
    estimated_bytes: 估計需要的磁碟空間 (估計值: FASTA 大小的 BUILD_SPACE_FACTOR 倍加 taxdb)
    free_bytes: 輸出位置的可用空間 (查不到時 None, 不是 0)
    will_overwrite: 會被覆蓋的既有檔案名稱 (allow_overwrite=True 且確實已有同名資料庫時才有)
    """

    fasta_sequences: int
    from_table: int
    from_accession: int
    multi_header_sequences: int
    table_entries: tuple[TableEntry, ...]
    table_header: tuple[str, ...] | None
    accession2taxid_path: Path | None
    accession2taxid_bytes: int
    planned_files: tuple[str, ...]
    estimated_bytes: int
    free_bytes: int | None
    will_overwrite: tuple[str, ...]


@dataclass(frozen=True)
class BuildResult:
    """建庫完成的結果

    sequences: 資料庫的序列數 (= FASTA 序列數)
    from_table / from_accession / unmapped: 各來源的序列數; unmapped 只有 allow_unmapped=True 時可能 > 0
    taxid_count: 不同的 taxid 數 (不一定都是種, 取決於 taxid 的階層)
    taxid_without_name: 其中 taxdb 查不到名稱的 taxid 數 (BLAST 結果的學名會是 N/A)
    multi_taxid_count / multi_taxid_report: 同一序列對應多個物種的序列數與報告檔 (沒有則 0 / None)
    no_taxid_report: 對不到 taxid 的序列清單檔 (沒有則 None)
    record_file: 本次建庫的記錄檔 (來源檔、日期、序列數、工具版本)
    files: 輸出資料夾內這個資料庫的檔案
    """

    database_name: str
    output_dir: Path
    sequences: int
    from_table: int
    from_accession: int
    unmapped: int
    taxid_count: int
    taxid_without_name: int
    multi_taxid_count: int
    multi_taxid_report: Path | None
    no_taxid_report: Path | None
    record_file: Path
    files: tuple[Path, ...]


# makeblastdb -parse_seqids 產生的檔案 (BLAST v5); 實際另有 .njs 與分卷, 這裡只列固定會有的
PLANNED_EXTENSIONS = ("ndb", "nhr", "nin", "njs", "nog", "nos", "not", "nsq", "ntf", "nto")


@dataclass
class BuildRun:
    """通過檢查、可以執行的建庫 (prepare_build 的結果); 內部欄位不要直接用"""

    summary: BuildSummary
    request: BuildRequest
    _scan: FastaScan = field(repr=False)
    _table: dict[str, str] = field(repr=False)
    _taxdb: StagedTaxdb = field(repr=False)
    _accession_file: Path | None = field(repr=False)
    _tool_statuses: list[ToolStatus] = field(repr=False)

    def discard(self) -> None:
        """不執行了 (使用者改了輸入或離開頁面): 刪除檢查階段留下的暫存檔"""
        self._taxdb.cleanup()

    def run(
        self, report: ProgressReporter | None = None, cancel: threading.Event | None = None
    ) -> BuildResult:
        """建庫 (耗時, 介面應在背景執行緒呼叫)

        Raises:
            DatabasePreflightError: 有序列對不到 taxid (code=CODE_UNMAPPED, items 是全部的編號)。
            TaskCancelled: 使用者取消 (cancel 被 set)。
            DatabaseJobError: 其他失敗, 訊息含步驟、輸入與原始錯誤。
        """
        job = _BuildJob(self, report, cancel)
        try:
            return job.execute()
        finally:
            self._taxdb.cleanup()


class _BuildJob:
    """BuildRun.run 的實作: 持有這次執行建立的資料夾與檔案, 失敗或取消時清掉"""

    def __init__(
        self, run: BuildRun, report: ProgressReporter | None, cancel: threading.Event | None
    ) -> None:
        self.run = run
        self.request = run.request
        self.report = report
        self.cancel = cancel
        self.output_dir = run.request.output_dir
        self.title = run.request.title
        self.created: list[Path] = []  # 這次建立的檔案 (失敗或取消時刪掉)
        self.temp_dir: Path | None = None
        self.step = tr("準備")

    def _say(self, text: str, fraction: float | None = None) -> None:
        _say(self.report, text, fraction)

    def execute(self) -> BuildResult:
        try:
            result = self._build()
        except (TaskCancelled, DatabasePreflightError, DatabaseJobError):
            self._rollback()
            raise
        except Exception as e:
            self._rollback()
            logger.exception(tr("建庫過程中發生錯誤"))
            raise DatabaseJobError(
                tr(
                    "建庫失敗（步驟：{step}）\n輸入：FASTA {fasta}，BLAST 資料庫名稱 {title}，輸出資料夾 {output}\n"
                    "原因：{error}",
                    step=self.step,
                    fasta=self.request.fasta,
                    title=self.title,
                    output=self.output_dir,
                    error=describe_error(e),
                )
            ) from e
        finally:
            if self.temp_dir is not None:
                shutil.rmtree(self.temp_dir, ignore_errors=True)
        return result

    def _rollback(self) -> None:
        """刪掉這次產生的檔案 (取消或失敗時不留半成品); 使用者原有的檔案不動"""
        for path in self.created:
            path.unlink(missing_ok=True)
        self.created.clear()

    def _create_file(self, path: Path) -> Path:
        self.created.append(path)
        return path

    def _build(self) -> BuildResult:
        request, scan = self.request, self.run._scan
        table = self.run._table
        _check_cancel(self.cancel)

        self.step = tr("建立輸出資料夾")
        self.output_dir.mkdir(parents=True, exist_ok=True)
        # 暫存資料夾 (makeblastdb 的 cwd): 路徑含空白時 makeblastdb 會失敗, 改放不含空白的位置
        self.temp_dir = Path(tempfile.mkdtemp(prefix="temp_", dir=blast_work_dir(self.output_dir)))
        if self.temp_dir.parent != self.output_dir:
            logger.info(
                tr("輸出資料夾的路徑含空白，改在 {path} 建庫後搬進輸出資料夾", path=self.temp_dir)
            )

        # 步驟 1: taxid 對照表 (序列對照表優先, 其餘查 accession2taxid)
        self.step = tr("建立 taxid 對照表")
        taxid_map = self.temp_dir / "taxidmapfile.txt"
        found: dict[str, str] = {}
        accession_map = self.temp_dir / "from_accession2taxid.txt"
        accession_map.write_bytes(b"")
        wanted = scan.accessions_excluding(table.keys())
        if self.run._accession_file is not None and wanted:
            self._say(tr("=== 步驟 1：查詢 accession2taxid ==="), 0.02)
            found = parse_accession2taxid(
                self.run._accession_file,
                accession_map,
                wanted,
                self._lookup_progress,
                self.cancel,
            )
        _check_cancel(self.cancel)

        # 序列編號 → 採用的 taxid; 對不到的全部列出
        single_taxids: dict[str, str] = {}
        missing: list[str] = []
        for seq_id in sorted(scan.single_ids):
            if seq_id in table:
                single_taxids[seq_id] = table[seq_id]
                continue
            hit = next(
                (found[_strip_version(p)] for p in seq_id.split("|") if _strip_version(p) in found),
                "",
            )
            if hit:
                single_taxids[seq_id] = hit
            else:
                missing.append(seq_id)

        fasta_path = request.fasta
        multi_taxid_report: Path | None = None
        multi_taxid_count = 0
        multi_taxids: tuple[str, ...] = ()
        normalized_fasta = self.temp_dir / "normalized.fasta"
        if scan.multi_headers:
            self.step = tr("整理多重 accession 標頭")
            self._say(tr("=== 步驟 2：整理多重 accession 標頭 ==="), 0.75)
            result = normalize_multi_accession_fasta(
                request.fasta, normalized_fasta, found, scan.single_ids
            )
            fasta_path = normalized_fasta
            multi_taxids = result.taxids
            missing.extend(result.unmapped_headers)
            logger.info(
                tr(
                    "已改寫 {normalized} 條標頭：其中 {not_first} 條的第一個 accession 不能用"
                    "（沒有 taxid 或已被使用）而改用後面的，{unmapped} 條所有 accession 都查不到 taxid"
                    "（物種名會是 N/A）",
                    normalized=result.normalized,
                    not_first=result.not_first,
                    unmapped=result.unmapped,
                )
            )
            multi_taxid_count = len(result.multi_taxid)
            if result.multi_taxid:
                multi_taxid_report = self._create_file(
                    self.output_dir / f"{self.title}_multi_taxid.tsv"
                )
                names = read_taxdb_names(
                    self.run._taxdb.directory,
                    {t for r in result.multi_taxid for t in r.taxids if t},
                )
                write_multi_taxid_report(multi_taxid_report, result.multi_taxid, names)
                logger.warning(
                    tr(
                        "{count} 條序列對應到多個物種（不同物種的序列完全相同），"
                        "BLAST 只會報出其中一個；清單見 {path}",
                        count=multi_taxid_count,
                        path=multi_taxid_report,
                    )
                )

        no_taxid_report: Path | None = None
        if missing:
            no_taxid_report = self._create_file(self.output_dir / f"{self.title}_no_taxid.txt")
            no_taxid_report.write_text("\n".join(missing) + "\n", encoding="utf-8")
            if not request.allow_unmapped:
                problem = FieldProblem(
                    "fasta",
                    CODE_UNMAPPED,
                    tr("有序列對不到 taxid"),
                    _list_message(
                        tr(
                            "有 {count} 條序列對不到 taxid，未建庫。若是自己定序的序列，"
                            "請展開「有自己定序的序列（沒有 accession）」，在序列對照表補上這些編號；"
                            "否則請確認它們是正確的 accession：",
                            count=len(missing),
                        ),
                        missing,
                    )
                    + "\n"
                    + tr("完整清單：{path}", path=no_taxid_report),
                    tuple(missing),
                )
                logger.error(problem.message)
                # 清單檔是使用者要看的結果, 留在輸出資料夾; 其餘 (報告等) 由 rollback 清掉
                self.created.remove(no_taxid_report)
                raise DatabasePreflightError([problem])
            logger.warning(
                tr(
                    "{count} 條序列的 ID 查不到 taxid（物種名會是 N/A），清單見 {path}",
                    count=len(missing),
                    path=no_taxid_report,
                )
            )

        # 步驟 3: 在暫存資料夾建庫 (失敗或取消時, 輸出資料夾裡原有的檔案完全沒動過)
        map_lines = [
            f"{seq_id} {taxid}\n" for seq_id, taxid in table.items() if seq_id in scan.single_ids
        ]
        taxid_map.write_text(
            "".join(map_lines) + accession_map.read_text(encoding="utf-8"), encoding="utf-8"
        )
        self.step = tr("執行 makeblastdb")
        self._say(tr("=== 步驟 3：建立 BLAST 資料庫 ==="), 0.8)
        makeblastdb = tool_paths(self.run._tool_statuses)["makeblastdb"]
        # makeblastdb 的 -out 參數是資料庫的基礎名稱(不含副檔名)
        cmd = [
            str(makeblastdb),
            "-in",
            _blast_in_argument(fasta_path),
            "-dbtype",
            "nucl",
            "-title",
            self.title,
            "-parse_seqids",
            "-taxid_map",
            str(taxid_map),
            "-out",
            self.title,
        ]
        logger.info(tr("執行命令：{command}", command=" ".join(cmd)))
        logger.info(tr("執行目錄：{path}", path=self.temp_dir))
        run_command(cmd, cwd=self.temp_dir, check=True, capture_output=True, cancel=self.cancel)

        self.step = tr("確認建庫結果")
        built = _existing_database_files(self.temp_dir, self.title)
        built_names = {f.name for f in built}
        missing_files = [
            f"{self.title}.{ext}"
            for ext in ("ndb", "nin", "nsq")
            if f"{self.title}.{ext}" not in built_names
        ]
        if missing_files and not any(f.suffix == ".nal" for f in built):
            raise DatabaseJobError(
                tr(
                    "makeblastdb 結束了但缺少必要檔案：{files}（輸出資料夾 {output}）",
                    files=join_items(missing_files),
                    output=self.temp_dir,
                )
            )
        _check_cancel(self.cancel)

        # 步驟 4: 建庫成功才換掉輸出資料夾裡的同名檔案, 並放進 taxdb
        self.step = tr("安裝 BLAST 資料庫與 taxdb")
        self._say(tr("=== 步驟 4：安裝 BLAST 資料庫與 taxdb ==="), 0.95)
        if request.allow_overwrite:
            for path in _existing_database_files(self.output_dir, self.title):
                logger.warning(tr("覆蓋既有檔案：{path}", path=path))
                path.unlink()
        files_list: list[Path] = []
        for path in built:
            target = self.output_dir / path.name
            files_list.append(self._create_file(_move_file(path, target)))
        for source in self.run._taxdb.files:
            target = self.output_dir / source.name
            shutil.copy2(source, target)
            logger.info(tr("已複製 taxdb 檔案：{path}", path=target))
        files = tuple(sorted(files_list))

        # 統計與記錄檔
        self.step = tr("寫入紀錄檔")
        all_taxids = [*single_taxids.values(), *multi_taxids]
        distinct = set(all_taxids)
        names_found = read_taxdb_names(self.output_dir, distinct)
        no_name = len(distinct - names_found.keys())
        from_table = sum(1 for seq_id in scan.single_ids if seq_id in table)
        unmapped = len(missing)
        from_accession = scan.total - from_table - unmapped
        record = self._create_file(self.output_dir / f"{self.title}_build_record.txt")
        write_versions_file(
            record,
            self.run._tool_statuses,
            parameters=self._record_parameters(
                scan.total, from_table, from_accession, unmapped, len(distinct), no_name
            ),
        )
        self._say(tr("BLAST 資料庫建立完成：{path}", path=self.output_dir), 1.0)
        self.created.clear()  # 成功: 不再回收
        return BuildResult(
            database_name=self.title,
            output_dir=self.output_dir,
            sequences=scan.total,
            from_table=from_table,
            from_accession=from_accession,
            unmapped=unmapped,
            taxid_count=len(distinct),
            taxid_without_name=no_name,
            multi_taxid_count=multi_taxid_count,
            multi_taxid_report=multi_taxid_report,
            no_taxid_report=no_taxid_report,
            record_file=record,
            files=files,
        )

    def _lookup_progress(self, text: str, fraction: float | None = None) -> None:
        # 查 accession2taxid 佔整體進度的 0.02 到 0.75
        # 只回報給介面, 不寫 log: 每幾秒一次, 寫進去會把 log 洗掉
        mapped = None if fraction is None else 0.02 + fraction * 0.73
        if self.report is not None:
            self.report(text, mapped)

    def _record_parameters(
        self,
        sequences: int,
        from_table: int,
        from_accession: int,
        unmapped: int,
        taxid_count: int,
        no_name: int,
    ) -> dict[str, object]:
        request, run = self.request, self.run

        def source(path: Path | None) -> str:
            if path is None or not path.exists():
                return tr("未使用")
            if path.is_dir():
                return str(path)
            return f"{path} ({_mtime_text(path)})"

        return {
            tr("BLAST 資料庫名稱"): self.title,
            tr("序列 FASTA"): source(request.fasta),
            "accession2taxid": source(run._accession_file),
            "taxdb": source(request.taxdb),
            tr("序列對照表"): source(request.seq_table),
            tr("序列數"): sequences,
            tr("taxid 來自序列對照表"): from_table,
            tr("taxid 來自 accession2taxid"): from_accession,
            tr("對不到 taxid 的序列數"): unmapped,
            tr("不同的 taxid 數"): taxid_count,
            tr("taxdb 查不到名稱的 taxid 數"): no_name,
        }


def _blast_in_argument(path: Path) -> str:
    """makeblastdb -in 的參數值: 含空白的路徑要把雙引號包在值裡 (所有系統都一樣)

    -in 可以一次給多個檔 (空白分隔), 所以 makeblastdb 自己會把值在空白處切開: 只靠 subprocess 的
    參數分隔不夠, 它會去找路徑的前半段而報「File ... does not exist」。
    加引號後可用: 實測 Windows 11 的 BLAST+ 2.17.0 與 Linux (ubuntu:24.04 容器) 的 2.12.0;
    Linux 的 2.17.0 只實測到「不加引號會失敗」, 加引號的結果還沒有在 2.17.0 上跑過。
    曾經只在 Windows 加引號, Linux 上 FASTA 路徑含空白時建庫失敗 (2026-12-13 容器複驗抓到)。
    -out 與 -taxid_map 相反 (加引號反而被拒), 所以只有 -in 走這裡。
    """
    text = str(path)
    return f'"{text}"' if " " in text else text


def _move_file(source: Path, target: Path) -> Path:
    """搬檔並覆蓋同名檔; 跨磁碟時改成複製後刪除 (暫存資料夾可能不在輸出資料夾的磁碟上)"""
    try:
        return source.replace(target)
    except OSError:
        shutil.copy2(source, target)
        source.unlink()
        return target


def prepare_build(
    request: BuildRequest,
    report: ProgressReporter | None = None,
    cancel: threading.Event | None = None,
) -> BuildRun:
    """建庫前的檢查與準備, 通過後回傳可執行的 BuildRun

    這一步會讀完 FASTA 標頭、序列對照表, 並把 taxdb.tar.gz 解壓到暫存資料夾來確認可用
    (數秒到數十秒), 介面應在背景執行緒呼叫; 不會讀 accession2taxid 也不會寫輸出資料夾。
    各欄位獨立檢查, 一次回報所有問題。

    Raises:
        DatabasePreflightError: 任何一項檢查沒過 (problems 逐欄位列出)。
        TaskCancelled: cancel 被 set。
    """
    # 路徑一開始就轉成絕對路徑: makeblastdb 的 cwd 是暫存資料夾, 相對路徑會指到別的地方
    request = replace(
        request,
        fasta=_absolute(request.fasta),
        accession2taxid=_absolute_or_none(request.accession2taxid),
        taxdb=_absolute(request.taxdb),
        output_dir=_absolute(request.output_dir),
        seq_table=_absolute_or_none(request.seq_table),
    )
    problems: list[FieldProblem] = []

    def add(
        field_name: str,
        title: str,
        message: str,
        items: tuple[str, ...] = (),
        code: str = "invalid",
    ) -> None:
        logger.error(message)
        problems.append(FieldProblem(field_name, code, title, message, items))

    # 工具
    explicit = {name: path for name, path in request.tool_overrides.items() if path}
    statuses = check_tools(BUILD_TOOLS, explicit=explicit)
    if tool_problems := format_problems(statuses):
        add("tools", tr("工具檢查失敗"), tool_problems)

    # 名稱與輸出資料夾
    title = request.title
    if not NAME_PATTERN.fullmatch(title):
        add(
            "title",
            tr("名稱不可用"),
            tr(
                "BLAST 資料庫名稱只能用英文字母、數字、底線與連字號，並以英文字母或數字開頭，"
                "最長 60 字（目前：{title}）",
                title=title or tr("空白"),
            ),
        )
    output_dir = request.output_dir
    will_overwrite: tuple[str, ...] = ()
    if output_dir.exists() and not output_dir.is_dir():
        add(
            "output",
            tr("輸出資料夾不可用"),
            tr("輸出資料夾的路徑是檔案，不是資料夾：{path}", path=output_dir),
        )
    elif problem := blast_path_problem(output_dir, tr("輸出資料夾")):
        add("output", *problem)
    elif not _creatable_dir(output_dir):
        add("output", tr("無法寫入"), tr("無法在此建立或寫入輸出資料夾：{path}", path=output_dir))
    elif NAME_PATTERN.fullmatch(title) and (
        existing := _existing_database_files(output_dir, title)
    ):
        names = tuple(f.name for f in existing)
        if request.allow_overwrite:
            will_overwrite = names
        else:
            add(
                "output",
                tr("已有同名 BLAST 資料庫"),
                _list_message(
                    tr(
                        "輸出資料夾已有名為 {title} 的 BLAST 資料庫，建庫會覆蓋這些檔案：",
                        title=title,
                    ),
                    names,
                ),
                names,
                code=CODE_EXISTS,
            )

    # FASTA
    scan: FastaScan | None = None
    fasta = request.fasta
    if not fasta.is_file():
        add("fasta", tr("找不到檔案"), tr("序列 FASTA 不存在：{path}", path=fasta))
    else:
        _say(report, tr("檢查 FASTA 標頭…"))
        try:
            scan = scan_fasta_ids(fasta)
        except OSError as e:
            add(
                "fasta",
                tr("無法讀取"),
                tr("無法讀取序列 FASTA：{path}（{error}）", path=fasta, error=describe_error(e)),
            )
    _check_cancel(cancel)
    if scan is not None:
        logger.info(tr("FASTA 共 {count} 條序列", count=scan.total))
        if scan.multi_headers:
            logger.info(
                tr(
                    "{count} 條序列的標頭含多個 accession（以 ; 連接），建庫時會改以其中一個 accession 為 ID",
                    count=scan.multi_headers,
                )
            )
        if scan.total == 0:
            add("fasta", tr("沒有序列"), tr("FASTA 裡沒有任何序列：{path}", path=fasta))
        if scan.empty_headers:
            add(
                "fasta",
                tr("標頭沒有序列編號"),
                tr("{count} 條序列的標頭（> 之後）沒有序列編號", count=scan.empty_headers),
            )
        if scan.too_long:
            add(
                "fasta",
                tr("序列編號太長"),
                tr(
                    "{count} 條序列的 ID 超過 {limit} 字元，makeblastdb -parse_seqids 會拒絕建庫。"
                    "第一筆：{first}... 請先把標頭改成單一 accession 再建庫。",
                    count=scan.too_long,
                    limit=MAX_LOCAL_ID_LENGTH,
                    first=scan.first_too_long[:80],
                ),
            )
        if scan.duplicate_ids:
            add(
                "fasta",
                tr("序列編號重複"),
                _list_message(
                    tr(
                        "FASTA 裡有 {count} 個序列編號重複出現，makeblastdb 會拒絕建庫：",
                        count=len(scan.duplicate_ids),
                    ),
                    scan.duplicate_ids,
                ),
                scan.duplicate_ids,
            )

    # taxdb
    staged: StagedTaxdb | None = None
    if not request.taxdb.exists():
        add("taxdb", tr("找不到檔案"), tr("taxdb 不存在：{path}", path=request.taxdb))
    else:
        _say(report, tr("檢查 taxdb…"))
        try:
            staged = stage_taxdb(request.taxdb)
        except TaxdbError as e:
            add("taxdb", tr("taxdb 無法使用"), str(e))
    _check_cancel(cancel)

    try:
        # 序列對照表
        table: dict[str, str] = {}
        table_header: tuple[str, ...] | None = None
        table_entries: tuple[TableEntry, ...] = ()
        if request.seq_table is not None:
            if not request.seq_table.is_file():
                add(
                    "seq_table",
                    tr("找不到檔案"),
                    tr("序列對照表不存在：{path}", path=request.seq_table),
                )
            else:
                try:
                    parsed = read_sequence_table(request.seq_table)
                except TableReadError as e:
                    add("seq_table", tr("無法讀取"), str(e))
                else:
                    table, table_header = parsed.entries, parsed.header
                    if not parsed.entries and not parsed.invalid:
                        add("seq_table", tr("沒有資料"), tr("序列對照表沒有任何資料列"))
                    if parsed.invalid:
                        add(
                            "seq_table",
                            tr("有無法使用的列"),
                            _list_message(
                                tr("序列對照表有 {count} 列無法使用：", count=len(parsed.invalid)),
                                parsed.invalid,
                            ),
                            parsed.invalid,
                        )
                    if parsed.duplicates:
                        add(
                            "seq_table",
                            tr("序列編號重複"),
                            _list_message(
                                tr(
                                    "序列對照表有 {count} 個序列編號重複出現：",
                                    count=len(parsed.duplicates),
                                ),
                                parsed.duplicates,
                            ),
                            parsed.duplicates,
                        )
                    if scan is not None:
                        absent = tuple(sorted(set(table) - scan.single_ids))
                        if absent:
                            add(
                                "seq_table",
                                tr("FASTA 裡沒有這些編號"),
                                _list_message(
                                    tr(
                                        "序列對照表有 {count} 個編號在 FASTA 裡找不到（編號須與 FASTA 標頭 > 後、第一個空白前的部分完全相同）：",
                                        count=len(absent),
                                    ),
                                    absent,
                                ),
                                absent,
                            )
                    if staged is not None and table:
                        names = read_taxdb_names(staged.directory, set(table.values()), strict=True)
                        table_entries = tuple(
                            TableEntry(seq_id, taxid, names.get(taxid))
                            for seq_id, taxid in table.items()
                        )
                        unknown = tuple(
                            f"{e.seq_id} ({e.taxid})" for e in table_entries if e.name is None
                        )
                        if unknown:
                            add(
                                "seq_table",
                                tr("taxdb 查不到這些 taxid"),
                                _list_message(
                                    tr(
                                        "序列對照表有 {count} 筆的 taxid 在 taxdb 裡不存在，請到 NCBI Taxonomy 確認：",
                                        count=len(unknown),
                                    ),
                                    unknown,
                                ),
                                unknown,
                            )

        # accession2taxid
        accession_file: Path | None = None
        from_table = from_accession = multi = 0
        if scan is not None:
            from_table = len(set(table) & scan.single_ids)
            multi = scan.multi_headers
            from_accession = scan.total - from_table - scan.empty_headers
        if request.accession2taxid is not None:
            accession_file = resolve_accession2taxid(request.accession2taxid)
            if accession_file is None:
                add(
                    "accession2taxid",
                    tr("找不到檔案"),
                    tr(
                        "找不到 nucl_gb.accession2taxid.gz：{path}",
                        path=request.accession2taxid,
                    ),
                )
        elif scan is not None and from_accession > 0 and not scan.duplicate_ids:
            add(
                "accession2taxid",
                tr("需要這個檔案"),
                tr(
                    "有 {count} 條序列要用 accession 查 taxid，請選 accession2taxid",
                    count=from_accession,
                ),
            )

        # 磁碟空間 (估計值)
        estimated = 0
        free = _free_bytes(output_dir)
        if scan is not None and staged is not None:
            estimated = fasta.stat().st_size * BUILD_SPACE_FACTOR + sum(
                f.stat().st_size for f in staged.files
            )
            if (
                free is not None
                and free < estimated
                and not any(p.field == "output" for p in problems)
            ):
                add(
                    "output",
                    tr("磁碟空間不足"),
                    tr(
                        "輸出資料夾的可用空間約 {free} MB，建庫估計需要 {need} MB",
                        free=free // 2**20,
                        need=estimated // 2**20,
                    ),
                )

        if problems or scan is None or staged is None:
            raise DatabasePreflightError(problems)

        summary = BuildSummary(
            fasta_sequences=scan.total,
            from_table=from_table,
            from_accession=from_accession,
            multi_header_sequences=multi,
            table_entries=table_entries,
            table_header=table_header,
            accession2taxid_path=accession_file if from_accession else None,
            accession2taxid_bytes=accession_file.stat().st_size
            if accession_file and from_accession
            else 0,
            planned_files=(
                *(f"{title}.{ext}" for ext in PLANNED_EXTENSIONS),
                *(f.name for f in staged.files),
                f"{title}_build_record.txt",
            ),
            estimated_bytes=estimated,
            free_bytes=free,
            will_overwrite=will_overwrite,
        )
        return BuildRun(
            summary=summary,
            request=request,
            _scan=scan,
            _table=table,
            _taxdb=staged,
            _accession_file=accession_file if from_accession else None,
            _tool_statuses=statuses,
        )
    except BaseException:
        if staged is not None:
            staged.cleanup()
        raise


# ---------------------------------------------------------------------------
# 合併
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class DatabaseSource:
    """要合併的一個來源資料庫: 所在資料夾與名稱 (介面選單的 "(Combined) 名稱" 要先去掉前綴)"""

    directory: Path
    name: str


@dataclass(frozen=True)
class MergeRequest:
    """合併所需的全部輸入 (欄位代號見 MERGE_FIELDS)

    sources: 至少兩個來源資料庫 (可以是一般資料庫或別名庫; 名稱不可重複)           → "sources"
    name: 合併後的名稱 (同 BuildRequest.title 的限制, 不可與來源同名)                → "name"
    output_dir: 輸出資料夾 (須已存在; 路徑須為 ASCII); 來源不在這裡的會複製進來     → "output"
    allow_overwrite: 輸出資料夾已有同名「別名檔」時是否覆蓋 (已有同名的真資料庫則一律拒絕)
    tool_overrides: 工具名稱 → 使用者指定的路徑                                                → "tools"
    """

    sources: tuple[DatabaseSource, ...]
    name: str
    output_dir: Path
    allow_overwrite: bool = False
    tool_overrides: Mapping[str, str] = field(default_factory=dict)


@dataclass(frozen=True)
class SourceInfo:
    """一個來源資料庫的檢查結果: kind 是 "database" 或 "combined" (別名庫); files 含它引用的所有成員的檔案"""

    name: str
    directory: Path
    kind: str
    files: tuple[Path, ...]
    total_bytes: int
    needs_copy: bool


@dataclass(frozen=True)
class MergeSummary:
    """檢查通過後「將要做什麼」(給介面在開始前顯示, 使用者按開始即視為同意複製)

    sources: 各來源
    copy_files: 要複製進輸出資料夾的檔案數 (已在輸出資料夾的不算)
    copy_bytes: 要複製的位元組數 (含必要時從來源資料夾補進來的 taxdb)
    taxdb_copied_from: taxdb 要從哪個資料夾複製 (輸出資料夾已有則 None)
    free_bytes: 輸出位置的可用空間 (查不到時 None, 不是 0)
    planned_files: 完成後會新增的檔案 (別名檔與記錄檔)
    will_overwrite: 會被覆蓋的既有別名檔 (allow_overwrite=True 且確實已有時才有)
    """

    sources: tuple[SourceInfo, ...]
    copy_files: int
    copy_bytes: int
    taxdb_copied_from: Path | None
    free_bytes: int | None
    planned_files: tuple[str, ...]
    will_overwrite: tuple[str, ...]


@dataclass(frozen=True)
class MergeResult:
    """合併完成的結果

    selector: NGS 頁資料庫選單會顯示的名稱 ("(Combined) 名稱")
    members: 別名檔 DBLIST 列出的成員
    copied_files / copied_bytes: 這次複製進輸出資料夾的檔案與位元組數 (沒有複製則為空 / 0)
    sequences: 合併後的序列總數 (blastdb_aliastool 寫在別名檔的 NSEQ); 讀不到時是 None, 不是 0
    """

    name: str
    selector: str
    output_dir: Path
    alias_file: Path
    members: tuple[str, ...]
    copied_files: tuple[Path, ...]
    copied_bytes: int
    record_file: Path
    sequences: int | None


def _inspect_source(source: DatabaseSource) -> tuple[list[Path], str, list[str]]:
    """檢查一個來源資料庫, 回傳 (檔案清單, kind, 問題清單); 問題清單空代表可用

    別名庫 (名稱.nal) 會展開 DBLIST 的成員 (成員若又是別名庫就遞迴); 成員須在同一個資料夾。
    每個實際的資料庫 (葉節點) 必須有 .nin 與 .nsq (核酸庫的索引與序列); 只有 .pin / .psq 的是蛋白質庫。
    """
    directory, name = source.directory, source.name
    problems: list[str] = []
    files: dict[str, Path] = {}
    if not directory.is_dir():
        return [], "database", [tr("資料夾不存在：{path}", path=directory)]
    present = {f.name: f for f in directory.iterdir() if f.is_file()}
    kind = "combined" if f"{name}.nal" in present else "database"
    seen: set[str] = set()

    def visit(member: str) -> None:
        if member in seen:
            return
        seen.add(member)
        pattern = _database_file_pattern(member)
        own = {n: f for n, f in present.items() if pattern.fullmatch(n)}
        if not own:
            protein = re.compile(rf"{re.escape(member)}(\.\d{{2}})?\.p[a-z]{{2}}", re.IGNORECASE)
            if any(protein.fullmatch(n) for n in present):
                problems.append(tr("{name} 是蛋白質資料庫，只能合併核酸資料庫", name=member))
            else:
                problems.append(
                    tr("找不到 BLAST 資料庫 {name}（資料夾 {path}）", name=member, path=directory)
                )
            return
        files.update(own)
        if f"{member}.nal" in own:
            try:
                members = _alias_members(own[f"{member}.nal"])
            except OSError as e:
                problems.append(
                    tr("無法讀取別名檔 {name}.nal：{error}", name=member, error=describe_error(e))
                )
                return
            for child in members:
                visit(child)
            return
        lowered = {n.lower() for n in own}
        for ext in ("nin", "nsq"):
            if f"{member}.{ext}".lower() not in lowered:
                problems.append(
                    tr("{name} 缺少 {ext} 檔案，BLAST 資料庫不完整", name=member, ext=f".{ext}")
                )

    visit(name)
    return sorted(files.values()), kind, problems


def _absolute(path: Path) -> Path:
    """轉成絕對路徑 (不解析連結, 與 blast_can_read 看的是同一個字串)"""
    return Path(os.path.abspath(path))


def _absolute_or_none(path: Path | None) -> Path | None:
    return None if path is None else _absolute(path)


def _same_dir(a: Path, b: Path) -> bool:
    return a.resolve() == b.resolve()


def _needs_copy_file(source: Path, target: Path) -> bool | None:
    """target 不存在 → True (要複製); 已有同大小同修改時間的 → False; 已有但不同 → None (衝突)"""
    if not target.exists():
        return True
    a, b = source.stat(), target.stat()
    return False if (a.st_size == b.st_size and int(a.st_mtime) == int(b.st_mtime)) else None


def prepare_merge(request: MergeRequest) -> "MergeRun":
    """合併前的檢查與準備, 通過後回傳可執行的 MergeRun

    只讀檔案屬性, 很快; 不複製、不寫輸出資料夾。各欄位獨立檢查, 一次回報所有問題。

    Raises:
        DatabasePreflightError: 任何一項檢查沒過 (problems 逐欄位列出)。
    """
    request = replace(
        request,
        sources=tuple(DatabaseSource(_absolute(s.directory), s.name) for s in request.sources),
        output_dir=_absolute(request.output_dir),
    )
    problems: list[FieldProblem] = []

    def add(
        field_name: str,
        title: str,
        message: str,
        items: tuple[str, ...] = (),
        code: str = "invalid",
    ) -> None:
        logger.error(message)
        problems.append(FieldProblem(field_name, code, title, message, items))

    explicit = {name: path for name, path in request.tool_overrides.items() if path}
    statuses = check_tools(MERGE_TOOLS, explicit=explicit)
    if tool_problems := format_problems(statuses):
        add("tools", tr("工具檢查失敗"), tool_problems)

    output_dir, name = request.output_dir, request.name
    output_ok = output_dir.is_dir()
    if not output_ok:
        add(
            "output",
            tr("資料夾不存在"),
            tr("輸出資料夾不存在，請重新選擇：{path}", path=output_dir),
        )
    elif problem := blast_path_problem(output_dir, tr("輸出資料夾")):
        output_ok = False
        add("output", *problem)
    elif not os.access(output_dir, os.W_OK):
        output_ok = False
        add("output", tr("無法寫入"), tr("無法寫入輸出資料夾：{path}", path=output_dir))

    # 來源
    source_infos: list[SourceInfo] = []
    names = [s.name for s in request.sources]
    if len(request.sources) < 2:
        add(
            "sources",
            tr("來源不足"),
            tr("合併至少需要兩個 BLAST 資料庫（目前 {count} 個）", count=len(request.sources)),
        )
    duplicated = sorted({n for n in names if names.count(n) > 1})
    if duplicated:
        add(
            "sources",
            tr("來源名稱重複"),
            tr(
                "來源 BLAST 資料庫的名稱不可重複（複製到同一個資料夾後會互相覆蓋）：{names}",
                names=join_items(duplicated),
            ),
            tuple(duplicated),
        )
    for source in request.sources:
        files, kind, source_problems = _inspect_source(source)
        if source_problems:
            add(
                "sources",
                tr("來源 BLAST 資料庫不可用"),
                _list_message(tr("來源 {name} 不可用：", name=source.name), source_problems),
                tuple(source_problems),
            )
            continue
        source_infos.append(
            SourceInfo(
                name=source.name,
                directory=source.directory,
                kind=kind,
                files=tuple(files),
                total_bytes=sum(f.stat().st_size for f in files),
                needs_copy=output_ok and not _same_dir(source.directory, output_dir),
            )
        )

    # 名稱
    will_overwrite: tuple[str, ...] = ()
    if not NAME_PATTERN.fullmatch(name):
        add(
            "name",
            tr("名稱不可用"),
            tr(
                "BLAST 資料庫名稱只能用英文字母、數字、底線與連字號，並以英文字母或數字開頭，"
                "最長 60 字（目前：{title}）",
                title=name or tr("空白"),
            ),
        )
    else:
        if name in names:
            add(
                "name",
                tr("名稱與來源相同"),
                tr("合併後的名稱不可與來源 BLAST 資料庫同名：{name}", name=name),
            )
        elif output_ok and (existing := _existing_database_files(output_dir, name)):
            existing_names = tuple(f.name for f in existing)
            if any(not n.lower().endswith(".nal") for n in existing_names):
                add(
                    "name",
                    tr("名稱已被 BLAST 資料庫使用"),
                    _list_message(
                        tr(
                            "輸出資料夾已有名為 {name} 的 BLAST 資料庫檔案，不能覆蓋，請換一個名稱：",
                            name=name,
                        ),
                        existing_names,
                    ),
                    existing_names,
                    code="taken",
                )
            elif request.allow_overwrite:
                will_overwrite = existing_names
            else:
                add(
                    "name",
                    tr("已有同名 BLAST 資料庫"),
                    _list_message(
                        tr("輸出資料夾已有名為 {name} 的合併 BLAST 資料庫，會被覆蓋：", name=name),
                        existing_names,
                    ),
                    existing_names,
                    code=CODE_EXISTS,
                )

    # 複製計畫與 taxdb
    copy_files = copy_bytes = 0
    taxdb_from: Path | None = None
    conflicts: list[str] = []
    if output_ok and not any(p.field == "sources" for p in problems):
        planned: dict[str, Path] = {}
        for info in source_infos:
            if not info.needs_copy:
                continue
            for file in info.files:
                target = output_dir / file.name
                if file.name in planned and planned[file.name] != file:
                    conflicts.append(file.name)
                    continue
                planned[file.name] = file
                state = _needs_copy_file(file, target)
                if state is None:
                    conflicts.append(file.name)
                elif state:
                    copy_files += 1
                    copy_bytes += file.stat().st_size
        if conflicts:
            add(
                "sources",
                tr("輸出資料夾已有不同的同名檔案"),
                _list_message(
                    tr(
                        "輸出資料夾已有檔名相同但內容不同的檔案，複製會覆蓋它們：",
                    ),
                    sorted(set(conflicts)),
                ),
                tuple(sorted(set(conflicts))),
            )
        if not all((output_dir / n).is_file() for n in TAXDB_FILES):
            donor = next(
                (
                    s.directory
                    for s in request.sources
                    if all((s.directory / n).is_file() for n in TAXDB_FILES)
                ),
                None,
            )
            if donor is None:
                add(
                    "output",
                    tr("缺少 taxdb"),
                    tr(
                        "輸出資料夾與來源資料夾都沒有 taxdb.btd 與 taxdb.bti，BLAST 結果印不出學名。"
                        "請把 taxdb 放進輸出資料夾：{path}",
                        path=output_dir,
                    ),
                )
            else:
                taxdb_from = donor
                copy_files += len(TAXDB_FILES)
                copy_bytes += sum((donor / n).stat().st_size for n in TAXDB_FILES)

    free = _free_bytes(output_dir) if output_ok else None
    if free is not None and free < copy_bytes and not any(p.field == "output" for p in problems):
        add(
            "output",
            tr("磁碟空間不足"),
            tr(
                "輸出資料夾的可用空間約 {free} MB，複製需要 {need} MB",
                free=free // 2**20,
                need=copy_bytes // 2**20,
            ),
        )

    if problems:
        raise DatabasePreflightError(problems)

    summary = MergeSummary(
        sources=tuple(source_infos),
        copy_files=copy_files,
        copy_bytes=copy_bytes,
        taxdb_copied_from=taxdb_from,
        free_bytes=free,
        planned_files=(f"{name}.nal", f"{name}_merge_record.txt"),
        will_overwrite=will_overwrite,
    )
    return MergeRun(summary=summary, request=request, _tool_statuses=statuses)


@dataclass
class MergeRun:
    """通過檢查、可以執行的合併 (prepare_merge 的結果)"""

    summary: MergeSummary
    request: MergeRequest
    _tool_statuses: list[ToolStatus] = field(repr=False)

    def run(
        self, report: ProgressReporter | None = None, cancel: threading.Event | None = None
    ) -> MergeResult:
        """複製來源資料庫 (必要時) 並產生別名檔 (耗時, 介面應在背景執行緒呼叫)

        Raises:
            TaskCancelled: 使用者取消; 這次複製進來的檔案會刪掉。
            DatabaseJobError: 失敗, 訊息含步驟、輸入與原始錯誤; 這次複製進來的檔案會刪掉。
        """
        request, summary = self.request, self.summary
        output_dir, name = request.output_dir, request.name
        created: list[Path] = []
        step = tr("複製 BLAST 資料庫")
        try:
            # 要複製的 (來源檔, 目標檔)
            jobs: list[tuple[Path, Path]] = []
            seen: set[str] = set()
            for info in summary.sources:
                if not info.needs_copy:
                    continue
                for file in info.files:
                    target = output_dir / file.name
                    if file.name not in seen and _needs_copy_file(file, target):
                        seen.add(file.name)
                        jobs.append((file, target))
            if summary.taxdb_copied_from is not None:
                jobs.extend(
                    (summary.taxdb_copied_from / n, output_dir / n)
                    for n in TAXDB_FILES
                    if not (output_dir / n).exists()
                )
            total = max(sum(src.stat().st_size for src, _ in jobs), 1)
            done = 0
            copied_files: list[Path] = []
            for src, target in jobs:
                _say(report, tr("複製 {name}", name=src.name), 0.9 * done / total)
                created.append(target)
                with src.open("rb") as f_in, target.open("wb") as f_out:
                    while chunk := f_in.read(COPY_CHUNK_BYTES):
                        _check_cancel(cancel)
                        f_out.write(chunk)
                        done += len(chunk)
                        if report is not None:
                            report(tr("複製 {name}", name=src.name), 0.9 * done / total)
                shutil.copystat(src, target)
                copied_files.append(target)

            step = tr("執行 blastdb_aliastool")
            _check_cancel(cancel)
            if request.allow_overwrite:
                for path in _existing_database_files(output_dir, name):
                    logger.warning(tr("覆蓋既有檔案：{path}", path=path))
                    path.unlink()
            aliastool = tool_paths(self._tool_statuses)["blastdb_aliastool"]
            members = tuple(s.name for s in request.sources)
            cmd = [
                str(aliastool),
                "-dblist",
                " ".join(members),
                "-dbtype",
                "nucl",
                "-out",
                name,
                "-title",
                name,
            ]
            _say(report, tr("產生別名檔 {name}.nal", name=name), 0.95)
            logger.info(tr("執行命令：{command}", command=" ".join(cmd)))
            alias_file = output_dir / f"{name}.nal"
            try:
                run_command(cmd, cwd=output_dir, check=True, capture_output=True, cancel=cancel)
            finally:
                if alias_file.exists():
                    created.append(alias_file)
            if not alias_file.is_file():
                raise DatabaseJobError(
                    tr("blastdb_aliastool 結束了但沒有產生 {path}", path=alias_file)
                )

            step = tr("寫入紀錄檔")
            match = re.search(
                r"^NSEQ\s+(\d+)", alias_file.read_text(errors="replace"), re.MULTILINE
            )
            sequences = int(match.group(1)) if match else None
            record = output_dir / f"{name}_merge_record.txt"
            created.append(record)
            write_versions_file(
                record,
                self._tool_statuses,
                parameters={
                    tr("合併後的名稱"): name,
                    tr("被合併的 BLAST 資料庫"): join_items(
                        f"{info.name} ({info.directory})" for info in summary.sources
                    ),
                    tr("序列數"): sequences if sequences is not None else tr("未知"),
                    tr("複製的檔案數"): len(copied_files),
                    tr("複製的位元組數"): sum(f.stat().st_size for f in copied_files),
                },
            )
            _say(report, tr("合併完成：{path}", path=alias_file), 1.0)
            return MergeResult(
                name=name,
                selector=f"(Combined) {name}",
                output_dir=output_dir,
                alias_file=alias_file,
                members=members,
                copied_files=tuple(copied_files),
                copied_bytes=sum(f.stat().st_size for f in copied_files),
                record_file=record,
                sequences=sequences,
            )
        except TaskCancelled:
            _remove_all(created)
            raise
        except DatabaseJobError:
            _remove_all(created)
            raise
        except (OSError, subprocess.CalledProcessError) as e:
            _remove_all(created)
            logger.exception(tr("合併 BLAST 資料庫時發生錯誤"))
            raise DatabaseJobError(
                tr(
                    "合併失敗（步驟：{step}）\n輸入：{sources}，合併後名稱 {name}，輸出資料夾 {output}\n"
                    "原因：{error}",
                    step=step,
                    sources=join_items(s.name for s in request.sources),
                    name=name,
                    output=output_dir,
                    error=describe_error(e),
                )
            ) from e


def _remove_all(paths: Iterable[Path]) -> None:
    for path in paths:
        path.unlink(missing_ok=True)
