"""NGS 跨樣本彙整: summary.xlsx 與 summary_long.csv

Cross-sample summary of an NGS run.

全部樣本跑完後由 NGSRun.run 呼叫一次 write_ngs_summary()。彙整只讀各步驟已寫好的檔案, 不改任何
每樣本結果檔; 數字的定義與結果頁、每樣本 xlsx 相同 (見下方各函式):
- 讀數 = 該樣本結果表 Reads 欄的總和。
- 物種 = 代表列 (Stat 空白) 的不同學名, 不含 N/A 與空白。
- *DUPE* 列沒有讀數 (那條 ZOTU 的讀數記在代表列), 所以寬表不另列 *DUPE*; 同分的物種列在「DUPE 同分物種」表。
沒有算到的格子是空白 (寬表) 或「—」(各步讀數), 不是 0。

這裡是「彙整表的欄位與定義」的唯一決定點; 之後的報告與介面讀 summary.xlsx 或呼叫這裡的函式, 不另算。
"""

from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass
import json
import math
from pathlib import Path
from typing import TYPE_CHECKING

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font
import pandas as pd

from src.ngs import (
    BLAST_MAX_TARGET_SEQS,
    IDENTITY_THRESHOLD,
    OTUTAB_IDENTITY,
    OUTPUT_FOLDERS,
    RESULT_COLUMNS,
    SUMMARY_CSV,
    SUMMARY_XLSX,
    UNOISE_ALPHA,
    UNOISE_MINSIZE,
    VSEARCH_MERGE_OPTIONS,
    AnalysisReport,
    SampleFiles,
    SampleOutcome,
    SampleStatus,
    get_database_name,
    read_otu_table,
)
from src.primers import PrimerSet
from src.sample_info import SAMPLE_COLUMN, SampleInfo
from src.utils.excel_utils import STAT_DUPE, STAT_FILTERED, STAT_NO_HIT, Reference
from src.utils.i18n import LANGUAGES, N_, join_items, tr, tr_in
from src.utils.logger_utils import get_logger
from src.utils.path_utils import atomic_target
from src.utils.subprocess_utils import describe_error
from src.utils.tools import get_version_number

if TYPE_CHECKING:
    from src.ngs import NGSRun

logger = get_logger(__name__)

# 沒有算到的格子 (失敗或沒跑到的步驟); 與 0 (量出來是 0) 分開。結果頁與報告也用這一個
NOT_COUNTED = "—"
LESS_THAN_ONE = "<1%"  # 大於 0 但四捨五入不到 1% (不顯示成 0%)

# BLAST 查不到物種名時的學名 (原樣是 "N/A"); 空白與 pandas 的 "nan" 一併視為查不到。與 ngs.summarize_result 相同
_UNNAMED = frozenset({"", "N/A", "nan"})
UNNAMED_LABEL = "N/A"

# 長表 (與 summary_long.csv) 的欄位; 欄名固定英文, 與每樣本結果檔相同, 方便 R / phyloseq 直接讀
LONG_COLUMNS = (
    "Sample",
    "OTU",
    "Scientific_name",
    "Stat",
    "Reads",
    "Ratio",
    "Identity",
    "Coverage",
    "Accession_number",
)
# 有對照表時加在長表與寬表的欄位 (Reference.annotate 併進來的欄位中取這三欄)
REFERENCE_COLUMNS = ("Family", "Family_cn", "Scientific_name_cn")


@dataclass(frozen=True)
class StepColumn:
    """各步讀數表的一欄: 標題、定義 (都是 N_ 標記) 與屬於哪一步 (OUTPUT_FOLDERS 的資料夾名稱)"""

    key: str
    title: str
    definition: str
    folder: str


# 各步讀數表的欄位 (唯一決定點): 標題帶單位, 定義寫進「說明」表; 數法見 count_steps()
STEP_COLUMNS = (
    StepColumn(
        "input_pairs",
        N_("輸入（read 對）"),
        N_(
            "cutadapt 讀進的 read 對數；取自 A_primer_trimming/report/樣本.cutadapt.json 的 read_counts.input。"
        ),
        "A_primer_trimming",
    ),
    StepColumn(
        "trimmed",
        N_("A 修剪後（read 對）"),
        N_("A_primer_trimming 的 R1 FASTQ 紀錄數（R1、R2 成對保留，數量相同）。"),
        "A_primer_trimming",
    ),
    StepColumn(
        "merged",
        N_("B 合併後（序列）"),
        N_("B_merged 的 FASTQ 紀錄數；一條合併後的序列來自一個 read 對。"),
        "B_merged",
    ),
    StepColumn(
        "quality",
        N_("C 品質截斷後（序列）"),
        N_("C_quality 的 FASTQ 紀錄數。"),
        "C_quality",
    ),
    StepColumn(
        "length",
        N_("D 長度過濾後（序列）"),
        N_("D_length 的 FASTA 紀錄數。"),
        "D_length",
    ),
    StepColumn(
        "uniques",
        N_("E 獨特序列（條）"),
        N_("E_uniques 的 FASTA 紀錄數，是不重複的序列條數，不是讀數。"),
        "E_uniques",
    ),
    StepColumn(
        "zotus",
        N_("F ZOTU（條）"),
        N_("F_OTUs 的 FASTA 紀錄數，是 ZOTU 條數，不是讀數。"),
        "F_OTUs",
    ),
    StepColumn(
        "mapped",
        N_("G 對回 ZOTU 的讀數"),
        N_(
            "G_OTUtable 的 OTU 表讀數總和。對回 ZOTU 的是 B 合併後的序列（未經 C、D 過濾），"
            "所以可能大於 C、D 欄。"
        ),
        "G_OTUtable",
    ),
    StepColumn(
        "result_reads",
        N_("I 結果表讀數"),
        N_("I_sorted_blasts 的樣本結果檔 Reads 欄總和，即結果頁的讀數。"),
        "I_sorted_blasts",
    ),
    StepColumn(
        "no_hit_reads",
        N_("I 其中 NO HIT 讀數"),
        N_("結果檔中 Stat 為 *NO HIT* 的列的 Reads 總和；已包含在前一欄。"),
        "I_sorted_blasts",
    ),
)


@dataclass(frozen=True)
class MethodFacts:
    """方法段落用到的事實; 全部取自這次分析實際使用的設定與工具檢查結果 (寫 versions.txt 的同一份)

    tool_versions: 工具名稱 → 版本; None 代表沒有取得版本 (不是沒有版本)。
    """

    sample_count: int
    primer_set: PrimerSet
    quality_threshold: int
    length_threshold: int
    database_name: str
    tool_versions: Mapping[str, str | None]
    app_version: str | None
    reference_name: str | None


@dataclass(frozen=True)
class SummaryFiles:
    """寫出的彙整檔; problems 是數不到的檔案等需要告知使用者的事 (也寫在「說明」表)"""

    xlsx: Path
    csv: Path
    data: "Summary"  # 算好的內容; 報告 (src/report.py) 用這一份, 不重讀檔案
    problems: tuple[str, ...] = ()


def percent_text(part: int | None, total: int | None) -> str:
    """部分讀數占總讀數的百分比文字 (整數, 四捨五入); 結果頁與報告共用

    總讀數是 None 或 0、或 part 是 None 時是「算不出來」, 顯示 NOT_COUNTED, 不除以零、不湊 0%。
    量出來的 0 顯示 0%; 大於 0 但不到 0.5% 顯示 LESS_THAN_ONE。
    """
    if part is None or not total:
        return NOT_COUNTED
    if part <= 0:
        return "0%"
    ratio = part / total * 100
    if ratio < 0.5:
        return LESS_THAN_ONE
    return f"{math.floor(ratio + 0.5)}%"


# ---------- 讀檔與計數 ----------

_CHUNK = 8 * 1024 * 1024


def count_fastq_records(path: Path) -> int:
    """FASTQ 的紀錄數 (每筆四行; 行數不是 4 的倍數時丟 ValueError, 不猜)

    Raises:
        OSError: 讀不到 / Cannot read.
        ValueError: 格式不對 / Not a 4-line FASTQ.
    """
    lines = 0
    last = b"\n"
    with path.open("rb") as handle:
        while chunk := handle.read(_CHUNK):
            lines += chunk.count(b"\n")
            last = chunk[-1:]
    if last != b"\n":
        lines += 1
    if lines % 4:
        raise ValueError(tr("FASTQ 行數 {lines} 不是 4 的倍數：{path}", lines=lines, path=path))
    return lines // 4


def count_fasta_records(path: Path) -> int:
    """FASTA 的紀錄數: 以 '>' 開頭的行數

    Raises:
        OSError: 讀不到 / Cannot read.
    """
    count = 0
    previous = b"\n"
    with path.open("rb") as handle:
        while chunk := handle.read(_CHUNK):
            count += chunk.count(b"\n>")
            if previous == b"\n" and chunk[:1] == b">":
                count += 1
            previous = chunk[-1:]
    return count


def read_result_table(path: Path) -> pd.DataFrame:
    """讀回每樣本結果檔 (I_sorted_blasts/樣本.xlsx), 值與檔案相同

    用 openpyxl 直接讀格子: pandas 的預設會把學名 "N/A" 當成缺值。空白的 Stat 與學名讀成 "",
    空白的 Reads / Ratio 讀成 None (沒有讀數, 不是 0)。

    Raises:
        OSError / ValueError: 檔案讀不到或沒有結果表的欄位 / Unreadable or not a result table.
    """
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = list(workbook.worksheets[0].iter_rows(values_only=True))
    finally:
        workbook.close()
    if not rows or not set(RESULT_COLUMNS) <= set(rows[0]):
        raise ValueError(tr("不是結果表（缺少欄位）：{path}", path=path))
    header = [str(cell) for cell in rows[0]]
    table = pd.DataFrame([list(row) for row in rows[1:]], columns=pd.Index(header), dtype=object)
    table = table.reindex(columns=RESULT_COLUMNS)
    for column in ("Stat", "Scientific_name", "Accession_number"):
        table[column] = [("" if value is None else str(value)) for value in table[column]]
    # dtype=object: 直接指定 list 時 pandas 會把 None 轉成 NaN (空白格變成「不是數字」)
    table["Reads"] = pd.Series(
        [_as_count(value) for value in table["Reads"]], index=table.index, dtype=object
    )
    return table


def _as_count(value: object) -> int | None:
    """讀數格: 空白是 None; 數字轉成整數 (Excel 可能存成 60.0)"""
    if value is None or value == "":
        return None
    number = float(str(value))
    if number != int(number):
        raise ValueError(tr("讀數不是整數：{value}", value=value))
    return int(number)


def _reads_total(table: pd.DataFrame, mask: Iterable[bool] | None = None) -> int:
    reads = table["Reads"] if mask is None else table.loc[list(mask), "Reads"]
    return sum(value for value in reads if value is not None)


# ---------- 各表的內容 ----------


@dataclass(frozen=True)
class SampleData:
    """一個樣本在彙整裡用到的資料; table 為 None 代表沒有結果 (沒有完成或結果檔讀不到)"""

    files: SampleFiles
    outcome: SampleOutcome
    table: pd.DataFrame | None

    @property
    def name(self) -> str:
        return self.files.sample.name


def species_by_sample(samples: Sequence[SampleData]) -> tuple[list[str], list[list[int | None]]]:
    """寬表的物種列: (學名, 每個樣本的讀數); 值是該學名在該樣本代表列 (Stat 空白) 的 Reads 加總

    學名查不到 (N/A、空白) 的代表列不在這裡 (見 total_rows)。依全部樣本的總讀數由大到小, 同讀數依學名。
    沒有結果的樣本為 None; 有結果但沒有這個物種為 0。
    """
    per_sample: list[dict[str, int] | None] = []
    for data in samples:
        if data.table is None:
            per_sample.append(None)
            continue
        table = data.table
        counts: dict[str, int] = {}
        for stat, name, reads in zip(
            table["Stat"], table["Scientific_name"], table["Reads"], strict=True
        ):
            if stat == "" and name not in _UNNAMED:
                counts[name] = counts.get(name, 0) + (reads or 0)
        per_sample.append(counts)
    totals: dict[str, int] = {}
    for sample_counts in per_sample:
        for name, reads in (sample_counts or {}).items():
            totals[name] = totals.get(name, 0) + reads
    names = sorted(totals, key=lambda name: (-totals[name], name))
    values = [
        [None if counts is None else counts.get(name, 0) for counts in per_sample] for name in names
    ]
    return names, values


def total_rows(samples: Sequence[SampleData]) -> list[tuple[str, list[int | None]]]:
    """寬表物種列以外、有讀數的列的合計: 每列一個 (標籤, 每個樣本的讀數)

    - N/A: 代表列但學名查不到 (BLAST 沒有物種名)。
    - *FILTERED*: 沒有任何比對達 Identity 門檻的 ZOTU (只有它的第一筆帶讀數; 其他 *FILTERED* 列沒有讀數)。
    - *NO HIT*: BLAST 沒有任何比對的 ZOTU。
    - 其他 Stat 若帶有讀數 (現在的結果表不會有) 也各列一列, 不可讓讀數消失。
    *DUPE* 列沒有讀數: 那條 ZOTU 的讀數已算在代表列, 所以不另列。物種列加上這些列, 每欄加總 = 該樣本總讀數。
    """
    labels = [UNNAMED_LABEL, STAT_FILTERED, STAT_NO_HIT]
    for data in samples:
        if data.table is None:
            continue
        for stat, reads in zip(data.table["Stat"], data.table["Reads"], strict=True):
            if stat not in ("", *labels) and reads is not None:
                labels.append(stat)
    rows: list[tuple[str, list[int | None]]] = []
    for label in labels:
        values: list[int | None] = []
        for data in samples:
            table = data.table
            if table is None:
                values.append(None)
            elif label == UNNAMED_LABEL:
                mask = (table["Stat"] == "") & table["Scientific_name"].isin(_UNNAMED)
                values.append(_reads_total(table, mask))
            else:
                values.append(_reads_total(table, table["Stat"] == label))
        rows.append((label, values))
    return rows


def count_steps(data: SampleData) -> tuple[dict[str, int | str], list[str]]:
    """各步讀數表的一列: 欄位鍵 (STEP_COLUMNS.key) → 數字, 或沒有算到時的 NOT_COUNTED

    數字一律直接數該步驟的輸出檔 (不解析工具印出的文字)。沒有完成的樣本:
    - 失敗 (FAILED): 從失敗的那一步起都是「—」(那一步的輸出可能不完整)。
    - 沒有結果 (EMPTY): 停下的那一步照數 (通常是 0, 是量出來的), 之後的步驟是「—」;
      那一步沒有寫出檔案時也是「—」。
    單一檔案讀不到或格式不對時該格寫「—」(不寫 0), 原因放進回傳的問題清單, 完整錯誤記 log。
    回傳 (各欄的值, 問題清單)。
    """
    files, outcome = data.files, data.outcome
    order = {folder: index for index, folder in enumerate(OUTPUT_FOLDERS)}
    if outcome.status is SampleStatus.OK:
        last = len(OUTPUT_FOLDERS) - 1
    elif outcome.stopped_at in order:
        stop = order[outcome.stopped_at]
        last = stop if outcome.status is SampleStatus.EMPTY else stop - 1
    else:
        last = -1  # 不知道停在哪裡: 全部不算

    sources = {
        "input_pairs": (files.trim_report, _cutadapt_input_pairs),
        "trimmed": (files.trimmed_r1, count_fastq_records),
        "merged": (files.merged, count_fastq_records),
        "quality": (files.quality, count_fastq_records),
        "length": (files.length, count_fasta_records),
        "uniques": (files.uniques, count_fasta_records),
        "zotus": (files.zotus, count_fasta_records),
        "mapped": (files.otu_table, lambda path: int(read_otu_table(path)["Reads"].sum())),
    }
    row: dict[str, int | str] = {}
    problems: list[str] = []
    for column in STEP_COLUMNS:
        if order[column.folder] > last:
            row[column.key] = NOT_COUNTED
        elif column.key in sources:
            path, count = sources[column.key]
            if outcome.status is not SampleStatus.OK and not path.is_file():
                row[column.key] = NOT_COUNTED
                continue
            try:
                row[column.key] = count(path)
            except Exception as e:
                logger.exception(tr("彙整數不到 {path}", path=path))
                problems.append(
                    tr(
                        "{sample}：{path} 數不到（{error}）",
                        sample=data.name,
                        path=path.name,
                        error=describe_error(e),
                    )
                )
                row[column.key] = NOT_COUNTED
        elif data.table is None:
            row[column.key] = NOT_COUNTED
        elif column.key == "result_reads":
            row[column.key] = _reads_total(data.table)
        else:
            row[column.key] = _reads_total(data.table, data.table["Stat"] == STAT_NO_HIT)
    return row, problems


def _cutadapt_input_pairs(path: Path) -> int:
    """cutadapt --json 報告的 read_counts.input (A 步讀進的 read 對數)"""
    return int(json.loads(path.read_text(encoding="utf-8"))["read_counts"]["input"])


def dupe_rows(data: SampleData, families: Mapping[str, str]) -> list[list[object]]:
    """DUPE 同分物種表中這個樣本的列: [樣本, OTU, 代表列學名, 同分的其他學名, 共同分類, Reads, Identity]

    一列 = 一條有 *DUPE* 列的 ZOTU。共同分類: 全部學名 (代表列與 *DUPE*) 的第一個字 (屬名) 相同時寫屬名;
    否則全部都查得到科 (families, 來自對照表) 且相同時寫科名; 其他情況 (含學名 N/A) 空白。
    Reads、Identity 是代表列的值。只列事實, 不改代表列。
    """
    table = data.table
    if table is None:
        return []
    rows: list[list[object]] = []
    dupe_otus = list(dict.fromkeys(table.loc[table["Stat"] == STAT_DUPE, "OTU"]))
    # 先分組一次: 逐條 ZOTU 對整張表做遮罩是 ZOTU 數乘列數 (實測 500 條 ZOTU 一個樣本要 0.19 秒)
    groups = dict(iter(table[table["OTU"].isin(dupe_otus)].groupby("OTU", sort=False)))
    for otu in dupe_otus:
        group = groups[otu]
        representative = group[group["Stat"] == ""]
        others = [str(name) for name in group.loc[group["Stat"] == STAT_DUPE, "Scientific_name"]]
        rep_name = str(representative["Scientific_name"].iloc[0]) if len(representative) else ""
        reads = representative["Reads"].iloc[0] if len(representative) else None
        identity = representative["Identity"].iloc[0] if len(representative) else None
        names = [rep_name, *others] if rep_name else others
        rows.append(
            [
                data.name,
                otu,
                rep_name,
                "; ".join(others),
                _common_taxon(names, families),
                reads,
                identity,
            ]
        )
    return rows


def _common_taxon(names: Sequence[str], families: Mapping[str, str]) -> str:
    if not names or any(name in _UNNAMED for name in names):
        return ""
    # 雜交種 (例: "Cyprinus carpio x Carassius auratus") 兩個親本的屬都算: 不同屬就不是「同屬」
    genera = {part.split()[0] for name in names for part in name.split(" x ") if part.strip()}
    if len(genera) == 1:
        return genera.pop()
    found = {families.get(name) for name in names}
    if len(found) == 1 and None not in found:
        return str(found.pop())
    return ""


def annotation_lookup(reference: Reference | None, names: Iterable[str]) -> dict[str, dict]:
    """學名 → REFERENCE_COLUMNS 的值 (用 Reference.annotate, 與 _zh_added 版本同一套查表); 查不到的欄為 None"""
    unique = list(dict.fromkeys(names))
    if reference is None or not unique:
        return {}
    annotated = reference.annotate(pd.DataFrame({"Scientific_name": unique}))
    lookup: dict[str, dict] = {}
    for record in annotated.to_dict("records"):
        values = {}
        for column in REFERENCE_COLUMNS:
            value = record.get(column)
            values[column] = None if value is None or pd.isna(value) else value
        lookup.setdefault(str(record["Scientific_name"]), values)
    return lookup


def long_table(
    samples: Sequence[SampleData],
    reference: Reference | None,
    sample_info: SampleInfo | None = None,
) -> pd.DataFrame:
    """長表: 各樣本結果表的直接串接加上 Sample 欄 (不改值); 有對照表時加 REFERENCE_COLUMNS

    有樣本資訊表時在最右邊接上它的欄 (同一個樣本每列重複; 表裡沒有的樣本是空白)。沒有使用時欄位不變。
    """
    parts = []
    for data in samples:
        if data.table is None:
            continue
        part = data.table.copy()
        part.insert(0, "Sample", data.name)
        parts.append(part.reindex(columns=list(LONG_COLUMNS)))
    columns = list(LONG_COLUMNS) + (list(REFERENCE_COLUMNS) if reference is not None else [])
    info_columns = list(sample_info.columns) if sample_info is not None else []
    if not parts:
        return pd.DataFrame(columns=pd.Index([*columns, *info_columns]))
    table = pd.concat(parts, ignore_index=True)
    if reference is not None:
        lookup = annotation_lookup(reference, table["Scientific_name"])
        for column in REFERENCE_COLUMNS:
            table[column] = [lookup.get(name, {}).get(column) for name in table["Scientific_name"]]
    table = table.reindex(columns=columns)
    if sample_info is not None:
        rows = [sample_info.row_for(name) for name in table["Sample"]]
        for index, column in enumerate(info_columns):
            # dtype=object: 數字欄有空白時 pandas 會轉成浮點數 (500 變 500.0) 並把空白變 NaN
            table[column] = pd.Series([row[index] for row in rows], index=table.index, dtype=object)
    return table


# ---------- 方法段落 ----------

_METHODS_TEXT = N_(
    "以 Trim2Sort {app} 分析 {samples} 個樣本的成對 read。"
    "以 cutadapt {cutadapt} 移除 Primer（{primer_name}；正向 5'-{forward}-3'，反向 5'-{reverse}-3'），"
    "找不到 Primer 或修剪後長度為 0 的 read 捨棄。"
    "以 VSEARCH {vsearch} 合併成對的 read（重疊至少 {min_overlap} bp，差異至多 {max_diffs} 個且不超過重疊區的 {max_diff_pct}%{stagger}），"
    "從第一個品質值不高於 {quality} 的鹼基起截斷，保留長度至少 {length} bp 的序列，再合併完全相同的序列。"
    "以 UNOISE 演算法（vsearch --cluster_unoise，minsize {minsize}，alpha {alpha}）去除定序錯誤，"
    "再以 UCHIME3 de novo 去除嵌合體，得到 ZOTU。"
    "合併後的 read（未經品質與長度過濾）以 {otutab}% 相似度對回 ZOTU 計算讀數。"
    "各 ZOTU 以 blastn {blastn} 比對 {database} 資料庫，每條保留前 {targets} 筆比對；"
    "Identity 達 {identity}% 的第一筆為該 ZOTU 的物種指派，其他也達門檻的物種另列為 *DUPE*；"
    "沒有比對達門檻的 ZOTU 標為 *FILTERED*，沒有任何比對的標為 *NO HIT*。"
)
_METHODS_STAGGER = N_("，允許交錯的 read 對合併")
_METHODS_REFERENCE = N_("物種的中文名與科取自中文名對照表 {reference}。")
_VERSION_UNKNOWN = N_("（版本未取得）")
_CUSTOM_PRIMER_NAME = N_("自訂（未儲存）")


def _merge_option(option: str) -> str:
    """VSEARCH_MERGE_OPTIONS 中某個選項的值 (段落與實際指令同一個來源)"""
    index = VSEARCH_MERGE_OPTIONS.index(option)
    return VSEARCH_MERGE_OPTIONS[index + 1]


def methods_text(facts: MethodFacts, language: str) -> str:
    """方法段落 (固定樣板加這次的數值); language 為 LANGUAGES 的代碼"""

    def version(name: str) -> str:
        value = facts.tool_versions.get(name)
        return value if value else tr_in(language, _VERSION_UNKNOWN)

    stagger = (
        tr_in(language, _METHODS_STAGGER)
        if "--fastq_allowmergestagger" in VSEARCH_MERGE_OPTIONS
        else ""
    )
    text = tr_in(
        language,
        _METHODS_TEXT,
        app=facts.app_version or tr_in(language, _VERSION_UNKNOWN),
        samples=facts.sample_count,
        cutadapt=version("cutadapt"),
        primer_name=facts.primer_set.name or tr_in(language, _CUSTOM_PRIMER_NAME),
        forward=facts.primer_set.forward,
        reverse=facts.primer_set.reverse,
        vsearch=version("vsearch"),
        min_overlap=_merge_option("--fastq_minovlen"),
        max_diffs=_merge_option("--fastq_maxdiffs"),
        max_diff_pct=_merge_option("--fastq_maxdiffpct"),
        stagger=stagger,
        quality=facts.quality_threshold,
        length=facts.length_threshold,
        minsize=UNOISE_MINSIZE,
        alpha=UNOISE_ALPHA,
        otutab=f"{float(OTUTAB_IDENTITY) * 100:g}",
        blastn=version("blastn"),
        database=facts.database_name,
        targets=BLAST_MAX_TARGET_SEQS,
        identity=IDENTITY_THRESHOLD,
    )
    if facts.reference_name:
        separator = "" if language == "zh" else " "
        text += separator + tr_in(language, _METHODS_REFERENCE, reference=facts.reference_name)
    return text


# ---------- 寫檔 ----------

_SHEET_WIDE = N_("物種×樣本")  # noqa: RUF001 (工作表名稱用乘號)
_SHEET_STEPS = N_("各步讀數")
_SHEET_LONG = N_("長表")
_SHEET_DUPE = N_("DUPE 同分物種")
_SHEET_METHODS = N_("方法")
_SHEET_NOTES = N_("說明")
_SHEET_INFO = N_("樣本資訊")

# DUPE 同分物種表的欄名 (英文的三欄是結果檔的欄名, 不翻譯); 報告的同一張表也用這一份
DUPE_HEADER = (
    N_("樣本"),
    "OTU",
    N_("代表列學名"),
    N_("同分的其他學名"),
    N_("共同分類"),
    "Reads",
    "Identity",
)


def _write_sheet(workbook: Workbook, title: str, header: Sequence[object], rows: Iterable) -> None:
    sheet = workbook.create_sheet(title)
    sheet.append(list(header))
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    for row in rows:
        sheet.append([_cell(value) for value in row])
        for cell in sheet[sheet.max_row]:
            # 以 = 開頭的文字 openpyxl 會存成公式 (樣本資訊表的內容是外部輸入): 一律存成文字
            if cell.data_type == "f":
                cell.data_type = "s"
    sheet.freeze_panes = "A2"


def _cell(value: object) -> object:
    """pandas 的缺值寫成空白格 (不是 "nan")"""
    if value is None:
        return None
    if not isinstance(value, str) and pd.isna(value):  # type: ignore[arg-type]
        return None
    return value


def _notes_rows(
    samples: Sequence[SampleData],
    has_reference: bool,
    problems: Sequence[str],
    sample_info: SampleInfo | None,
):
    """「說明」表: (項目, 內容); 沒有使用樣本資訊表時不列它的說明 (報告共用這份, 要與以前相同)"""
    rows: list[tuple[str, str]] = [
        (
            tr(_SHEET_WIDE),
            tr(
                "一列一個學名、一欄一個樣本；值是該學名在該樣本代表列（Stat 空白）的 Reads 加總。"
                "依全部樣本的總讀數由大到小排列。"
            ),
        ),
        (
            tr(_SHEET_WIDE),
            tr(
                "物種列之後的合計列：N/A 是學名查不到的代表列；*FILTERED* 是沒有比對達 {identity}% 的 ZOTU；"
                "*NO HIT* 是 BLAST 沒有任何比對的 ZOTU。每一欄全部列的加總等於該樣本的總讀數（結果檔 Reads 欄總和）。",
                identity=IDENTITY_THRESHOLD,
            ),
        ),
        (
            tr(_SHEET_WIDE),
            tr(
                "*DUPE* 列沒有讀數：同一條 ZOTU 的讀數已算在代表列，所以沒有 *DUPE* 合計列；"
                "同分的物種見「{sheet}」。",
                sheet=tr(_SHEET_DUPE),
            ),
        ),
        (
            tr(_SHEET_WIDE),
            tr("空白是該樣本沒有結果；0 是有結果但沒有這個物種。"),
        ),
    ]
    if has_reference:
        rows.append(
            (
                tr(_SHEET_WIDE),
                tr(
                    "Family、Family_cn、Scientific_name_cn 取自中文名對照表，與 _zh_added 結果檔相同。"
                ),
            )
        )
    rows.append(
        (
            tr(_SHEET_STEPS),
            tr(
                "一列一個樣本。各欄的單位不同（read 對、序列、獨特序列、ZOTU 條數、讀數），不可直接相減。"
                "「—」是沒有算到（失敗或沒有跑到的步驟），不是 0。"
            ),
        )
    )
    rows.extend((tr(column.title), tr(column.definition)) for column in STEP_COLUMNS)
    rows.append(
        (
            tr(_SHEET_LONG),
            tr(
                "各樣本結果檔的直接串接加上 Sample 欄，值不改；與 {csv} 內容相同。",
                csv=SUMMARY_CSV,
            ),
        )
    )
    rows.append(
        (
            tr(_SHEET_DUPE),
            tr(
                "一列一條有 *DUPE* 的 ZOTU。共同分類：全部學名同屬時寫屬名；不同屬但對照表的科相同時寫科名；"
                "否則空白。Reads 與 Identity 是代表列的值；代表列不變。"
            ),
        )
    )
    if sample_info is not None:
        rows.extend(_sample_info_notes(sample_info))
    for data in samples:
        if data.table is None:
            detail = data.outcome.detail or tr(data.outcome.status.value)
            rows.append(
                (
                    tr("沒有結果的樣本"),
                    tr(
                        "{sample}（{status}）：{detail}",
                        sample=data.name,
                        status=tr(data.outcome.status.value),
                        detail=detail,
                    ),
                )
            )
    rows.extend((tr("無法計數"), problem) for problem in problems)
    return rows


def _sample_info_notes(info: SampleInfo) -> list[tuple[str, str]]:
    """「說明」表的樣本資訊段: 用了哪個檔、對上幾個、沒對上的兩種清單"""
    item = tr(_SHEET_INFO)
    rows = [
        (
            item,
            tr(
                "使用樣本資訊表 {path}：{matched} 個樣本對上，共 {total} 個樣本。"
                "一列一個樣本（含沒有結果的），欄位原樣帶入，程式不依它做任何事；"
                "表裡沒有的樣本各欄空白。長表與 {csv} 在最右邊接上同樣的欄（{columns}），同一個樣本每列重複。",
                path=info.path,
                matched=len(info.matched),
                total=len(info.sample_names),
                csv=SUMMARY_CSV,
                columns=join_items(info.columns),
            ),
        )
    ]
    rows.extend((item, warning) for warning in info.warnings)
    return rows


@dataclass(frozen=True, eq=False)
class Summary:
    """算好的彙整內容: summary.xlsx 與報告 (src/report.py) 都從這一份取值, 不各算一套

    samples 的順序 = 流程的樣本順序 (寬表的欄序)。
    species / species_reads: 寬表的物種列 (species_by_sample); totals: 合計列 (total_rows)。
    steps: 每個樣本一個 dict, STEP_COLUMNS.key → 數字或 NOT_COUNTED (count_steps)。
    lookup: 學名 → REFERENCE_COLUMNS 的值 (沒有對照表時是空的)。
    dupes: DUPE 同分物種表的列 (dupe_rows)。problems: 數不到或讀不到的檔案 (也寫在「說明」表)。
    """

    samples: tuple[SampleData, ...]
    species: tuple[str, ...]
    species_reads: tuple[tuple[int | None, ...], ...]
    totals: tuple[tuple[str, tuple[int | None, ...]], ...]
    steps: tuple[Mapping[str, int | str], ...]
    long: pd.DataFrame
    lookup: Mapping[str, Mapping[str, object]]
    dupes: tuple[tuple[object, ...], ...]
    facts: MethodFacts
    has_reference: bool
    problems: tuple[str, ...]
    sample_info: SampleInfo | None = None  # 沒有使用樣本資訊表時是 None

    @property
    def sample_names(self) -> list[str]:
        return [data.name for data in self.samples]

    def notes(self) -> list[tuple[str, str]]:
        """「說明」表的列: (項目, 內容); 報告的「這份報告怎麼讀」也用這一份"""
        return _notes_rows(self.samples, self.has_reference, self.problems, self.sample_info)


def build_summary(
    planned: Sequence[SampleFiles],
    outcomes: Sequence[SampleOutcome],
    reference: Reference | None,
    facts: MethodFacts,
    sample_info: SampleInfo | None = None,
) -> Summary:
    """讀各樣本已寫好的檔案, 算出彙整的全部內容 (不寫檔)

    planned 與 outcomes 的順序 = 流程的樣本順序。單一檔案讀不到或數不了時該格寫「—」,
    原因放進 Summary.problems。
    """
    by_name = {outcome.sample: outcome for outcome in outcomes}
    problems: list[str] = []
    samples: list[SampleData] = []
    for files in planned:
        outcome = by_name[files.sample.name]
        table = None
        if outcome.status is SampleStatus.OK:
            try:
                table = read_result_table(files.xlsx)
            except Exception as e:
                logger.exception(tr("彙整讀不到結果檔：{path}", path=files.xlsx))
                problems.append(
                    tr(
                        "{sample}：結果檔讀不到（{error}）",
                        sample=files.sample.name,
                        error=describe_error(e),
                    )
                )
        samples.append(SampleData(files, outcome, table))

    steps: list[Mapping[str, int | str]] = []
    for data in samples:
        counts, count_problems = count_steps(data)
        problems.extend(count_problems)
        steps.append(counts)

    names, values = species_by_sample(samples)
    long = long_table(samples, reference, sample_info)
    # 長表含所有學名 (寬表的物種與 DUPE 的同分學名都在裡面), 查一次表供兩處用
    lookup = annotation_lookup(reference, long["Scientific_name"])
    families = {
        name: str(values_["Family"])
        for name, values_ in lookup.items()
        if values_.get("Family") is not None
    }
    return Summary(
        samples=tuple(samples),
        species=tuple(names),
        species_reads=tuple(tuple(row) for row in values),
        totals=tuple((label, tuple(row)) for label, row in total_rows(samples)),
        steps=tuple(steps),
        long=long,
        lookup=lookup,
        dupes=tuple(tuple(row) for data in samples for row in dupe_rows(data, families)),
        facts=facts,
        has_reference=reference is not None,
        problems=tuple(problems),
        sample_info=sample_info,
    )


def write_summary_files(data: Summary, outputs_dir: Path) -> SummaryFiles:
    """把算好的彙整寫成 summary.xlsx 與 summary_long.csv (輸出資料夾根目錄); 寫檔失敗丟例外"""
    samples = data.samples
    step_rows: list[list[object]] = []
    for sample, counts in zip(samples, data.steps, strict=True):
        detail = "" if sample.outcome.status is SampleStatus.OK else sample.outcome.detail
        step_rows.append(
            [
                sample.name,
                tr(sample.outcome.status.value),
                detail,
                *(counts[column.key] for column in STEP_COLUMNS),
            ]
        )

    reference_header = list(REFERENCE_COLUMNS) if data.has_reference else []
    wide_rows: list[list[object]] = []
    for name, row in zip(data.species, data.species_reads, strict=True):
        annotation = data.lookup.get(name, {})
        wide_rows.append([*(annotation.get(c) for c in reference_header), name, *row])
    for label, row in data.totals:
        wide_rows.append([*([None] * len(reference_header)), label, *row])

    long = data.long
    workbook = Workbook()
    workbook.remove(workbook.active)  # type: ignore[arg-type]
    _write_sheet(
        workbook,
        tr(_SHEET_WIDE),
        [*reference_header, "Scientific_name", *data.sample_names],
        wide_rows,
    )
    _write_sheet(
        workbook,
        tr(_SHEET_STEPS),
        [tr("樣本"), tr("狀態"), tr("原因"), *(tr(column.title) for column in STEP_COLUMNS)],
        step_rows,
    )
    info = data.sample_info
    if info is not None:
        _write_sheet(
            workbook,
            tr(_SHEET_INFO),
            [SAMPLE_COLUMN, *info.columns],
            ([name, *info.row_for(name)] for name in data.sample_names),
        )
    _write_sheet(workbook, tr(_SHEET_LONG), list(long.columns), long.itertuples(index=False))
    _write_sheet(
        workbook,
        tr(_SHEET_DUPE),
        [
            tr(title) if title not in ("OTU", "Reads", "Identity") else title
            for title in DUPE_HEADER
        ],
        data.dupes,
    )
    _write_sheet(
        workbook,
        tr(_SHEET_METHODS),
        [tr("語言"), tr(_SHEET_METHODS)],
        ((LANGUAGES[code], methods_text(data.facts, code)) for code in LANGUAGES),
    )
    methods_sheet = workbook[tr(_SHEET_METHODS)]
    methods_sheet.column_dimensions["B"].width = 120
    for row in methods_sheet.iter_rows(min_row=2):
        row[1].alignment = Alignment(wrap_text=True, vertical="top")
    notes = data.notes()
    if info is None:
        notes.append((tr(_SHEET_INFO), tr("沒有使用樣本資訊表。")))  # 只在 xlsx; 報告的說明不加
    _write_sheet(workbook, tr(_SHEET_NOTES), [tr("項目"), tr("內容")], notes)
    workbook[tr(_SHEET_NOTES)].column_dimensions["B"].width = 120

    xlsx = outputs_dir / SUMMARY_XLSX
    csv = outputs_dir / SUMMARY_CSV
    # 兩個檔一起成功才出現: 不留寫到一半的 xlsx, 也不留「有 xlsx 沒有 csv」的狀態
    with atomic_target(xlsx) as temp_xlsx, atomic_target(csv) as temp_csv:
        workbook.save(temp_xlsx)
        long.to_csv(temp_csv, index=False, encoding="utf-8-sig")
    logger.info(tr("已輸出彙整表：{path}", path=xlsx))
    return SummaryFiles(xlsx=xlsx, csv=csv, data=data, problems=data.problems)


def write_summary(
    outputs_dir: Path,
    planned: Sequence[SampleFiles],
    outcomes: Sequence[SampleOutcome],
    reference: Reference | None,
    facts: MethodFacts,
    sample_info: SampleInfo | None = None,
) -> SummaryFiles:
    """寫出 summary.xlsx 與 summary_long.csv (輸出資料夾根目錄)

    Write the cross-sample summary workbook and the long-format CSV.

    先 build_summary() 算, 再 write_summary_files() 寫; 寫檔本身失敗則丟例外 (由 NGSRun.run 轉成警告)。
    """
    return write_summary_files(
        build_summary(planned, outcomes, reference, facts, sample_info), outputs_dir
    )


def write_ngs_summary(run: "NGSRun", report: AnalysisReport) -> SummaryFiles:
    """NGSRun.run 的掛接點: 由這次分析的樣本、結果與設定組出參數, 呼叫 write_summary()"""
    processor = run.processor
    config = processor.config
    reference = processor.reference
    facts = MethodFacts(
        sample_count=len(run.samples),
        primer_set=config.primer_set,
        quality_threshold=config.quality_threshold,
        length_threshold=config.length_threshold,
        database_name=get_database_name(processor.database_selector),
        tool_versions={status.name: status.version for status in run.tool_statuses},
        app_version=get_version_number(),
        reference_name=reference.path.name if reference is not None else None,
    )
    planned = [SampleFiles.plan(sample, processor.folders) for sample in run.samples]
    return write_summary(
        run.outputs_dir, planned, report.outcomes, reference, facts, run.sample_info
    )
