"""Primer 組合: 內建清單、使用者自訂組合的讀寫、修剪時的方向轉換

Primer sets: the built-in list, the user's saved sets and the orientation used for trimming.

NGS、Sanger 與設定對話框共用這一份 (不屬於其中任何一個, 而且有自己的檔案)。

方向慣例 (全 repo 唯一): PrimerSet 的正向與反向都是「訂購或文獻上的 5'→3' 序列」。
修剪需要的反向互補只在 ngs_adapters() 與 sanger_adapter_args() 產生, 其他地方不自己轉。
5.0 以前 NGS 的反向 Primer 存的是反向互補 (它在 R1 上的樣子), 使用者手填時也要填反向互補;
改成兩條都填 5'→3' 之後, MiFish-U 送給 cutadapt 的參數逐字不變 (tests/test_pipeline.py 寫死比對)。

自訂組合存在 ref/custom_primers.json (不進 git, 程式更新不會蓋掉, 可複製到另一台電腦)。
檔案壞掉時不可無聲忽略、也不可蓋掉使用者的檔: 能用的照常載入, 有問題的逐筆說明;
在使用者下一次存檔前不改寫, 改寫前先把原檔備份成 .bak。
"""

from collections.abc import Sequence
from dataclasses import dataclass
import json
import os
from pathlib import Path
import shutil
import unicodedata

from src.utils.i18n import N_, join_items, tr
from src.utils.logger_utils import get_logger
from src.utils.path_utils import get_custom_primers_path
from src.utils.sequence_utils import IUPAC_BASES, reverse_complement

logger = get_logger(__name__)

# 測試與截圖工具會替換這個路徑 (不可動到真的 ref/); 函式內每次都重新讀取
CUSTOM_FILE = get_custom_primers_path()
FILE_VERSION = 1  # custom_primers.json 的格式版本; 不認得的版本整份不載入 (也不改寫)
NAME_MAX = 40  # 組合名稱上限 (去頭尾空白後的字數)

FORWARD_LABEL = N_("正向 Primer")
REVERSE_LABEL = N_("反向 Primer")


def normalize_sequence(label: str, text: str) -> str:
    """去掉所有空白、轉大寫並檢查是 IUPAC 代碼; label 是 N_() 標記的欄位名稱 (訊息用)

    Raises:
        ValueError: 空白或含非 IUPAC 字元, 訊息可直接顯示給使用者 / Empty or invalid.
    """
    seq = "".join(text.split()).upper()
    if not seq:
        raise ValueError(tr("{label} 不可空白", label=tr(label)))
    invalid = sorted(set(seq) - IUPAC_BASES)
    if invalid:
        raise ValueError(
            tr("{label} 含有非 IUPAC 鹼基代碼：{chars}", label=tr(label), chars=" ".join(invalid))
        )
    return seq


@dataclass(frozen=True)
class PrimerSet:
    """一組 Primer: 正向與反向都是 5'→3' (訂購方向)、大寫、IUPAC 代碼

    name 空字串表示「未儲存的自訂組合」(只用在這一次執行)。
    建立時檢查序列, 所以程式裡不存在序列無效的 PrimerSet。
    """

    name: str
    forward: str
    reverse: str
    builtin: bool = False

    def __post_init__(self) -> None:
        for label, seq in ((FORWARD_LABEL, self.forward), (REVERSE_LABEL, self.reverse)):
            if (
                normalize_sequence(label, seq) != seq
            ):  # 程式錯誤: 呼叫端要先用 normalize_sequence 整理
                raise ValueError(f"primer sequence is not normalized: {seq!r}")

    @property
    def saved(self) -> bool:
        return bool(self.name)


# 內建組合 (全 repo 唯一的定義點; Sanger 的資料庫對照與 NGS 的預設都從這裡取)
MIFISH_U = PrimerSet(
    "MiFish-U", "GTCGGTAAAACTCGTGCCAGC", "CATAGTGGGGTATCTAATCCCAGTTTG", builtin=True
)  # Miya 等 2015 (doi:10.1098/rsos.150088)
COI_F1R1 = PrimerSet(
    "COI F1/R1", "TCAACCAACCACAAAGACATTGGCAC", "TAGACTTCTGGGTGGCCAAAGAATCA", builtin=True
)  # FishF1 / FishR1 (Ward 等 2005)
BUILTIN_SETS: tuple[PrimerSet, ...] = (MIFISH_U, COI_F1R1)
DEFAULT_SET = MIFISH_U


def name_key(name: str) -> str:
    """比對名稱用的鍵: 去頭尾空白、不分大小寫"""
    return name.strip().casefold()


def check_name(name: str) -> str:
    """檢查組合名稱的格式 (不含重名), 回傳去頭尾空白後的名稱

    Raises:
        ValueError: 空白、太長或含換行等控制字元 / Invalid name.
    """
    stripped = name.strip()
    if not stripped:
        raise ValueError(tr("名稱不可空白"))
    if any(unicodedata.category(char) == "Cc" for char in stripped):
        raise ValueError(tr("名稱不可含換行等控制字元"))
    if len(stripped) > NAME_MAX:
        raise ValueError(tr("名稱最多 {limit} 個字", limit=NAME_MAX))
    return stripped


def find_builtin(name: str) -> PrimerSet | None:
    key = name_key(name)
    return next((s for s in BUILTIN_SETS if name_key(s.name) == key), None)


def display_name(primer_set: PrimerSet) -> str:
    """介面與 versions.txt 上的名稱 (未儲存的自訂組合沒有名稱)"""
    return primer_set.name or tr("自訂（未儲存）")


# --- 修剪時的方向 (唯一決定點) ---


def ngs_adapters(primer_set: PrimerSet) -> tuple[str, str]:
    """NGS 成對 read 的 cutadapt 連接序列: (R1 用的 -a, R2 用的 -A)

    R1 是 [正向][目標][反向的反向互補]; R2 是 [反向][目標的反向互補][正向的反向互補]。
    """
    forward, reverse = primer_set.forward, primer_set.reverse
    return (
        f"{forward}...{reverse_complement(reverse)}",
        f"{reverse}...{reverse_complement(forward)}",
    )


def sanger_adapter_args(primer_set: PrimerSet) -> list[str]:
    """Sanger 的 cutadapt 參數: 每條 Primer 各一組 `-g Primer -a 反向互補`

    Sanger read 可能從任一端定序, 所以兩條都兩個方向列入 (說明見 sanger.trim_with_cutadapt)。
    兩條相同時只列一次 (cutadapt 會拒絕重複的 adapter)。
    """
    args: list[str] = []
    for primer in dict.fromkeys((primer_set.forward, primer_set.reverse)):
        args += ["-g", primer, "-a", reverse_complement(primer)]
    return args


# --- 自訂組合的檔案 ---


@dataclass(frozen=True)
class CustomPrimers:
    """讀檔結果: 能用的組合、逐筆的問題說明, 以及檔案是否需要先備份才能改寫"""

    sets: tuple[PrimerSet, ...]
    problems: tuple[str, ...] = ()

    @property
    def needs_backup(self) -> bool:
        """檔案有任何問題: 改寫前要先備份 (否則使用者的原始內容會被蓋掉)"""
        return bool(self.problems)


def _entry_label(index: int, raw: object) -> str:
    """問題說明裡指出是哪一筆: 有名稱用名稱, 否則用第幾筆"""
    if isinstance(raw, dict) and isinstance(raw.get("name"), str) and raw["name"].strip():
        return tr("「{name}」", name=raw["name"].strip())
    return tr("第 {n} 筆", n=index + 1)


def load_custom_primers(path: Path | None = None) -> CustomPrimers:
    """讀自訂組合; 檔案不存在 = 沒有自訂組合。有問題的逐筆寫進 problems 與 log, 不丟例外"""
    path = path or CUSTOM_FILE
    try:
        text = path.read_text(encoding="utf-8")
    except FileNotFoundError:
        return CustomPrimers(())
    except (OSError, UnicodeDecodeError) as e:
        return _whole_file_problem(path, tr("讀不到檔案：{error}", error=e))
    try:
        data = json.loads(text)
    except ValueError as e:
        return _whole_file_problem(path, tr("不是有效的 JSON：{error}", error=e))
    if not isinstance(data, dict):
        return _whole_file_problem(path, tr("內容不是 JSON 物件"))
    version = data.get("version")
    if "version" not in data:
        return _whole_file_problem(path, tr("缺少格式版本（version）"))
    if version != FILE_VERSION:
        return _whole_file_problem(
            path,
            tr(
                "格式版本是 {version!r}，這個程式只認得 {expected}",
                version=version,
                expected=FILE_VERSION,
            ),
        )
    entries = data.get("primer_sets")
    if not isinstance(entries, list):
        return _whole_file_problem(path, tr("缺少 primer_sets 清單"))

    sets: list[PrimerSet] = []
    problems: list[str] = []
    taken = {name_key(s.name) for s in BUILTIN_SETS}
    for index, raw in enumerate(entries):
        label = _entry_label(index, raw)
        try:
            primer_set = _parse_entry(raw, taken)
        except ValueError as e:
            problems.append(tr("{entry}：{reason}", entry=label, reason=e))
            continue
        taken.add(name_key(primer_set.name))
        sets.append(primer_set)
    for problem in problems:
        logger.warning(
            tr("自訂 Primer 檔 {path} 有一筆沒有載入：{problem}", path=path, problem=problem)
        )
    return CustomPrimers(tuple(sets), tuple(problems))


def _whole_file_problem(path: Path, reason: str) -> CustomPrimers:
    logger.warning(
        tr("自訂 Primer 檔 {path} 無法使用，沒有載入任何組合：{reason}", path=path, reason=reason)
    )
    return CustomPrimers((), (tr("整個檔案無法使用：{reason}", reason=reason),))


def _parse_entry(raw: object, taken: set[str]) -> PrimerSet:
    if not isinstance(raw, dict):
        raise ValueError(tr("不是 JSON 物件"))
    missing = [key for key in ("name", "forward", "reverse") if not isinstance(raw.get(key), str)]
    if missing:
        raise ValueError(tr("缺少欄位或不是文字：{fields}", fields=join_items(missing)))
    name = check_name(raw["name"])
    if find_builtin(name) is not None:
        raise ValueError(tr("與內建組合同名"))
    if name_key(name) in taken:
        raise ValueError(tr("名稱與前面的組合重複"))
    forward = normalize_sequence(FORWARD_LABEL, raw["forward"])
    reverse = normalize_sequence(REVERSE_LABEL, raw["reverse"])
    return PrimerSet(name, forward, reverse)


def backup_path(path: Path | None = None) -> Path:
    """檔案有問題時, 改寫前的備份位置 (原檔名加 .bak)"""
    path = path or CUSTOM_FILE
    return path.with_name(path.name + ".bak")


def save_custom_primers(
    sets: Sequence[PrimerSet], backup_first: bool, path: Path | None = None
) -> Path | None:
    """寫回自訂組合 (先寫暫存檔再換名); backup_first 時先把原檔複製成 .bak, 回傳備份路徑

    Raises:
        OSError: 寫不進去 (呼叫端要顯示給使用者) / Cannot write.
    """
    path = path or CUSTOM_FILE
    backup: Path | None = None
    if backup_first and path.exists():
        backup = backup_path(path)
        shutil.copy2(path, backup)
        logger.info(tr("自訂 Primer 檔有問題，改寫前已備份：{path}", path=backup))
    data = {
        "version": FILE_VERSION,
        "primer_sets": [
            {"name": s.name, "forward": s.forward, "reverse": s.reverse}
            for s in sets
            if not s.builtin
        ],
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_name(path.name + ".tmp")
    temp.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    os.replace(temp, path)
    logger.info(
        tr(
            "已儲存自訂 Primer 組合（{count} 組）：{path}",
            count=len(data["primer_sets"]),
            path=path,
        )
    )
    return backup
