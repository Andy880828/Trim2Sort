"""中文名對照表 (ref) 更新腳本

Rebuild the Chinese-name reference table (ref) from TaiCOL and NCBI Taxonomy.

為什麼需要更新: 學名、歸屬的科與中文名會隨分類修訂而過時, 而 BLAST 資料庫回傳的是 NCBI 的名稱。
這支腳本由維護者或使用者定期執行 (建議一年一次), 以目前的對照表為基礎產生新版, 另存成新檔。

資料來源 (只連這三個網域, 其他網站一律不連):
    - TaiCOL 臺灣物種名錄 DwC-A (ipt.taibif.tw, CC BY 4.0): 魚類學名、有效名 / 異名、有效名的中文名、科
    - TaiCOL API (api.taicol.tw): 科的中文名 (DwC-A 沒有); 每次請求間隔 >= 1 秒, 單次執行上限 600
    - NCBI Taxonomy taxdump (ftp.ncbi.nlm.nih.gov): 屬 -> 科 (BLAST 回傳的是 NCBI 的名稱); 單一連線、可續傳

合併規則 (build_reference 與其下的純函式, tests/test_update_ref.py 逐條測試):
    - 舊表每一列都保留; 新的學名 (有效名與異名各一列) 只新增不覆蓋
    - 中文名只有「舊值空白」或「舊值含私用區壞字」時才採用 TaiCOL; 兩者不同一律保留舊值並列入 review.csv
    - Habitat / Distribution 沿用舊值, 新增列留空

用法 / Usage:
    uv run python scripts/update_ref.py                  # 以 docs/ 裡最新的對照表為基礎, 另存 docs/ref_<今天>.xlsx
    uv run python scripts/update_ref.py --old 舊表.xlsx --output 新表.xlsx
    uv run python scripts/update_ref.py --offline        # 只用 --work-dir 內的快取, 不連網

下載的資料會留在 --work-dir 當快取; 連網執行時超過 CACHE_MAX_AGE_DAYS 天的快取會重新取得。

遇到 HTTP 429 / 403 會立刻停止, 不重試也不繞過; 已下載與已查詢的結果都留在 --work-dir, 重跑會接著做。
"""

import argparse
from collections import Counter, defaultdict
from collections.abc import Callable, Iterable, Mapping
import csv
from dataclasses import dataclass, field
from datetime import UTC, datetime
from email.utils import parsedate_to_datetime
import http.client
import io
import json
import os
from pathlib import Path
import re
import sys
import tarfile
import time
from typing import Any
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
import zipfile

# 將專案根目錄添加到 sys.path, 以便導入 src 模組
_project_root = Path(__file__).resolve().parent.parent
if str(_project_root) not in sys.path:
    sys.path.insert(0, str(_project_root))

import pandas as pd  # noqa: E402

from src.utils.i18n import N_, tr  # noqa: E402
from src.utils.logger_utils import get_logger, init_logger  # noqa: E402
from src.utils.path_utils import find_latest_ref_file  # noqa: E402
from src.utils.ui_state import apply_saved_language  # noqa: E402

logger = get_logger("update_ref")

GENERATOR = "scripts/update_ref.py"

# --- 對照表格式 (程式讀第一個工作表並以 Scientific_name 合併, 欄位不可增減或改名) ---
REF_COLUMNS = (
    "Family",
    "Family_cn",
    "Scientific_name",
    "Scientific_name_cn",
    "Valid_name",
    "Habitat",
    "Distribution",
)
GENUS_COLUMNS = ("Genus", "Family", "Family_cn")
SHEET_REF, SHEET_GENUS, SHEET_ABOUT = "ref", "genus", "about"

# --- 資料來源 ---
# TaiCOL DwC-A 的 class 欄: 本版名錄的魚類是這四個 class (硬骨魚 Actinopteri、軟骨魚 Elasmobranchii 與
# Holocephali、無頜類 Myxini; 已對照名錄實際內容, 同為脊索動物的 Aves / Mammalia / Reptilia /
# Amphibia / Thaliacea / Leptocardii / Ascidiacea 都不是魚)。後面幾個是日後名錄若收錄時的魚類 class,
# 目前名錄沒有這些列, 不影響結果。
FISH_CLASSES = frozenset(
    {
        "Actinopteri",
        "Elasmobranchii",
        "Holocephali",
        "Myxini",
        "Cladistia",
        "Petromyzonti",
        "Hyperoartia",
        "Coelacanthi",
        "Dipneusti",
    }
)
FISH_PHYLUM = "Chordata"
TAICOL_ACCEPTED = "accepted"  # DwC-A taxonomicStatus: 有效名
# 只把「同模異名」當成可以自動採用的異名: 它與有效名指的一定是同一個物種, 只是換了屬或拼法
# (例: Apogon cyanosoma → Ostorhinchus cyanosoma)。
# TaiCOL 的另一種狀態 invalid 混有「誤用名」: 臺灣過去把某魚誤鑑定成 X, 實際是 Y, 名錄就記成 X → Y,
# 但 X 在全球可能是另一種有效的魚 (例: Thalassoma purpureum 被記成 Chlorurus sordidus 的 invalid 名,
# 而它本身是一種隆頭魚)。BLAST 資料庫是全球的, 把這類名稱當異名會讓 X 被套上 Y 的中文名與科,
# 所以 invalid 一律不採用, 只列進 skipped.csv。
TAICOL_TRUSTED_SYNONYM = "homotypic synonym"
TAICOL_DWCA_URL = "https://ipt.taibif.tw/archive.do?r=taibnet_com_all"
TAICOL_API_FAMILY_URL = "https://api.taicol.tw/v2/taxon?scientific_name={name}"
NCBI_TAXDUMP_URL = "https://ftp.ncbi.nlm.nih.gov/pub/taxonomy/taxdump.tar.gz"
# NCBI 魚類各綱的名稱 (依 names.dmp 的 scientific name 比對): 輻鰭魚綱、軟骨魚綱、盲鰻綱、七鰓鰻綱、
# 腔棘魚、肺魚。名稱以實際下載的 taxdump 驗證過 (見 find_fish_roots); 找不到的會記警告。
NCBI_FISH_ROOT_NAMES = frozenset(
    {
        "Actinopterygii",
        "Chondrichthyes",
        "Myxini",
        "Hyperoartia",
        "Coelacanthimorpha",
        "Dipnomorpha",
    }
)
NCBI_RANK_GENUS, NCBI_RANK_FAMILY = "genus", "family"
SCIENTIFIC_NAME_CLASS = "scientific name"

# --- 對外請求的限制 ---
USER_AGENT = "Mozilla/5.0 (compatible; ref-table-updater/1.0)"  # 不帶專案名稱、使用者或本機路徑
API_HOST = "api.taicol.tw"
API_MIN_INTERVAL = 1.2  # 秒; 規定至少 1 秒
MAX_API_REQUESTS = 600  # 單次執行對 api.taicol.tw 的請求上限 (魚類約 300 科, 超過代表有東西不對)
# 快取超過這麼多天, 連網執行時就重新取得。這支腳本存在的目的是「更新會過期的資料」,
# 快取若永遠有效, 在同一台電腦重跑只會得到與上次相同的結果, 使用者卻以為更新了。
# --offline 不受此限 (明講只用快取)。
CACHE_MAX_AGE_DAYS = 30
HTTP_TIMEOUT = 60
CHUNK_SIZE = 1 << 20
RETRIES = 3
BLOCKED_CODES = frozenset({403, 429})

# 私用區 (U+E000-U+F8FF): 舊表的壞字 (爬蟲時的造字) 落在這裡
PRIVATE_USE = re.compile(r"[\ue000-\uf8ff]")
FAMILY_NAME = re.compile(r"[A-Z][A-Za-z]+")  # 組進 URL 與快取檔名前的檢查


def _chars(hex_codes: str) -> str:
    """把空白分隔的十六進位碼位轉成字串 (避免在原始碼裡寫中文字面值而被 i18n 稽核當成訊息)"""
    return "".join(chr(int(code, 16)) for code in hex_codes.split())


# 僅供標示 review.csv 差異類型的異體字 / 簡繁對照 (每組第一字與其餘各字視為同一字)。
# 只用來分類, 不會據此自動決定中文名。
# 依序: 臺/台、簑/蓑、鲃/䰾、裡/裏, 其後是魚部的簡體/繁體 (鱼魚、鲈鱸、鲷鯛、鳗鰻、鲨鯊、鲀魨、鳝鱔、
# 鲻鯔、鲱鯡、鲤鯉、鳅鰍、鲫鯽、鲭鯖、鳐鰩、鳕鱈、鲳鯧、鲢鰱、鳞鱗、鲶鯰、鳄鱷、鳍鰭、鲑鮭、鲆鮃、鲽鰈、鳃鰓)
_VARIANT_GROUPS = (
    "81FA 53F0",
    "7C11 84D1",
    "9C83 4C3E",
    "88E1 88CF",
    "9C7C 9B5A",
    "9C88 9C78",
    "9CB7 9BDB",
    "9CD7 9C3B",
    "9CA8 9BCA",
    "9C80 9B68",
    "9CDD 9C54",
    "9CBB 9BD4",
    "9CB1 9BE1",
    "9CA4 9BC9",
    "9CC5 9C0D",
    "9CAB 9BFD",
    "9CAD 9BD6",
    "9CD0 9C29",
    "9CD5 9C48",
    "9CB3 9BE7",
    "9CA2 9C31",
    "9CDE 9C57",
    "9CB6 9BF0",
    "9CC4 9C77",
    "9CCD 9C2D",
    "9C91 9BAD",
    "9C86 9B83",
    "9CBD 9C08",
    "9CC3 9C13",
)
VARIANT_FOLD = {
    other: chars[0] for chars in (_chars(group) for group in _VARIANT_GROUPS) for other in chars[1:]
}

# --- 報告用的文字 (N_ 標記, 寫檔時才 tr; 這些也是 changes / review 裡「原因」「差異類型」的唯一決定點) ---
COL_WHOLE_ROW = N_("(整列)")
REASON_NAME_NORMALIZED = N_("學名正規化 (去頭尾空白、特殊空白換成一般空白、多重空白壓成一個)")
REASON_DUP_DROPPED = N_("正規化後與另一列的學名重複, 保留資訊較完整的一列, 這一列捨棄")
REASON_DUP_KEPT = N_("正規化後與另一列的學名重複, 這一列資訊較完整而保留")
REASON_STRIP = N_("去除前後空白")
REASON_CN_EMPTY = N_("舊表中文名空白, 採用 TaiCOL")
REASON_CN_PUA = N_("舊表中文名含私用區壞字, 採用 TaiCOL")
REASON_VALID_FILL = N_("TaiCOL 判定此學名是異名, 填入現行有效名")
REASON_VALID_UPDATE = N_("舊表有效名與 TaiCOL 不同, 採用 TaiCOL")
REASON_VALID_SELF = N_("有效名與學名相同, 依舊表慣例留空")
REASON_FAMILY_UPDATE = N_("科與 TaiCOL 不同, 採用 TaiCOL")
REASON_FAMILY_CN_UPDATE = N_("科中文名與 TaiCOL 不同, 採用 TaiCOL")
REASON_FAMILY_CN_CLEARED = N_(
    "科已改為 TaiCOL 的科, 但 TaiCOL 沒有該科的中文名; 舊中文名屬於舊的科, 故清空"
)
REASON_ADDED_ACCEPTED = N_("新增: TaiCOL 的有效名, 舊表沒有")
REASON_ADDED_SYNONYM = N_("新增: TaiCOL 的異名, 舊表沒有 (中文名取自其有效名)")
SKIP_HOMONYM = N_("同名異物: 此名稱同時是另一個有效名, 不新增異名列")
SKIP_AMBIGUOUS = N_("此異名在 TaiCOL 對到多個不同的有效名, 無法判定, 不新增也不更新")
SKIP_DUP_ACCEPTED = N_("TaiCOL 有多個內容不同的同名有效名, 無法判定, 不新增也不更新")
SKIP_UNRESOLVED = N_("異名找不到對應的有效名列, 不新增")
SKIP_UNTRUSTED = N_("TaiCOL 標為 invalid (可能是誤用名而不是真正的異名), 不採用")
SKIP_GENUS_CONFLICT = N_("同一個屬名在 NCBI 對到多個科, 不收錄進 genus 表")
SKIP_GENUS_NO_FAMILY = N_("NCBI 的這個屬沒有 family 階層的祖先, 不收錄進 genus 表")
DIFF_VARIANT = N_("僅異體字或簡繁差異")
DIFF_ONE_CHAR = N_("僅差一字")
DIFF_PARTIAL = N_("部分字相同")
DIFF_DIFFERENT = N_("完全不同")
DIFF_VALID_NAME = N_("有效名不一致 (TaiCOL 視為有效名, 保留舊表的有效名)")
KIND_TAICOL = N_("TaiCOL 名錄")
KIND_NCBI = N_("NCBI 分類")

# summary.txt 的各行: (統計鍵, 說明); 順序即輸出順序
SUMMARY_LINES = (
    ("old_rows", N_("舊表列數: {count}")),
    ("kept_rows", N_("輸出的舊表列 (全部保留, 正規化後重複者除外): {count}")),
    ("dup_dropped", N_("學名正規化後重複而捨棄的列: {count}")),
    ("name_normalized", N_("學名經過正規化的列: {count}")),
    ("cn_same", N_("中文名與 TaiCOL 相同 (不動): {count}")),
    ("cn_adopted_empty", N_("採用 TaiCOL 中文名 (舊表空白): {count}")),
    ("cn_adopted_pua", N_("採用 TaiCOL 中文名 (舊表含私用區壞字): {count}")),
    ("cn_review", N_("中文名不一致, 保留舊值並列入待確認 (review.csv): {count}")),
    ("cn_taicol_missing", N_("TaiCOL 查得到但沒有中文名 (中文名不動): {count}")),
    ("valid_filled", N_("填入有效名 (舊表空白): {count}")),
    ("valid_updated", N_("更新有效名 (舊表與 TaiCOL 不同): {count}")),
    ("valid_conflict", N_("舊表有效名與 TaiCOL 判定不同, 保留舊值並列入待確認: {count}")),
    ("valid_blanked", N_("有效名與學名相同而清空: {count}")),
    ("family_updated", N_("更新科 (Family): {count}")),
    ("family_cn_updated", N_("更新科中文名 (Family_cn): {count}")),
    ("family_cn_cleared", N_("科已更新但查無科中文名而清空: {count}")),
    ("whitespace_fixed", N_("科 / 科中文名 / 有效名去除前後空白: {count}")),
    ("added_accepted", N_("新增列 - TaiCOL 有效名: {count}")),
    ("added_synonym", N_("新增列 - TaiCOL 異名: {count}")),
    ("homonym_skipped", N_("同名異物而未新增 (見 skipped.csv): {count}")),
    ("untrusted_skipped", N_("TaiCOL 標為 invalid 而不採用 (見 skipped.csv): {count}")),
    ("ambiguous_skipped", N_("無法判定而未新增 (見 skipped.csv): {count}")),
    ("not_in_source", N_("舊表有、來源查無的列 (原樣保留): {count}")),
    ("ambiguous_old", N_("舊表的列對到無法判定的名稱 (原樣保留): {count}")),
    ("species_rows", N_("新表物種列數: {count}")),
    ("species_with_cn", N_("新表有物種中文名的列: {count}")),
    ("genus_rows", N_("屬表列數: {count}")),
    ("genus_with_family_cn", N_("屬表有科中文名的列: {count}")),
    ("genus_conflict", N_("屬名對到多個科而不收錄: {count}")),
    ("genus_no_family", N_("屬沒有 family 階層而不收錄: {count}")),
)


class UpdateError(Exception):
    """更新過程中無法繼續的錯誤 (訊息已經是要給使用者看的文字)"""


class BlockedError(UpdateError):
    """對方回應 429 / 403: 立刻停止, 不重試也不繞過"""


# ---------------------------------------------------------------------------
# 純函式: 正規化與比對
# ---------------------------------------------------------------------------


def normalize_name(name: str) -> str:
    """學名正規化: 去頭尾空白、不斷行空白等換成一般空白、多重空白壓成一個

    Normalize a scientific name: strip, map exotic spaces to a plain space, collapse runs.
    """
    return re.sub(r"\s+", " ", name).strip()


def has_private_use(text: str) -> bool:
    """是否含私用區字元 (U+E000-U+F8FF; 舊表的壞字)"""
    return PRIVATE_USE.search(text) is not None


def visible(text: str) -> str:
    """把看不見或會誤導的字元 (特殊空白、控制字元、私用區) 轉成 \\uXXXX, 讓報告裡看得出差異"""
    out = []
    for ch in text:
        category = unicodedata.category(ch)
        if (ch != " " and category in ("Zs", "Zl", "Zp")) or category in ("Cc", "Cf", "Co"):
            out.append(f"\\u{ord(ch):04x}")
        else:
            out.append(ch)
    return "".join(out)


def classify_cn_difference(old: str, new: str) -> str:
    """兩個不同的中文名屬於哪一種差異 (只供 review.csv 分流, 不影響任何自動決定)

    回傳 DIFF_* 常數: 僅異體字或簡繁差異 / 僅差一字 / 部分字相同 / 完全不同
    """
    fold_old = "".join(VARIANT_FOLD.get(ch, ch) for ch in old)
    fold_new = "".join(VARIANT_FOLD.get(ch, ch) for ch in new)
    if fold_old == fold_new:
        return DIFF_VARIANT
    same_length = len(fold_old) == len(fold_new)
    if same_length and sum(a != b for a, b in zip(fold_old, fold_new, strict=True)) == 1:
        return DIFF_ONE_CHAR
    if set(fold_old) & set(fold_new):
        return DIFF_PARTIAL
    return DIFF_DIFFERENT


# ---------------------------------------------------------------------------
# 純函式: TaiCOL 名錄
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class NameInfo:
    """TaiCOL 對一個學名的判定

    status: "accepted" 或 "synonym"; valid_name / cn / family 一律是「現行有效名」的 (異名沿用其有效名的)。
    cn 與 family 是空字串代表 TaiCOL 沒有這項資料 (不是 0, 也不是查詢失敗)。
    """

    status: str
    valid_name: str
    cn: str
    family: str


@dataclass
class Lookup:
    """TaiCOL 魚類名錄的查詢表"""

    names: dict[str, NameInfo] = field(default_factory=dict)
    ambiguous: set[str] = field(default_factory=set)  # 無法判定的名稱: 不新增、也不拿來改舊表
    skipped: list[tuple[str, str, str]] = field(default_factory=list)  # (名稱, 原因, 細節)


def is_fish(row: Mapping[str, str]) -> bool:
    """DwC-A 的一列是不是魚類 (依 phylum 與 class 欄)"""
    return row.get("phylum") == FISH_PHYLUM and row.get("class") in FISH_CLASSES


def build_taicol_lookup(rows: Iterable[Mapping[str, str]]) -> Lookup:
    """從 DwC-A 的列建立魚類學名查詢表 (有效名與異名都收)

    Args:
        rows: DwC-A taxon.txt 的列 (欄名見 meta.xml: taxonID、acceptedNameUsageID、scientificName、
            acceptedNameUsage、family、vernacularName、taxonomicStatus 等)。非魚類會被忽略。

    規則:
        - 有效名 (taxonomicStatus == accepted): 自己的中文名與科。
        - 同模異名 (homotypic synonym): 以 acceptedNameUsageID 找到有效名列, 沿用其有效名、中文名與科。
        - 其他狀態 (invalid, 可能是誤用名): 不採用, 記入 skipped (原因見 TAICOL_TRUSTED_SYNONYM 的說明)。
        - 異名與某個有效名同名 (同名異物): 保留有效名的資料, 異名不收, 記入 skipped。
        - 同一異名對到多個不同有效名、或有多個內容不同的同名有效名: 無法判定, 兩者都不收。
    """
    lookup = Lookup()
    accepted_by_id: dict[str, tuple[str, str, str]] = {}
    accepted_by_name: dict[str, set[tuple[str, str]]] = defaultdict(set)
    synonym_rows: list[tuple[str, str, str]] = []  # (異名, 有效名列 ID, 有效名)
    for row in rows:
        if not is_fish(row):
            continue
        name = normalize_name(row.get("scientificName", ""))
        if not name:
            continue
        if row.get("taxonomicStatus") == TAICOL_ACCEPTED:
            cn = normalize_name(row.get("vernacularName", ""))
            family = normalize_name(row.get("family", ""))
            accepted_by_id[row["taxonID"]] = (name, cn, family)
            accepted_by_name[name].add((cn, family))
        elif row.get("taxonomicStatus") == TAICOL_TRUSTED_SYNONYM:
            synonym_rows.append(
                (
                    name,
                    row.get("acceptedNameUsageID", ""),
                    normalize_name(row.get("acceptedNameUsage", "")),
                )
            )
        else:
            lookup.skipped.append(
                (name, SKIP_UNTRUSTED, normalize_name(row.get("acceptedNameUsage", "")))
            )

    for name, variants in accepted_by_name.items():
        if len(variants) > 1:
            lookup.ambiguous.add(name)
            detail = " / ".join(sorted(f"{cn}|{family}" for cn, family in variants))
            lookup.skipped.append((name, SKIP_DUP_ACCEPTED, detail))
            continue
        (cn, family), *_ = variants
        lookup.names[name] = NameInfo("accepted", name, cn, family)

    targets: dict[str, set[tuple[str, str, str]]] = defaultdict(set)
    for name, accepted_id, accepted_name in synonym_rows:
        target = accepted_by_id.get(accepted_id)
        if target is None and accepted_name in accepted_by_name:
            # 沒有 ID 時退而用名稱, 但要名稱唯一才採用
            variants = accepted_by_name[accepted_name]
            if len(variants) == 1:
                (cn, family), *_ = variants
                target = (accepted_name, cn, family)
        if target is None:
            lookup.skipped.append((name, SKIP_UNRESOLVED, accepted_name))
            continue
        if target[0] == name:
            continue
        targets[name].add(target)

    for name, found in sorted(targets.items()):
        if name in accepted_by_name:
            valid = " / ".join(sorted(t[0] for t in found))
            lookup.skipped.append((name, SKIP_HOMONYM, valid))
        elif len(found) > 1:
            lookup.ambiguous.add(name)
            valid = " / ".join(sorted(t[0] for t in found))
            lookup.skipped.append((name, SKIP_AMBIGUOUS, valid))
        else:
            ((valid_name, cn, family),) = found
            lookup.names[name] = NameInfo("synonym", valid_name, cn, family)
    return lookup


# ---------------------------------------------------------------------------
# 純函式: 合併成新對照表
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class Change:
    """changes.csv 的一筆: 一個被改動的儲存格, 或一整列的新增 / 捨棄"""

    name: str
    column: str
    old: str
    new: str
    reason: str  # REASON_* 常數 (寫檔時才 tr)
    source: str


@dataclass(frozen=True)
class ReviewItem:
    """review.csv 的一筆: 需要人確認、而程式沒有自動改的項目"""

    name: str
    valid_name: str
    old_cn: str
    taicol_cn: str
    kind: str  # DIFF_* 常數
    note: str = ""


@dataclass
class MergeResult:
    rows: list[dict[str, str]]
    changes: list[Change]
    review: list[ReviewItem]
    skipped: list[tuple[str, str, str, str]]  # (項目種類, 名稱, 原因, 細節)
    stats: Counter[str]


def _completeness(row: Mapping[str, str]) -> int:
    return sum(1 for column in REF_COLUMNS if row.get(column, "").strip())


def merge_reference(
    old_rows: list[dict[str, str]],
    lookup: Lookup,
    family_cn: Mapping[str, str],
    *,
    taicol_source: str,
    family_source: str,
) -> MergeResult:
    """依規則把舊表與 TaiCOL 合併成新表 (純函式: 不讀檔、不連網)

    Args:
        old_rows: 舊表的列 (欄名見 REF_COLUMNS, 值都是字串, 空白為 "")。
        lookup: build_taicol_lookup 的結果。
        family_cn: 科 (拉丁名) → 科中文名; 沒有的科不在表中。
        taicol_source / family_source: 寫進 changes.csv 的「來源」欄。
    """
    stats: Counter[str] = Counter()
    changes: list[Change] = []
    review: list[ReviewItem] = []
    skipped = [(str(KIND_TAICOL), n, reason, detail) for n, reason, detail in lookup.skipped]
    stats["old_rows"] = len(old_rows)
    stats["homonym_skipped"] = sum(1 for _, reason, _ in lookup.skipped if reason == SKIP_HOMONYM)
    stats["untrusted_skipped"] = sum(
        1 for _, reason, _ in lookup.skipped if reason == SKIP_UNTRUSTED
    )
    stats["ambiguous_skipped"] = sum(
        1 for _, reason, _ in lookup.skipped if reason in (SKIP_AMBIGUOUS, SKIP_DUP_ACCEPTED)
    )

    # 1. 學名正規化, 重複者保留資訊較完整的一列 (同樣完整時取舊表較前面的)
    normalized: list[tuple[str, dict[str, str]]] = []
    for row in old_rows:
        raw = row.get("Scientific_name", "")
        name = normalize_name(raw)
        normalized.append((name, {column: row.get(column, "") for column in REF_COLUMNS}))
    best: dict[str, int] = {}
    for index, (name, row) in enumerate(normalized):
        if name and (
            name not in best or _completeness(row) > _completeness(normalized[best[name]][1])
        ):
            best[name] = index
    kept: list[dict[str, str]] = []
    for index, (name, row) in enumerate(normalized):
        raw = old_rows[index].get("Scientific_name", "")
        if name and best[name] != index:
            stats["dup_dropped"] += 1
            changes.append(
                Change(
                    name,
                    COL_WHOLE_ROW,
                    visible(" | ".join(row.values())),
                    "",
                    REASON_DUP_DROPPED,
                    "",
                )
            )
            continue
        if name and sum(1 for n, _ in normalized if n == name) > 1:
            changes.append(Change(name, COL_WHOLE_ROW, "", "", REASON_DUP_KEPT, ""))
        if name != raw:
            stats["name_normalized"] += 1
            changes.append(
                Change(name, "Scientific_name", visible(raw), name, REASON_NAME_NORMALIZED, "")
            )
        row["Scientific_name"] = name
        kept.append(row)
    stats["kept_rows"] = len(kept)

    # 2. 逐列與 TaiCOL 比對
    for row in kept:
        _merge_row(row, lookup, family_cn, taicol_source, family_source, changes, review, stats)

    # 3. 新增舊表沒有的學名 (有效名與異名各一列)
    existing = {row["Scientific_name"] for row in kept}
    added: list[dict[str, str]] = []
    for name, info in sorted(lookup.names.items()):
        if name in existing:
            continue
        valid = info.valid_name if info.status == "synonym" else ""
        row = dict.fromkeys(REF_COLUMNS, "")
        row.update(
            Family=info.family,
            Family_cn=family_cn.get(info.family, ""),
            Scientific_name=name,
            Scientific_name_cn=info.cn,
            Valid_name=valid,
        )
        added.append(row)
        key = "added_synonym" if info.status == "synonym" else "added_accepted"
        stats[key] += 1
        reason = REASON_ADDED_SYNONYM if info.status == "synonym" else REASON_ADDED_ACCEPTED
        summary = " | ".join(v for v in (row["Family"], row["Scientific_name_cn"], valid) if v)
        changes.append(Change(name, COL_WHOLE_ROW, "", summary, reason, taicol_source))

    rows = sorted([*kept, *added], key=lambda r: (r["Family"], r["Scientific_name"]))
    stats["species_rows"] = len(rows)
    stats["species_with_cn"] = sum(1 for r in rows if r["Scientific_name_cn"].strip())
    return MergeResult(rows, changes, review, skipped, stats)


def _set_cell(
    row: dict[str, str],
    column: str,
    new: str,
    reason: str,
    source: str,
    changes: list[Change],
) -> None:
    """改一個儲存格並記錄 (值沒變就不記)"""
    old = row[column]
    if old == new:
        return
    changes.append(
        Change(row["Scientific_name"], column, visible(old), visible(new), reason, source)
    )
    row[column] = new


def _merge_row(
    row: dict[str, str],
    lookup: Lookup,
    family_cn: Mapping[str, str],
    taicol_source: str,
    family_source: str,
    changes: list[Change],
    review: list[ReviewItem],
    stats: Counter[str],
) -> None:
    name = row["Scientific_name"]
    # 科 / 科中文名 / 有效名的前後空白 (例: 'Chaetodontidae\t'): 不論來源查不查得到都先整理
    for column in ("Family", "Family_cn", "Valid_name"):
        cleaned = normalize_name(row[column])
        if cleaned != row[column]:
            stats["whitespace_fixed"] += 1
            _set_cell(row, column, cleaned, REASON_STRIP, "", changes)

    info = lookup.names.get(name)
    if name in lookup.ambiguous:
        stats["ambiguous_old"] += 1
        return
    if info is None:
        stats["not_in_source"] += 1
        if row["Valid_name"] and row["Valid_name"] == name:
            stats["valid_blanked"] += 1
            _set_cell(row, "Valid_name", "", REASON_VALID_SELF, "", changes)
        return

    # 物種中文名: 只在「舊值空白」或「舊值含私用區壞字」時採用 TaiCOL; 不同就保留舊值、交給人
    old_cn, new_cn = row["Scientific_name_cn"].strip(), info.cn
    if not new_cn:
        stats["cn_taicol_missing"] += 1
    elif old_cn == new_cn:
        stats["cn_same"] += 1
    elif not old_cn:
        stats["cn_adopted_empty"] += 1
        _set_cell(row, "Scientific_name_cn", new_cn, REASON_CN_EMPTY, taicol_source, changes)
    elif has_private_use(old_cn):
        stats["cn_adopted_pua"] += 1
        _set_cell(row, "Scientific_name_cn", new_cn, REASON_CN_PUA, taicol_source, changes)
    else:
        stats["cn_review"] += 1
        review.append(
            ReviewItem(
                name,
                info.valid_name,
                visible(old_cn),
                new_cn,
                classify_cn_difference(old_cn, new_cn),
            )
        )

    # 有效名: TaiCOL 判定是異名才填 / 改; TaiCOL 視為有效名但舊表另有有效名時不自動改, 交給人
    if info.status == "synonym":
        if row["Valid_name"] != info.valid_name:
            reason = REASON_VALID_UPDATE if row["Valid_name"] else REASON_VALID_FILL
            stats["valid_updated" if row["Valid_name"] else "valid_filled"] += 1
            _set_cell(row, "Valid_name", info.valid_name, reason, taicol_source, changes)
    elif row["Valid_name"] == name:
        stats["valid_blanked"] += 1
        _set_cell(row, "Valid_name", "", REASON_VALID_SELF, taicol_source, changes)
    elif row["Valid_name"]:
        stats["valid_conflict"] += 1
        review.append(
            ReviewItem(
                name,
                name,
                visible(old_cn),
                info.cn,
                DIFF_VALID_NAME,
                f"Valid_name={row['Valid_name']}",
            )
        )

    # 科與科中文名: TaiCOL 查得到就採用 TaiCOL 的 (科變了而查無科中文名時, 舊中文名屬於舊科, 清空)
    if info.family:
        family_changed = row["Family"] != info.family
        if family_changed:
            stats["family_updated"] += 1
            _set_cell(row, "Family", info.family, REASON_FAMILY_UPDATE, taicol_source, changes)
        new_family_cn = family_cn.get(info.family, "")
        if new_family_cn:
            if row["Family_cn"] != new_family_cn:
                stats["family_cn_updated"] += 1
                _set_cell(
                    row, "Family_cn", new_family_cn, REASON_FAMILY_CN_UPDATE, family_source, changes
                )
        elif family_changed and row["Family_cn"]:
            stats["family_cn_cleared"] += 1
            _set_cell(row, "Family_cn", "", REASON_FAMILY_CN_CLEARED, family_source, changes)


# ---------------------------------------------------------------------------
# 純函式: NCBI 屬 -> 科
# ---------------------------------------------------------------------------


def find_fish_roots(names_to_ids: Mapping[str, list[int]]) -> set[int]:
    """NCBI 魚類各綱的 taxid (名稱找不到的記警告)"""
    roots: set[int] = set()
    for root_name in sorted(NCBI_FISH_ROOT_NAMES):
        ids = names_to_ids.get(root_name)
        if ids:
            roots.update(ids)
        else:
            logger.warning(tr("NCBI taxdump 找不到魚類分類群: {name}", name=root_name))
    return roots


def build_genus_rows(
    parent: Mapping[int, int],
    rank: Mapping[int, str],
    name_of: Mapping[int, str],
    roots: set[int],
    family_cn: Mapping[str, str],
) -> tuple[list[dict[str, str]], list[tuple[str, str, str, str]], Counter[str]]:
    """魚類各綱底下所有 rank 為 genus 的節點 → (屬, 科, 科中文名)

    Args:
        parent: taxid → 父節點 taxid (根節點的父節點是自己)。
        rank: taxid → rank (至少要有 genus 與 family 節點)。
        name_of: taxid → 學名 (scientific name; 至少要有 genus 與 family 節點)。
        roots: 魚類各綱的 taxid。
        family_cn: 科 (拉丁名) → 科中文名。

    同一個屬名對到多個科時不收錄 (BLAST 回傳的是名稱, 對不到唯一的科就寧可不顯示), 記入 skipped。
    """
    stats: Counter[str] = Counter()
    families_of: dict[str, set[str]] = defaultdict(set)
    no_family: set[str] = set()
    for taxid, node_rank in rank.items():
        if node_rank != NCBI_RANK_GENUS or taxid not in name_of:
            continue
        family_id, in_fish = None, False
        node, steps = taxid, 0
        while steps < 100:  # 上限只為防止資料損壞時的無窮迴圈
            if node in roots:
                in_fish = True
                break
            up = parent.get(node)
            if up is None or up == node:
                break
            node = up
            steps += 1
            if family_id is None and rank.get(node) == NCBI_RANK_FAMILY:
                family_id = node
        if not in_fish:
            continue
        genus = name_of[taxid]
        if family_id is None or family_id not in name_of:
            no_family.add(genus)
        else:
            families_of[genus].add(name_of[family_id])

    rows: list[dict[str, str]] = []
    skipped: list[tuple[str, str, str, str]] = []
    for genus in sorted(families_of):
        families = families_of[genus]
        if len(families) > 1:
            stats["genus_conflict"] += 1
            skipped.append(
                (str(KIND_NCBI), genus, SKIP_GENUS_CONFLICT, " / ".join(sorted(families)))
            )
            continue
        (family,) = families
        rows.append({"Genus": genus, "Family": family, "Family_cn": family_cn.get(family, "")})
    for genus in sorted(no_family - set(families_of)):
        stats["genus_no_family"] += 1
        skipped.append((str(KIND_NCBI), genus, SKIP_GENUS_NO_FAMILY, ""))
    stats["genus_rows"] = len(rows)
    stats["genus_with_family_cn"] = sum(1 for r in rows if r["Family_cn"])
    return rows, skipped, stats


# ---------------------------------------------------------------------------
# 對外請求 (有間隔、可續傳、記錄、遇 429 / 403 立刻停止)
# ---------------------------------------------------------------------------


class RequestLog:
    """記錄每一個對外請求 (網域、狀態碼、網址), 並統計各網域的累計數

    累計數包含先前執行 (記在 work_dir/requests.log), 供事後查核; 請求上限只看這次執行。
    """

    def __init__(self, path: Path) -> None:
        self.path = path
        self.this_run: Counter[str] = Counter()
        self.before: Counter[str] = Counter()
        self.blocked: list[str] = []
        if path.exists():
            for line in path.read_text(encoding="utf-8").splitlines():
                host = line.split("\t")[0]
                if host:
                    self.before[host] += 1

    def record(self, url: str, status: int | str) -> None:
        host = urllib.parse.urlsplit(url).hostname or ""
        self.this_run[host] += 1
        if status in BLOCKED_CODES:
            self.blocked.append(f"{host} {status}")
        self.path.parent.mkdir(parents=True, exist_ok=True)
        with self.path.open("a", encoding="utf-8") as f:
            f.write(f"{host}\t{status}\t{datetime.now(UTC).isoformat(timespec='seconds')}\t{url}\n")

    def total(self, host: str) -> int:
        return self.before[host] + self.this_run[host]


@dataclass
class Downloaded:
    path: Path
    last_modified: str  # 來源伺服器回報的檔案日期 (YYYY-MM-DD); 沒有時是下載日, 見 date_is_download
    date_is_download: bool


def _meta_path(dest: Path) -> Path:
    return dest.with_name(dest.name + ".meta.json")


def read_cached(dest: Path) -> Downloaded | None:
    """已下載完成的檔案 (沒有就回傳 None); 日期取自 meta, 沒有 meta 時用檔案修改日"""
    if not dest.exists():
        return None
    meta = _meta_path(dest)
    if meta.exists():
        data = json.loads(meta.read_text(encoding="utf-8"))
        return Downloaded(dest, data["date"], data.get("date_is_download", False))
    stamp = datetime.fromtimestamp(dest.stat().st_mtime, UTC).date().isoformat()
    return Downloaded(dest, stamp, True)


def download_file(url: str, dest: Path, log: RequestLog) -> Downloaded:
    """下載單一檔案 (單一連線); 中斷時保留 .part, 重跑會用 Range 續傳

    Raises:
        BlockedError: 429 / 403
        UpdateError: 其他失敗 (訊息含已保留的位元組數與重跑方式)
    """
    dest.parent.mkdir(parents=True, exist_ok=True)
    part = dest.with_name(dest.name + ".part")
    start = part.stat().st_size if part.exists() else 0
    headers = {"User-Agent": USER_AGENT}
    if start:
        headers["Range"] = f"bytes={start}-"
        logger.info(tr("續傳下載 {url} (已有 {size} 位元組)", url=url, size=start))
    else:
        logger.info(tr("下載 {url}", url=url))
    try:
        response = urllib.request.urlopen(
            urllib.request.Request(url, headers=headers), timeout=HTTP_TIMEOUT
        )
    except urllib.error.HTTPError as e:
        log.record(url, e.code)
        if e.code in BLOCKED_CODES:
            raise BlockedError(
                tr("{url} 回應 {code}, 已停止, 不重試也不繞過", url=url, code=e.code)
            ) from e
        if e.code == 416 and start:
            part.unlink()  # 續傳範圍不合 (檔案可能已更新): 丟掉殘檔, 重跑會重新下載
        raise UpdateError(tr("下載失敗: {url} 回應 {code}", url=url, code=e.code)) from e
    except (urllib.error.URLError, TimeoutError, OSError) as e:
        raise UpdateError(tr("下載失敗: {url} ({error})", url=url, error=e)) from e
    with response:
        log.record(url, response.status)
        resumed = response.status == 206 and start > 0
        total = _expected_total(response, start if resumed else 0)
        last_modified = response.headers.get("Last-Modified")
        try:
            with part.open("ab" if resumed else "wb") as f:
                while chunk := response.read(CHUNK_SIZE):
                    f.write(chunk)
        except (OSError, http.client.HTTPException) as e:
            raise UpdateError(
                tr(
                    "下載中斷: {url} (已保留 {size} 位元組, 重跑會接著下載; 原因: {error})",
                    url=url,
                    size=part.stat().st_size,
                    error=e,
                )
            ) from e
    size = part.stat().st_size
    if total is not None and size != total:
        raise UpdateError(
            tr(
                "下載不完整: {url} 預期 {total} 位元組, 實際 {size}; 重跑會接著下載",
                url=url,
                total=total,
                size=size,
            )
        )
    if last_modified:
        date = parsedate_to_datetime(last_modified).astimezone(UTC).date().isoformat()
        from_download = False
    else:
        date, from_download = datetime.now(UTC).date().isoformat(), True
    os.replace(part, dest)
    _meta_path(dest).write_text(
        json.dumps({"url": url, "date": date, "date_is_download": from_download, "size": size}),
        encoding="utf-8",
    )
    return Downloaded(dest, date, from_download)


def _expected_total(response: Any, offset: int) -> int | None:
    """回應宣告的整個檔案大小 (位元組); 伺服器沒說就回傳 None"""
    content_range = response.headers.get("Content-Range")
    if content_range and "/" in content_range:
        tail = content_range.rsplit("/", 1)[1]
        return int(tail) if tail.isdigit() else None
    length = response.headers.get("Content-Length")
    return offset + int(length) if length and length.isdigit() else None


def cache_age_days(dest: Path, now: datetime | None = None) -> int:
    """快取檔是幾天前取得的 (依檔案修改時間)"""
    fetched = datetime.fromtimestamp(dest.stat().st_mtime)
    return ((now or datetime.now()) - fetched).days


def ensure_download(
    url: str, dest: Path, log: RequestLog, offline: bool, now: datetime | None = None
) -> Downloaded:
    """快取夠新就用快取, 太舊就重新下載; 離線模式一律用快取, 沒有快取就報錯

    重新下載失敗時舊快取不會被動到 (先寫 .part, 成功才取代), 但也不會默默退回舊快取:
    讓使用者自己決定要不要加 --offline 用舊資料。
    """
    cached = read_cached(dest)
    if cached is not None:
        age = cache_age_days(dest, now)
        if offline or age <= CACHE_MAX_AGE_DAYS:
            logger.info(tr("使用快取 ({days} 天前取得): {path}", days=age, path=dest))
            return cached
        logger.info(tr("快取已 {days} 天, 重新下載: {path}", days=age, path=dest))
    elif offline:
        raise UpdateError(tr("離線模式但沒有快取: {path}", path=dest))
    return download_file(url, dest, log)


@dataclass
class FamilyResult:
    cn: str  # 空字串: TaiCOL 沒有這個科的中文名
    found: bool  # False: API 回應成功但查無此科 (不是 0, 也不是失敗)
    fetched: str  # 取得日期 YYYY-MM-DD


def fetch_family_cn(
    families: Iterable[str],
    cache_dir: Path,
    log: RequestLog,
    offline: bool,
    sleep: Callable[[float], None] = time.sleep,
    now: datetime | None = None,
) -> dict[str, FamilyResult]:
    """由 TaiCOL API 取得各科的中文名 (有快取、可續跑)

    成功的結果 (含「查無此科」) 都寫進 cache_dir; 失敗的不寫, 重跑時只補缺的。
    連網執行時, 超過 CACHE_MAX_AGE_DAYS 的快取會重新查詢; 離線模式一律用快取。

    Raises:
        BlockedError: 429 / 403
        UpdateError: 離線模式快取不足、請求數超過上限、或有科反覆失敗
    """
    results: dict[str, FamilyResult] = {}
    todo: list[str] = []
    today = (now or datetime.now(UTC)).date()
    for family in sorted(set(families)):
        if not FAMILY_NAME.fullmatch(family):
            raise UpdateError(tr("科名格式異常, 不送出請求: {name}", name=repr(family)))
        cache = cache_dir / f"{family}.json"
        if cache.exists():
            data = json.loads(cache.read_text(encoding="utf-8"))
            results[family] = FamilyResult(data["cn"], data["found"], data["fetched"])
            age = (today - datetime.fromisoformat(data["fetched"]).date()).days
            if not offline and age > CACHE_MAX_AGE_DAYS:
                todo.append(family)  # 太舊: 重新查詢, 成功後覆蓋
        else:
            todo.append(family)
    logger.info(
        tr(
            "科中文名: 快取 {cached} 個, 需查詢 {todo} 個",
            cached=len(set(results) - set(todo)),
            todo=len(todo),
        )
    )
    if todo and offline:
        raise UpdateError(
            tr("離線模式但科中文名快取缺 {count} 個 (例: {name})", count=len(todo), name=todo[0])
        )
    cache_dir.mkdir(parents=True, exist_ok=True)
    failed: list[str] = []
    last_request = 0.0
    for index, family in enumerate(todo, 1):
        if log.this_run[API_HOST] >= MAX_API_REQUESTS:
            raise UpdateError(
                tr(
                    "這次執行對 {host} 的請求已達上限 {limit}, 停止 (已查的結果有保留)",
                    host=API_HOST,
                    limit=MAX_API_REQUESTS,
                )
            )
        wait = last_request + API_MIN_INTERVAL - time.monotonic()
        if wait > 0:
            sleep(wait)
        url = TAICOL_API_FAMILY_URL.format(name=urllib.parse.quote(family))
        last_request = time.monotonic()
        try:
            payload = _get_json(url, log)
        except UpdateError as e:
            if isinstance(e, BlockedError):
                raise
            logger.error(str(e))
            failed.append(family)
            continue
        matches = [
            item
            for item in payload.get("data") or []
            if item.get("rank") == "Family" and item.get("simple_name") == family
        ]
        cn = normalize_name(str(matches[0].get("common_name_c") or "")) if matches else ""
        result = FamilyResult(cn, bool(matches), datetime.now(UTC).date().isoformat())
        results[family] = result
        (cache_dir / f"{family}.json").write_text(
            json.dumps(
                {"cn": result.cn, "found": result.found, "fetched": result.fetched},
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )
        if index % 50 == 0:
            logger.info(tr("科中文名進度: {done} / {total}", done=index, total=len(todo)))
    if failed:
        raise UpdateError(
            tr(
                "{count} 個科查詢失敗 (例: {name}); 已查的結果有保留, 重跑會接著查",
                count=len(failed),
                name=failed[0],
            )
        )
    return results


def _get_json(url: str, log: RequestLog) -> dict[str, Any]:
    """GET 一個 JSON; 暫時性錯誤重試 RETRIES 次 (間隔加倍), 429 / 403 立刻停止"""
    last_error: Exception | None = None
    for attempt in range(RETRIES):
        if attempt:
            time.sleep(API_MIN_INTERVAL * 2**attempt)
        try:
            with urllib.request.urlopen(
                urllib.request.Request(url, headers={"User-Agent": USER_AGENT}),
                timeout=HTTP_TIMEOUT,
            ) as response:
                log.record(url, response.status)
                return json.loads(response.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            log.record(url, e.code)
            if e.code in BLOCKED_CODES:
                raise BlockedError(
                    tr("{url} 回應 {code}, 已停止, 不重試也不繞過", url=url, code=e.code)
                ) from e
            last_error = e
            if e.code < 500:
                break  # 4xx 重試沒有意義
        except (urllib.error.URLError, TimeoutError, OSError, ValueError) as e:
            last_error = e
    raise UpdateError(tr("請求失敗: {url} ({error})", url=url, error=last_error))


# ---------------------------------------------------------------------------
# 讀取下載的檔案
# ---------------------------------------------------------------------------


@dataclass
class TaicolArchive:
    rows: list[dict[str, str]]
    version: str
    released: str


def read_taicol_archive(path: Path) -> TaicolArchive:
    """讀 DwC-A: taxon.txt (tab 分隔) 與 eml.xml 的版本與發布日期"""
    with zipfile.ZipFile(path) as archive:
        names = archive.namelist()
        if "taxon.txt" not in names or "eml.xml" not in names:
            raise UpdateError(tr("DwC-A 內容不符預期 (缺 taxon.txt 或 eml.xml): {path}", path=path))
        eml = archive.read("eml.xml").decode("utf-8")
        with archive.open("taxon.txt") as raw:
            text = io.TextIOWrapper(raw, encoding="utf-8", newline="")
            reader = csv.DictReader(text, delimiter="\t", quoting=csv.QUOTE_NONE)
            rows = [dict(row) for row in reader if row.get("class") in FISH_CLASSES]
    version = re.search(r'packageId="[^"]*/v([\d.]+)"', eml)
    released = re.search(r"<pubDate>\s*(\S+)\s*</pubDate>", eml)
    if not version or not released:
        raise UpdateError(tr("DwC-A 的 eml.xml 讀不到版本或發布日期: {path}", path=path))
    return TaicolArchive(rows, version.group(1), released.group(1))


def _dmp_fields(raw: bytes) -> list[str]:
    return raw.decode("utf-8").rstrip("\n").removesuffix("\t|").split("\t|\t")


def read_taxdump(
    path: Path,
) -> tuple[dict[int, int], dict[int, str], dict[int, str], set[int]]:
    """讀 taxdump.tar.gz 的 nodes.dmp 與 names.dmp (串流讀取, 不解壓到磁碟)

    Returns:
        (parent, rank, name_of, roots): parent 含所有節點; rank 只留 genus 與 family;
        name_of 只留 genus、family 與魚類各綱; roots 是魚類各綱 taxid。
    """
    parent: dict[int, int] = {}
    rank: dict[int, str] = {}
    with tarfile.open(path, "r:gz") as tar:
        member = tar.extractfile("nodes.dmp")
        if member is None:
            raise UpdateError(tr("taxdump 缺少 nodes.dmp: {path}", path=path))
        for raw in member:
            fields = _dmp_fields(raw)
            taxid = int(fields[0])
            parent[taxid] = int(fields[1])
            if fields[2] in (NCBI_RANK_GENUS, NCBI_RANK_FAMILY):
                rank[taxid] = fields[2]
    name_of: dict[int, str] = {}
    root_ids: dict[str, list[int]] = defaultdict(list)
    with tarfile.open(path, "r:gz") as tar:
        member = tar.extractfile("names.dmp")
        if member is None:
            raise UpdateError(tr("taxdump 缺少 names.dmp: {path}", path=path))
        for raw in member:
            fields = _dmp_fields(raw)
            if fields[3] != SCIENTIFIC_NAME_CLASS:
                continue
            taxid = int(fields[0])
            if taxid in rank:
                name_of[taxid] = fields[1]
            if fields[1] in NCBI_FISH_ROOT_NAMES:
                root_ids[fields[1]].append(taxid)
                name_of[taxid] = fields[1]
    return parent, rank, name_of, find_fish_roots(root_ids)


# ---------------------------------------------------------------------------
# 輸出
# ---------------------------------------------------------------------------


def _write_csv(path: Path, header: list[str], rows: Iterable[Iterable[str]]) -> None:
    """UTF-8 with BOM (Excel 直接開啟不亂碼)"""
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(header)
        writer.writerows(rows)


def write_reports(
    work_dir: Path, result: MergeResult, genus_skipped: list[tuple[str, str, str, str]]
) -> None:
    """changes.csv、review.csv、skipped.csv (欄名與原因文字依目前語言)"""
    work_dir.mkdir(parents=True, exist_ok=True)
    _write_csv(
        work_dir / "changes.csv",
        [tr("學名"), tr("欄位"), tr("舊值"), tr("新值"), tr("原因"), tr("來源")],
        [[c.name, tr(c.column), c.old, c.new, tr(c.reason), c.source] for c in result.changes],
    )
    _write_csv(
        work_dir / "review.csv",
        [
            tr("學名"),
            tr("現行有效名"),
            tr("舊中文名"),
            tr("TaiCOL 中文名"),
            tr("差異類型"),
            tr("備註"),
        ],
        [
            [r.name, r.valid_name, r.old_cn, r.taicol_cn, tr(r.kind), r.note]
            for r in sorted(result.review, key=lambda r: (r.kind, r.name))
        ],
    )
    _write_csv(
        work_dir / "skipped.csv",
        [tr("項目"), tr("名稱"), tr("原因"), tr("細節")],
        [
            [tr(kind), name, tr(reason), detail]
            for kind, name, reason, detail in [*result.skipped, *genus_skipped]
        ],
    )


def format_summary(stats: Mapping[str, int], extra: list[str]) -> str:
    """summary.txt 的內容"""
    lines = [tr(label, count=stats.get(key, 0)) for key, label in SUMMARY_LINES]
    with_cn = stats.get("genus_with_family_cn", 0)
    genus = stats.get("genus_rows", 0)
    ratio = f"{with_cn / genus:.1%}" if genus else tr("無資料")
    lines.append(tr("屬表有科中文名的比例: {ratio}", ratio=ratio))
    return "\n".join([*lines, *extra]) + "\n"


def write_workbook(
    output: Path,
    rows: list[dict[str, str]],
    genus_rows: list[dict[str, str]],
    about: list[tuple[str, str]],
) -> None:
    """寫出對照表: 第一個工作表 ref (欄位與舊表相同)、genus、about; 空字串寫成空儲存格"""

    def frame(data: list[dict[str, str]], columns: tuple[str, ...]) -> pd.DataFrame:
        return pd.DataFrame(
            [[row[c] or None for c in columns] for row in data], columns=pd.Index(columns)
        )

    output.parent.mkdir(parents=True, exist_ok=True)
    temp = output.with_name(output.name + ".tmp")
    with pd.ExcelWriter(temp, engine="openpyxl") as writer:
        frame(rows, REF_COLUMNS).to_excel(writer, sheet_name=SHEET_REF, index=False)
        frame(genus_rows, GENUS_COLUMNS).to_excel(writer, sheet_name=SHEET_GENUS, index=False)
        pd.DataFrame(about, columns=pd.Index(["key", "value"])).to_excel(
            writer, sheet_name=SHEET_ABOUT, index=False
        )
    os.replace(temp, output)


def read_old_table(path: Path) -> list[dict[str, str]]:
    """讀舊表的第一個工作表; 欄位必須與 REF_COLUMNS 一致"""
    frame = pd.read_excel(path, sheet_name=0, dtype=str, keep_default_na=False, engine="openpyxl")
    missing = [c for c in REF_COLUMNS if c not in frame.columns]
    if missing:
        raise UpdateError(
            tr("舊表缺少欄位 {columns}: {path}", columns=", ".join(missing), path=path)
        )
    return [
        {column: str(value) for column, value in record.items()}
        for record in frame.loc[:, list(REF_COLUMNS)].to_dict("records")
    ]


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=tr("由 TaiCOL 與 NCBI 更新中文名對照表 (不覆蓋舊檔, 另存新版)")
    )
    parser.add_argument("--old", help=tr("舊對照表路徑 (預設: docs/ 中最新的 ref_*.xlsx)"))
    parser.add_argument("--output", help=tr("新對照表路徑 (預設: docs/ref_<今天日期>.xlsx)"))
    parser.add_argument(
        "--work-dir",
        default=str(_project_root / "logs" / "ref_update"),
        help=tr("下載快取與報告的位置 (預設: logs/ref_update/)"),
    )
    parser.add_argument("--offline", action="store_true", help=tr("只用快取, 不連網"))
    return parser.parse_args(argv)


def build_reference(args: argparse.Namespace) -> str:
    """執行整個更新, 回傳 summary 文字

    Raises:
        UpdateError: 無法繼續 (含 BlockedError)
    """
    work_dir = Path(args.work_dir)
    work_dir.mkdir(parents=True, exist_ok=True)
    old_path = Path(args.old) if args.old else Path(find_latest_ref_file())
    if not old_path.is_file():
        raise UpdateError(tr("找不到舊對照表: {path}", path=old_path))
    today = datetime.now()
    output = (
        Path(args.output) if args.output else _project_root / "docs" / f"ref_{today:%Y%m%d}.xlsx"
    )
    if output.resolve() == old_path.resolve():
        raise UpdateError(
            tr(
                "輸出與來源是同一個檔案 ({path}): 這份對照表就是今天產生的, 不需要再更新; "
                "真的要重做請用 --output 指定另一個檔名",
                path=output,
            )
        )

    log = RequestLog(work_dir / "requests.log")
    downloads = work_dir / "downloads"

    # 1. TaiCOL 名錄
    dwca = ensure_download(TAICOL_DWCA_URL, downloads / "taicol_dwca.zip", log, args.offline)
    archive = read_taicol_archive(dwca.path)
    lookup = build_taicol_lookup(archive.rows)
    logger.info(
        tr(
            "TaiCOL 名錄 v{version} (發布 {released}): 魚類 {rows} 列, 可查學名 {names} 個",
            version=archive.version,
            released=archive.released,
            rows=len(archive.rows),
            names=len(lookup.names),
        )
    )

    # 2. 科中文名 (只查名錄裡有魚類的科)
    families = {info.family for info in lookup.names.values() if info.family}
    family_results = fetch_family_cn(families, work_dir / "cache" / "family", log, args.offline)
    family_cn = {name: r.cn for name, r in family_results.items() if r.cn}
    fetched_dates = sorted({r.fetched for r in family_results.values()})

    # 3. NCBI 屬 -> 科
    taxdump = ensure_download(NCBI_TAXDUMP_URL, downloads / "taxdump.tar.gz", log, args.offline)
    logger.info(tr("讀取 NCBI taxdump (約需一分鐘)"))
    parent, rank, name_of, roots = read_taxdump(taxdump.path)
    genus_rows, genus_skipped, genus_stats = build_genus_rows(
        parent, rank, name_of, roots, family_cn
    )

    # 4. 合併
    taicol_source = tr(
        "TaiCOL 名錄 v{version} ({released})", version=archive.version, released=archive.released
    )
    family_source = tr(
        "TaiCOL API ({dates} 取得)",
        dates="~".join(dict.fromkeys([fetched_dates[0], fetched_dates[-1]]))
        if fetched_dates
        else "",
    )
    result = merge_reference(
        read_old_table(old_path),
        lookup,
        family_cn,
        taicol_source=taicol_source,
        family_source=family_source,
    )
    result.stats.update(genus_stats)

    # 5. 輸出
    about = [
        ("generated_at", datetime.now().replace(microsecond=0).isoformat()),
        ("taicol_version", archive.version),
        ("taicol_released", archive.released),
        (
            "taicol_family_cn_fetched",
            "~".join(dict.fromkeys([fetched_dates[0], fetched_dates[-1]])) if fetched_dates else "",
        ),
        ("ncbi_taxdump_date", taxdump.last_modified),
        ("species_rows", str(len(result.rows))),
        ("genus_rows", str(len(genus_rows))),
        ("generator", GENERATOR),
    ]
    write_workbook(output, result.rows, genus_rows, about)
    write_reports(work_dir, result, genus_skipped)
    extra = [
        tr(
            "TaiCOL 名錄: v{version}, 發布 {released}",
            version=archive.version,
            released=archive.released,
        ),
        tr("NCBI taxdump 日期: {date}", date=taxdump.last_modified),
        *[
            tr(
                "對 {host} 的請求: 本次 {run} 個 (累計 {total} 個)",
                host=host,
                run=log.this_run[host],
                total=log.total(host),
            )
            for host in sorted(set(log.before) | set(log.this_run))
        ],
        tr("輸出: {path}", path=output),
    ]
    summary = format_summary(result.stats, extra)
    (work_dir / "summary.txt").write_text(summary, encoding="utf-8-sig")
    return summary


def main() -> int:
    """主函式

    Returns:
        int: 0 表示成功, 1 表示失敗 / 0 on success, 1 on failure.
    """
    apply_saved_language()  # 在輸出任何訊息 (含 --help) 前套用使用者上次選的語言
    args = parse_args()
    init_logger(level="INFO", log_file=Path(args.work_dir) / "update_ref.log")
    try:
        summary = build_reference(args)
    except BlockedError as e:
        logger.error(tr("對方拒絕請求, 已停止: {error}", error=e))
        return 1
    except UpdateError as e:
        logger.error(str(e))
        return 1
    except Exception:
        logger.exception(tr("更新對照表時發生未預期的錯誤"))
        return 1
    print(summary)
    return 0


if __name__ == "__main__":
    sys.exit(main())
