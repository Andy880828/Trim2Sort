"""中文名對照表（ref） 更新腳本

Rebuild the Chinese-name reference table (ref) from the sources the lab chose (2026-12-13).

為什麼需要更新: 學名、歸屬的科與中文名會隨分類修訂而過時, 而 BLAST 資料庫回傳的是 NCBI 的名稱。
這支腳本由維護者定期執行 (建議一年一次), 以指定的舊表 (--old) 產生新版, 另存成新檔。

各欄的來源順序 (使用者 2026-12-13 指定, 不可自行更動; 每條規則在 tests/test_update_ref.py 有正反例):
    R1 有效名 (Valid_name): ECoF → FishBase → WoRMS → 保留原值 (列入 review.csv)
    R2 科 (Family): ECoF → FishBase → 屬表 → 保留原值。ECoF 只有在表內每個二名法學名都有快取時
       才是第一順位, 否則全表從 FishBase 起算 (choose_family_mode; 科要全表一致)
    R3 屬表 (genus): NCBI 的魚類屬; 科取物種表同屬有效名列的多數 → FishBase genera → NCBI
    R4 科中文名: 臺灣魚類資料庫魚類名錄 → 舊表該科最常見的值 → TaiCOL API → 留空 (不編造)
    R5 物種中文名: 魚類名錄 → 異名取有效名在名錄的值 → 舊表 → TaiCOL → 空白
    R6 用字更正: CN_CHAR_FIXES (「鳚」→「䲁」、簡體與日文字形) 與 CN_VALUE_FIXES (逐筆指定的錯字)
    R7 棲地與分布: 舊表有值的不動; 空白的填入 ECoF 有效物種紀錄的值
    R8 列: 舊表全部保留; 新增 TaiCOL 有效名與同模異名、魚類名錄的物種、NCBI 異名
    R9 逐列查證更正: ROW_FIXES (逐一查過來源後指定的有效名或中文名, 每筆附出處); 在 R1-R7 之後套用
    輸出前由 audit_output 守門 (屬表與物種表的科一致、一科一個中文名、沒有「鳚」等), 不過就不寫檔。

資料來源 (只連這些網域):
    - Eschmeyer's Catalog of Fishes (researcharchive.calacademy.org): 預設只用既有快取, 不連線;
      要查必須加 --fetch-ecof (先按屬查、判定不了的才按種查, 間隔 5 秒; 被擋就停)
    - FishBase (Source Cooperative 的 parquet, FISHBASE_VERSION; CC BY-NC): 整包下載, 讀取需要 pyarrow
    - 臺灣魚類資料庫魚類名錄 (fishdb.sinica.edu.tw): 分頁清單, 間隔 11 秒
    - WoRMS (www.marinespecies.org): 一次 50 個名稱, 間隔 >= 1 秒, 單次執行上限 300
    - TaiCOL DwC-A (ipt.taibif.tw) 與 API (api.taicol.tw): 新增列、中文名與科中文名的最後順位
    - NCBI Taxonomy taxdump (ftp.ncbi.nlm.nih.gov): 屬表的範圍、各物種的異名 (BLAST 回傳的是 NCBI 的名稱)

用法 / Usage (讀 FishBase 需要 pyarrow, 在非預設的 dependency group「ref」):
    uv run --group ref python scripts/update_ref.py --old 舊表.xlsx --output 新表.xlsx
    uv run --group ref python scripts/update_ref.py --offline     # 只用 --work-dir 內的快取, 不連網

下載的資料會留在 --work-dir 當快取; 連網執行時超過 CACHE_MAX_AGE_DAYS 天的快取會重新取得。
遇到 HTTP 429 / 403 會立刻停止, 不重試也不繞過; 已下載與已查詢的結果都留在 --work-dir, 重跑會接著做。
ECoF 例外: 被擋時只停止 ECoF 的查詢, 保留已查到的, 其餘照常完成, 並寫在 summary.txt。
"""

import argparse
from collections import Counter, defaultdict
from collections.abc import Callable, Iterable, Mapping
import csv
from dataclasses import dataclass, field
from datetime import UTC, datetime
from email.utils import parsedate_to_datetime
from functools import cache
import html
import http.client
import importlib.util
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
from src.utils.path_utils import find_latest_ref_file, get_app_root, get_ref_dir  # noqa: E402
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
NCBI_RANK_SPECIES, NCBI_RANK_SUBSPECIES = "species", "subspecies"
NCBI_KEPT_RANKS = frozenset(
    {NCBI_RANK_GENUS, NCBI_RANK_FAMILY, NCBI_RANK_SPECIES, NCBI_RANK_SUBSPECIES}
)
SCIENTIFIC_NAME_CLASS = "scientific name"
# 新增異名列時採用的 NCBI 名稱類別。不收 includes / misnomer / misspelling / in-part / authority /
# type material / common name 等: 它們不是這個物種的名稱, 或是別的東西的名稱。
NCBI_NAME_CLASSES = frozenset({SCIENTIFIC_NAME_CLASS, "synonym", "equivalent name"})
# 只為「Genus species」或「Genus species subspecies」新增列 (全小寫種小名; 沒有 sp.、cf.、引號、括號等)
NCBI_SPECIES_NAME = re.compile(r"[A-Z][a-z]+ [a-z]+(?: [a-z]+)?")
# 長得像種小名、其實是未定種 / 雜交 / 變種的記號 (sp. 的點被去掉後會符合上面的格式)
NCBI_NOT_EPITHETS = frozenset(
    {"sp", "spp", "cf", "aff", "nr", "x", "var", "f", "gen", "indet", "hybrid"}
)
# 來源給的有效名只收「屬名 種小名 (亞種名)」的學名本體
SPECIES_NAME = re.compile(r"[A-Z][a-z]+(?: [a-z][a-z-]*){1,2}")

# --- WoRMS: 有效名的第三順位 (ECoF 與 FishBase 都沒有判定的名稱才查) ---
# 魚類的 class: TaiCOL 的四個, 加上 WoRMS 對輻鰭魚的稱呼 (Teleostei 等) 與其他魚類各綱。
# 要求 phylum 是 Chordata; 這個清單只用來排除同名的非魚類紀錄。
INTL_FISH_CLASSES = FISH_CLASSES | frozenset(
    {
        "Teleostei",
        "Actinopterygii",
        "Chondrostei",
        "Holostei",
        "Chondrichthyes",
        "Cephalaspidomorphi",
        "Sarcopterygii",
        "Coelacanthimorpha",
        "Dipnomorpha",
    }
)
SOURCE_WORMS = "WoRMS"
WORMS_HOST = "www.marinespecies.org"
WORMS_URL = "https://www.marinespecies.org/rest/AphiaRecordsByMatchNames?{names}&marine_only=false"
WORMS_BATCH = 50  # 單次請求的名稱數 (WoRMS 的上限)
WORMS_MIN_INTERVAL = 1.2  # 秒; 規定至少 1 秒
MAX_WORMS_REQUESTS = 300  # 單次執行對 WoRMS 的請求上限
# WoRMS 的 status 欄除了 accepted / unaccepted, 也會直接寫異名的種類 (實際查詢結果: superseded combination
# 221 筆、各種 misspelling 59 筆等)。這些都是「同一個物種的另一個名稱」, 與 unaccepted 同樣處理;
# nomen dubium / taxon inquirendum / uncertain / nomen nudum / junior homonym / superseded rank 等不在內。
WORMS_SYNONYM_STATUSES = frozenset(
    {
        "unaccepted",
        "superseded combination",
        "junior subjective synonym",
        "junior objective synonym",
        "misspelling - incorrect subsequent spelling",
        "misspelling - incorrect original spelling",
    }
)
# WoRMS 狀態 "unaccepted" 的原因含這些字樣時不當成異名 (誤用名等不是同一個物種的另一個名稱)
WORMS_UNTRUSTED_REASONS = ("misappl", "dubium", "inquirend", "uncertain")
# 快取只存判讀要用的欄位 (原始回應很大); 規則改了不必重新查詢
WORMS_FIELDS = (
    "scientificname",
    "status",
    "unacceptreason",
    "valid_name",
    "phylum",
    "class",
    "match_type",
    "rank",
)
VERDICT_ACCEPTED, VERDICT_SYNONYM, VERDICT_NONE = "accepted", "synonym", "none"

# --- Eschmeyer's Catalog of Fishes (ECoF, 加州科學院): 科與有效名的第一順位 (使用者 2026-12-13 指定) ---
# 沒有整包下載也沒有 API, 只能逐一查物種頁。首頁對腳本的規定 (2026-12-13 讀到): 每 2 秒最多 1 個請求、
# 同時只跑一份、不可從 VPN 或租用的雲端主機連線 (那些位址整批封鎖, 無法解除)。
# 查詢只認「原始組合」與「現行組合」; 其他組合 (例: Chelon affinis, 原始 Mugil、現行 Planiliza) 查無。
# 2026-12-13 以 2.5 秒的間隔逐一按種查到第 1,035 個名稱時回 403, 數小時後解除。使用者規定被擋就停、不繞過,
# 所以預設只用既有快取, 要查才加 --fetch-ecof; 之後改成先按屬查 (請求數少一半以上) 並把間隔放慢到 5 秒,
# 同一天查完全表 (按屬 1,613 個、按種約 2,400 個請求) 沒有再被擋。
SOURCE_ECOF = "ECoF"
ECOF_HOST = "researcharchive.calacademy.org"
ECOF_URL = (
    "https://researcharchive.calacademy.org/research/ichthyology/catalog/fishcatget.asp"
    "?tbl=species&genus={genus}&species={species}"
)
ECOF_MIN_INTERVAL = (
    5.0  # 秒; 規定至少 2 秒。用 2.5 秒查到約 1,000 個請求時被擋過一次 (2026-12-13), 解除後放慢一倍
)
MAX_ECOF_REQUESTS = 9000  # 對照表約 6,700 個學名, 超過代表有東西不對
ECOF_NAME = re.compile(r"[A-Z][a-z]+ [a-z-]+")  # 只送二名法的學名 (亞種、cf.、sp. 不送)
# 正常的結果頁 (含查無) 一定有其中一句; 都沒有就是被擋或改版。前者是按種查, 後者是只給屬名的查詢
ECOF_MARKERS = ("Species related to", "Species in the genus")
# 只給屬名 (species 留空) 會回傳「現在歸在這個屬」的所有紀錄 (實測 Acanthurus: 132 筆, 現行名全在該屬);
# 原本描述在這個屬、後來移到別屬的紀錄不在裡面 (例: Acanthurus flavescens 現為 Zebrasoma flavescens)。
# 一個屬一個請求, 用來減少請求數: 有效名與「有效名所在的屬也查過」的異名可由屬頁判定, 其餘仍要按種查。
ECOF_GENUS_URL = (
    "https://researcharchive.calacademy.org/research/ichthyology/catalog/fishcatget.asp"
    "?tbl=species&genus={genus}&species="
)
ECOF_GENUS_NAME = re.compile(r"[A-Z][a-z]+")
ECOF_VALID, ECOF_SYNONYM = "Valid as", "Synonym of"  # 紀錄的處置 (其餘是不確定的處置)
# --- FishBase (整包 parquet): 科與有效名的第二順位 (使用者 2026-12-13 指定); 授權 CC BY-NC ---
# 用 Source Cooperative 上的版本 (每季更新)。HuggingFace 的 cboettig/fishbase 停在 v25.04 (那一版鸚哥魚
# 仍列 Scaridae), 不要用。要換版本只改 FISHBASE_VERSION; 版本寫進 about 工作表。
SOURCE_FISHBASE = "FishBase"
FISHBASE_VERSION = "v26.06"
FISHBASE_URL = (
    "https://s3.us-west-2.amazonaws.com/us-west-2.opendata.source.coop/cboettig/fishbase/fb/"
    "{version}/parquet/{table}.parquet"
)
# 各表只讀判讀要用的欄位
FISHBASE_TABLES: dict[str, tuple[str, ...]] = {
    "species": ("SpecCode", "Genus", "Species", "FamCode"),
    "families": ("FamCode", "Family"),
    "synonyms": ("SynGenus", "SynSpecies", "SpecCode", "Status"),
    "genera": ("GenName", "FamCode", "GenStatus"),
}
FISHBASE_ACCEPTED = frozenset({"accepted name", "provisionally accepted name"})
FISHBASE_MISAPPLIED = "misapplied name"
FISHBASE_VALID_GENUS = "valid"  # genera 表的 GenStatus
# --- 臺灣魚類資料庫 (中研院): 物種中文名的第一順位 (使用者 2026-12-13 指定, 並同意以慢速取得) ---
# 只讀「魚類名錄」的分頁清單 (每頁 25 筆, 約 142 頁), 不逐一開物種頁, 也不用 robots.txt 禁止的 /search/。
SOURCE_FISHDB = N_("臺灣魚類資料庫")
FISHDB_HOST = "fishdb.sinica.edu.tw"
FISHDB_URL = "https://fishdb.sinica.edu.tw/taxalist?page={page}"
FISHDB_MIN_INTERVAL = 11.0  # 秒; robots.txt 的 Crawl-delay 是 10
MAX_FISHDB_REQUESTS = 400  # 名錄約 142 頁, 超過代表有東西不對
FISHDB_RANK_SPECIES = "Species"
# 名錄的學名欄含命名者 (例「Clarias fuscus (Lacepède, 1803)」): 取開頭的二名法
FISHDB_SPECIES = re.compile(r"([A-Z][a-z]+ [a-z-]+)(?=\s|$)")
FISHDB_PARENT = re.compile(r"Family:([A-Z][a-z]+)\s+(\S+)")  # 例「Family:Clariidae 鬍鯰科」
# 這兩個來源要逐頁慢慢查 (ECoF 全表約 5 小時), 快取留久一點; 仍會過期, 理由同 CACHE_MAX_AGE_DAYS。
SLOW_SOURCE_MAX_AGE_DAYS = 90
# 同一個來源連續失敗這麼多次就停: 被擋時回的常是 200 加一頁說明, 不會是 403 / 429,
# 不停下來就會對一個已經在擋我們的網站把剩下幾千個名稱全部送完。
MAX_CONSECUTIVE_FAILURES = 5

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


# --- 報告用的文字 (N_ 標記, 寫檔時才 tr; 這些也是 changes / review 裡「原因」「差異類型」的唯一決定點) ---
COL_WHOLE_ROW = N_("（整列）")
SOURCE_OLD = N_("舊表")
SEP = N_("；")  # 多個理由之間的分隔
REASON_NAME_NORMALIZED = N_("學名正規化（去頭尾空白、特殊空白換成一般空白、多重空白壓成一個）")
REASON_DUP_DROPPED = N_("正規化後與另一列的學名重複，保留資訊較完整的一列，這一列捨棄")
REASON_DUP_KEPT = N_("正規化後與另一列的學名重複，這一列資訊較完整而保留")
REASON_STRIP = N_("去除前後空白或括號註記")
REASON_CN_FISHDB = N_("中文名依臺灣魚類資料庫")
REASON_CN_FISHDB_VALID = N_("異名：中文名取自有效名在臺灣魚類資料庫的中文名")
REASON_CN_FIXED = N_("用字更正")
REASON_CN_TAICOL = N_("名錄與舊表都沒有可用的中文名，採用 TaiCOL")
REASON_CN_CLEARED = N_("原值含私用區字元（壞字），其他來源都沒有，清空")
REASON_VALID_SYNONYM = N_("來源判定此學名是異名，填入有效名")
REASON_VALID_ACCEPTED = N_("來源判定此學名是有效名，有效名留空")
REASON_VALID_SELF = N_("有效名與學名相同，依舊表慣例留空")
REASON_FAMILY_SOURCE = N_("科依來源判定")
REASON_FAMILY_GENUS = N_("來源都沒有這個物種，科依屬表")
REASON_FAMILY_CN = N_("科中文名依科的中文名對照")
REASON_HABITAT_ECOF = N_("原本空白，填入 ECoF 的有效物種紀錄")
REASON_ROW_FIX = N_("逐列查證後指定")
REASON_ADDED_ACCEPTED = N_("新增：TaiCOL 的有效名，舊表沒有")
REASON_ADDED_SYNONYM = N_("新增：TaiCOL 的異名，舊表沒有（中文名取自其有效名）")
REASON_ADDED_FISHDB = N_("新增：臺灣魚類資料庫的物種，表裡沒有")
REASON_ADDED_NCBI = N_("新增列 - NCBI 異名")
SKIP_HOMONYM = N_("同名異物：此名稱同時是另一個有效名，不新增異名列")
SKIP_AMBIGUOUS = N_("此異名在 TaiCOL 對到多個不同的有效名，無法判定，不新增也不更新")
SKIP_DUP_ACCEPTED = N_("TaiCOL 有多個內容不同的同名有效名，無法判定，不新增也不更新")
SKIP_UNRESOLVED = N_("異名找不到對應的有效名列，不新增")
SKIP_UNTRUSTED = N_("TaiCOL 標為 invalid（可能是誤用名而不是真正的異名），不採用")
SKIP_GENUS_CONFLICT = N_("同一個屬名在 NCBI 對到多個科，不收錄進 genus 表")
SKIP_GENUS_NO_FAMILY = N_("NCBI 的這個屬沒有 family 階層的祖先，不收錄進 genus 表")
SKIP_NCBI_MISMATCH = N_("同一個 NCBI 物種對到的列，中文名或科不一致，不新增")
SKIP_NCBI_NO_CN = N_("同一個 NCBI 物種對到的列沒有中文名或科，不新增")
SKIP_NCBI_NOT_IN_TAICOL = N_("對到的列來源查無")
SKIP_NCBI_MULTI_NODE = N_("此名稱屬於多個 NCBI 物種，對到的內容不同，不新增")
SKIP_NCBI_FAMILY = N_("科與 NCBI 不同")
# review.csv 的差異類型: 每一類回答「這些列要看什麼」; current / other 兩欄的意思寫在 REVIEW_KINDS
DIFF_VALID_UNDECIDED = N_("有效名：ECoF、FishBase、WoRMS 都沒有判定，沿用原值")
DIFF_FAMILY_ECOF = N_("科：ECoF 與 FishBase 不同")
DIFF_FAMILY_UNDECIDED = N_("科：來源與屬表都沒有，沿用原值")
DIFF_GENUS_MINORITY = N_("科：同屬的有效名分屬多個科，這一列是少數（屬表取多數）")
DIFF_GENUS_SPLIT = N_("屬表：同屬的有效名分屬多個科，取多數")
DIFF_GENUS_NCBI = N_("屬表：ECoF／FishBase 都沒有這個屬，科依 NCBI")
DIFF_FAMILY_CN_MISSING = N_("科中文名：各來源都沒有")
DIFF_CN_OLD_VS_TAICOL = N_("中文名：舊表與 TaiCOL 不同（魚類名錄沒有這個物種），保留舊表")
# 各差異類型的 (current 欄的意思, other 欄的意思); 順序即 review.csv 的排序
REVIEW_KINDS: tuple[tuple[str, str, str], ...] = (
    (DIFF_FAMILY_ECOF, N_("輸出的科"), N_("ECoF 的科")),
    (DIFF_GENUS_MINORITY, N_("輸出的科"), N_("屬表的科")),
    (DIFF_FAMILY_UNDECIDED, N_("沿用的科"), ""),
    (DIFF_VALID_UNDECIDED, N_("沿用的有效名"), ""),
    (DIFF_CN_OLD_VS_TAICOL, N_("輸出的中文名"), N_("TaiCOL 的中文名")),
    (DIFF_FAMILY_CN_MISSING, "", ""),
    (DIFF_GENUS_SPLIT, N_("屬表的科"), ""),
    (DIFF_GENUS_NCBI, N_("屬表的科"), ""),
)
NOTE_FAMILY_CN_ROWS = N_("物種表 {rows} 列、屬表 {genera} 列")
DETAIL_NOT_FOUND = N_("查無")
DETAIL_NOT_EXACT = N_("沒有完全比對的紀錄")
DETAIL_NOT_FISH = N_("只有非魚類的紀錄")
DETAIL_INCONSISTENT = N_("同名多筆，有效名不一致")
DETAIL_STATUS = N_("狀態為 {status}")
DETAIL_NO_VALID = N_("是異名但沒有可用的有效名")
DETAIL_NOT_SENT = N_("名稱格式不送出查詢")
DETAIL_NOT_QUERIED = N_("沒有查詢（快取沒有）")
DETAIL_OFFLINE_MISSING = N_("沒有查詢（離線，快取沒有）")
DETAIL_MISAPPLIED = N_("只有誤用名（misapplied name）的紀錄")
NOTE_SOURCE_DETAIL = N_("{source}: {detail}")
KIND_TAICOL = N_("TaiCOL 名錄")
KIND_NCBI = N_("NCBI 分類")
# 屬表的科來自哪一步 (R3)
GENUS_FROM_SPECIES = N_("物種表的有效名列")
GENUS_FROM_FISHBASE = N_("FishBase 的屬")
GENUS_FROM_NCBI = N_("NCBI 的屬")
GENUS_FROM_LABEL = N_("屬表：{genus}（{source}）")
# 守門 (audit_output) 的問題描述
AUDIT_GENUS_MISMATCH = N_(
    "物種表與屬表的科不一致：{name} 是 {family}，屬表的 {genus} 是 {genus_family}"
)
AUDIT_FAMILY_CN_SPLIT = N_("同一個科有多個科中文名：{family}：{values}")
AUDIT_FORBIDDEN_CHAR = N_("中文含「鳚」、簡體魚字旁或私用區字元：{value}")
AUDIT_FAMILY_NOTE = N_("科名含括號註記：{family}")
AUDIT_FAMILY_CN_PLACEHOLDER = N_("科中文名含括號或問號（來源以拆字代替缺字）：{value}")

# 各步驟的內部代號 (統計鍵與來源對照用, 不給使用者看)
CN_FROM_FISHDB, CN_FROM_FISHDB_VALID = "fishdb", "fishdb_valid"
CN_FROM_OLD, CN_FROM_TAICOL, CN_FROM_NONE = "old", "taicol", "none"
CN_REASONS = {
    CN_FROM_FISHDB: REASON_CN_FISHDB,
    CN_FROM_FISHDB_VALID: REASON_CN_FISHDB_VALID,
    CN_FROM_OLD: REASON_CN_FIXED,  # 原值只會因為 R6 更正而改變
    CN_FROM_TAICOL: REASON_CN_TAICOL,
    CN_FROM_NONE: REASON_CN_CLEARED,
}
FAMILY_CN_FROM_FISHDB, FAMILY_CN_FROM_OLD, FAMILY_CN_FROM_TAICOL = "fishdb", "old", "taicol"
VALID_STAT_KEYS = {
    SOURCE_ECOF: "valid_src_ecof",
    SOURCE_FISHBASE: "valid_src_fishbase",
    SOURCE_WORMS: "valid_src_worms",
}
FAMILY_STAT_KEYS = {SOURCE_ECOF: "family_src_ecof", SOURCE_FISHBASE: "family_src_fishbase"}
GENUS_STAT_KEYS = {
    GENUS_FROM_SPECIES: "genus_src_species",
    GENUS_FROM_FISHBASE: "genus_src_fishbase",
    GENUS_FROM_NCBI: "genus_src_ncbi",
}
FAMILY_CN_STAT_KEYS = {
    FAMILY_CN_FROM_FISHDB: "family_cn_src_fishdb",
    FAMILY_CN_FROM_OLD: "family_cn_src_old",
    FAMILY_CN_FROM_TAICOL: "family_cn_src_taicol",
}

# summary.txt 的各行: (統計鍵, 說明); 順序即輸出順序
SUMMARY_LINES = (
    ("old_rows", N_("舊表列數：{count}")),
    ("kept_rows", N_("輸出的舊表列（全部保留，正規化後重複者除外）：{count}")),
    ("dup_dropped", N_("學名正規化後重複而捨棄的列：{count}")),
    ("name_normalized", N_("學名經過正規化的列：{count}")),
    ("whitespace_fixed", N_("科／有效名去除前後空白或括號註記：{count}")),
    ("added_accepted", N_("新增列 - TaiCOL 有效名：{count}")),
    ("added_synonym", N_("新增列 - TaiCOL 異名：{count}")),
    ("added_fishdb", N_("新增列 - 臺灣魚類資料庫：{count}")),
    ("added_ncbi", N_("新增列 - NCBI 異名：{count}")),
    ("ncbi_skipped", N_("NCBI 異名未新增（見 skipped.csv）：{count}")),
    ("ncbi_skipped_family", N_("  其中科與 NCBI 不同：{count}")),
    ("homonym_skipped", N_("同名異物而未新增（見 skipped.csv）：{count}")),
    ("untrusted_skipped", N_("TaiCOL 標為 invalid 而不採用（見 skipped.csv）：{count}")),
    ("ambiguous_skipped", N_("無法判定而未新增（見 skipped.csv）：{count}")),
    ("valid_src_ecof", N_("有效名依 ECoF 判定的列：{count}")),
    ("valid_src_fishbase", N_("有效名依 FishBase 判定的列：{count}")),
    ("valid_src_worms", N_("有效名依 WoRMS 判定的列：{count}")),
    ("valid_src_kept", N_("有效名沿用原值的列（三個來源都沒有判定；review.csv）：{count}")),
    ("valid_changed", N_("有效名有變動的列（含新增列）：{count}")),
    ("family_src_ecof", N_("科依 ECoF 的列：{count}")),
    ("family_src_fishbase", N_("科依 FishBase 的列：{count}")),
    ("family_src_genus", N_("科依屬表的列：{count}")),
    ("family_src_kept", N_("科沿用原值的列（review.csv）：{count}")),
    ("family_changed", N_("科有變動的列（含新增列）：{count}")),
    ("family_ecof_differs", N_("科與 ECoF 不同的列（review.csv）：{count}")),
    ("genus_minority_rows", N_("同屬多科時屬於少數的有效名列（review.csv）：{count}")),
    ("cn_src_fishdb", N_("中文名依臺灣魚類資料庫的列：{count}")),
    ("cn_src_fishdb_valid", N_("中文名依臺灣魚類資料庫（異名取有效名）的列：{count}")),
    ("cn_src_old", N_("中文名沿用原值的列：{count}")),
    ("cn_src_taicol", N_("中文名依 TaiCOL 的列：{count}")),
    ("cn_src_none", N_("沒有中文名的列：{count}")),
    ("cn_fixed", N_("中文名經過用字更正的列：{count}")),
    ("row_fixed", N_("逐列查證後指定的列（ROW_FIXES）：{count}")),
    ("family_cn_src_fishdb", N_("科中文名依臺灣魚類資料庫的科：{count}")),
    ("family_cn_src_old", N_("科中文名依舊表的科：{count}")),
    ("family_cn_src_taicol", N_("科中文名依 TaiCOL 的科：{count}")),
    ("family_cn_missing", N_("沒有科中文名的科（review.csv）：{count}")),
    ("family_cn_missing_rows", N_("  受影響的物種列：{count}")),
    ("family_cn_changed", N_("科中文名有變動的列（含新增列）：{count}")),
    ("habitat_filled", N_("棲地由 ECoF 補上的列：{count}")),
    ("distribution_filled", N_("分布由 ECoF 補上的列：{count}")),
    ("species_rows", N_("新表物種列數：{count}")),
    ("species_with_cn", N_("新表有物種中文名的列：{count}")),
    ("genus_rows", N_("屬表列數：{count}")),
    ("genus_src_species", N_("  科依物種表的屬：{count}")),
    ("genus_src_fishbase", N_("  科依 FishBase 的屬：{count}")),
    ("genus_src_ncbi", N_("  科依 NCBI 的屬（review.csv）：{count}")),
    ("genus_split", N_("  同屬多科而取多數的屬（review.csv）：{count}")),
    ("genus_with_family_cn", N_("屬表有科中文名的列：{count}")),
    ("genus_conflict", N_("屬名在 NCBI 對到多個科而不收錄：{count}")),
    ("genus_no_family", N_("屬在 NCBI 沒有 family 階層而不收錄：{count}")),
    ("review_rows", N_("待確認 (review.csv)：{count}")),
)

# --- ECoF 的實情 (summary 與 about 都要寫; 不可讓讀的人以為全表都對過 ECoF) ---
ECOF_COVERAGE = N_("ECoF：表內 {total} 個二名法學名中，已查到 {covered} 個（{dates} 取得）。")
ECOF_NOT_FETCHED = N_("這次沒有查詢 ECoF，只用既有快取。")
ECOF_FROM_GENUS = N_(
    "ECoF 的紀錄有 {count} 個學名取自屬頁（一個屬一個請求），其中 {synonyms} 個判定為異名、"
    "沒有逐一按種查詢確認。"
)
ECOF_FETCHED = N_("這次有查詢 ECoF（--fetch-ecof）。")
ECOF_STOPPED = N_("ECoF 查詢已停止，保留已查到的結果，其餘照常完成：{error}")
FAMILY_MODE_ECOF = N_("科：每個二名法學名都有 ECoF 快取，科以 ECoF 為第一順位。")
FAMILY_MODE_FISHBASE = N_(
    "科：ECoF 覆蓋不完整，為了全表一致，科一律從 FishBase 起算（ECoF 只用在有效名與棲地分布）；"
    "ECoF 已知而與輸出不同的列在 review.csv。"
)
NEED_PYARROW = N_(
    "讀 FishBase 的 parquet 需要 pyarrow，它不在一般相依裡。請在 app/ 執行："
    "uv run --group ref python scripts/update_ref.py"
)
# --- about 工作表各欄的說明 ---
ABOUT_VALID = N_(
    "依序：ECoF → {fishbase} → WoRMS（{worms} 取得）→ 沿用原值。"
    "有效名留空代表學名本身就是有效名。判定列數：ECoF {ecof}、FishBase {fb}、WoRMS {w}、"
    "沿用原值 {kept}（列在 review.csv）。"
)
ABOUT_FAMILY_ECOF = N_(
    "依序：ECoF → FishBase → 屬表 → 沿用原值。判定列數：ECoF {ecof}、FishBase {fb}、"
    "屬表 {genus}、沿用原值 {kept}。"
)
ABOUT_FAMILY_FISHBASE = N_(
    "ECoF 覆蓋不完整，為了全表一致，科一律從 FishBase 起算：FishBase → 屬表 → 沿用原值。"
    "判定列數：FishBase {fb}、屬表 {genus}、沿用原值 {kept}（ECoF {ecof}）。"
    "ECoF 已知而與輸出不同的 {differs} 列列在 review.csv。"
)
ABOUT_GENUS = N_(
    "屬表收錄 NCBI 的魚類屬（{ncbi}）。科依序：物種表同屬有效名列的多數 → FishBase 的屬 → NCBI。"
    "屬數：物種表 {species}、FishBase {fb}、NCBI {n}；同屬多科而取多數 {split}。"
)
ABOUT_FAMILY_CN = N_(
    "兩張表共用同一份對照。依序：臺灣魚類資料庫魚類名錄（{fishdb}）→ 舊表該科最常見的值 → "
    "{api} → 留空（不自行翻譯）。科數：名錄 {a}、舊表 {b}、TaiCOL {c}、沒有中文名 {missing}"
    "（物種表 {rows} 列）。"
)
ABOUT_CN = N_(
    "依序：魚類名錄（{fishdb}）→ 異名取有效名在名錄的中文名 → 舊表 → TaiCOL（{taicol}）→ 空白。"
    "含私用區字元的值視同沒有。列數：名錄 {a}、名錄（有效名）{b}、舊表 {c}、TaiCOL {d}、空白 {none}。"
)
ABOUT_FIXES = N_(
    "所有輸出的中文都經過用字更正：「鳚」統一為魚類名錄的「䲁」、簡體與日文字形換成繁體、"
    "{values} 筆逐一指定的錯字（scripts/update_ref.py 的 CN_VALUE_FIXES）。物種中文名更正 {rows} 列。"
)
ABOUT_HABITAT = N_("舊表有值的不動；空白的填入 ECoF 有效物種紀錄的值（棲地 {h} 列、分布 {d} 列）。")
ABOUT_ROWS = N_(
    "舊表 {kept} 列全部保留；新增 TaiCOL 有效名 {a} 列、TaiCOL 同模異名 {b} 列（{taicol}）、"
    "魚類名錄 {c} 列、NCBI 異名 {d} 列（{ncbi}）。"
)
ABOUT_LICENSE = N_(
    "FishBase 的資料以 CC BY-NC 授權（Froese & Pauly, FishBase）；TaiCOL 以 CC BY 4.0 授權。"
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
# 純函式: 用字更正 (R6)
# ---------------------------------------------------------------------------

# 同一個字的兩種寫法 (U+9CDA「鳚」與 U+4C81「䲁」): 魚類名錄全部用「䲁」, 舊表與 TaiCOL 的多數名稱用「鳚」。
# 使用者 2026-12-13 決定統一成與魚類名錄一致的「䲁」, 否則 Excel 的篩選與樞紐會把同一個科當成兩個; 要改只動這裡。
# 後面幾個是簡體字與日文字形 (舊表從簡體或日文網頁整理時留下的), 換成繁體。
# 套用到所有輸出的中文 (物種中文名、兩張表的科中文名), 不論來源。
CN_CHAR_FIXES: dict[str, tuple[str, str]] = {
    "鳚": ("䲁", N_("「鳚」統一為魚類名錄的「䲁」")),
    "鳗": ("鰻", N_("簡體字「鳗」改為繁體「鰻」")),
    "鲉": ("鮋", N_("簡體字「鲉」改為繁體「鮋」")),
    "鲃": ("䰾", N_("簡體字「鲃」改為繁體「䰾」（魚類名錄的寫法）")),
    # 下面兩個是 2026-12-13 試跑時 audit_output 在舊表找到的 (「短額鲆」「海神圓鳞鮋」)
    "鲆": ("鮃", N_("簡體字「鲆」改為繁體「鮃」")),
    "鳞": ("鱗", N_("簡體字「鳞」改為繁體「鱗」")),
    # 下面三個是 2026-12-13 連網產表時 audit_output 在 TaiCOL 的科中文名找到的
    # (Heptapteridae「鼬鲶科」、Lebiasinidae「鳉脂鯉科」、Rhombosoleidae「菱鲽科」)
    "鲶": ("鯰", N_("簡體字「鲶」改為繁體「鯰」")),
    "鳉": ("鱂", N_("簡體字「鳉」改為繁體「鱂」")),
    "鲽": ("鰈", N_("簡體字「鲽」改為繁體「鰈」")),
    "黒": ("黑", N_("日文字形「黒」改為「黑」")),
    # 下面六個是 2026-12-13 掃描產出的新表時找到的 (例「黄鯔」「緑斑韁鰕虎」「犬齒鋭齒鯙」
    # 「波戸岡無鰭蛇鰻」「鈍頬黄魴鮄」「黑帯黄魴鮄」)
    "黄": ("黃", N_("大陸與日文字形「黄」改為「黃」")),
    "緑": ("綠", N_("日文字形「緑」改為「綠」")),
    "鋭": ("銳", N_("日文字形「鋭」改為「銳」")),
    "戸": ("戶", N_("日文字形「戸」改為「戶」")),
    "頬": ("頰", N_("日文字形「頬」改為「頰」")),
    "帯": ("帶", N_("日文字形「帯」改為「帶」")),
}
REASON_TYPO_SHI = N_("人名後的「氏」誤作「式」")
# 明確的錯字: 整個值相同才更正 (不做模糊規則)。鍵是套用 CN_CHAR_FIXES 之後的寫法。
# 魚類名錄自己也有部分錯字 (例「英式裸胸鯙」), 所以名錄的值同樣經過這份清單。
CN_VALUE_FIXES: dict[str, tuple[str, str]] = {
    "英式裸胸鯙": ("英氏裸胸鯙", REASON_TYPO_SHI),
    "蒙式角鯊": ("蒙氏角鯊", REASON_TYPO_SHI),
    "薩式角鯊": ("薩氏角鯊", REASON_TYPO_SHI),
    "雙帶范式塘鱧": ("雙帶范氏塘鱧", REASON_TYPO_SHI),
    "無斑范式塘鱧": ("無斑范氏塘鱧", REASON_TYPO_SHI),
    "長鰭范式塘鱧": ("長鰭范氏塘鱧", REASON_TYPO_SHI),
    "石壁范式塘鱧": ("石壁范氏塘鱧", REASON_TYPO_SHI),
    "沃德范式塘鱧": ("沃德范氏塘鱧", REASON_TYPO_SHI),
    "裸頸班點鰕虎": ("裸頸斑點鰕虎", N_("「斑」誤作「班」")),
    "中間巨齒天鯛": ("中間巨齒天竺鯛", N_("漏了「竺」")),
    "蜥科": ("蜥䲗科", N_("TaiCOL 的主要名稱掉了「䲗」（其別名欄是「蜥䲗科」）")),
    "黏皮輜鰕虎": ("黏皮鯔鰕虎", N_("「鯔」誤作「輜」")),
    "臺灣石魚賓": ("臺灣石𩼧", N_("「𩼧」被拆成「魚賓」兩個字")),
    # 下面兩個是 2026-12-13 連網產表時在 TaiCOL 的科中文名找到的 (Danionidae、Sundadanionidae)。
    # 後者 TaiCOL 把階層是科的 Sundadanionidae 寫成「亞科」, 照錄不改 (不自行替科命名)。
    "(魚丹)科": ("鿕科", N_("TaiCOL 的主要名稱以拆開的兩個字代替「鿕」（其別名欄是「鿕科」）")),
    "巽他(魚丹)亞科": (
        "巽他鿕亞科",
        N_("TaiCOL 的主要名稱以拆開的兩個字代替「鿕」（其別名欄是「巽他鿕亞科」）"),
    ),
}
# 輸出的中文不可以有的字: 「鳚」(見 CN_CHAR_FIXES)、簡體的魚字旁 (U+9C7C-U+9CE3, 繁體的魚字旁在
# U+9B5A-U+9C7B)、私用區 (壞字)。由 audit_output 檢查。
CN_FORBIDDEN = re.compile(r"[\u9c7c-\u9ce3\ue000-\uf8ff]")
# 「在 GB2312 而不在 Big5」的字多半是簡體或大陸字形 (例「黄」U+9EC4、「鳗」): audit_output 一併擋下,
# 不必等到逐字加進 CN_FORBIDDEN。下面是確認過的正字 (寫成跳脫碼: U+816D 腭、U+8770 蝰):
# 「腭」是「顎」的異體, 魚類名錄用於「光腭鱸」; 「蝰」用於「蝰魚」, Big5 沒有這個字。
# 日文字形 (例「緑」) 不在 GB2312, 這個規則偵測不到, 只能靠 CN_CHAR_FIXES 逐字列出。
CN_ALLOWED_NON_BIG5 = frozenset({chr(0x816D), chr(0x8770)})


@cache
def is_mainland_form(char: str) -> bool:
    """這個字是不是「在 GB2312 而不在 Big5」(多半是簡體或大陸字形); 確認過的正字除外"""
    if ord(char) < 0x3400 or char in CN_ALLOWED_NON_BIG5:
        return False
    try:
        char.encode("cp950")
    except UnicodeEncodeError:
        pass
    else:
        return False
    try:
        char.encode("gb2312")
    except UnicodeEncodeError:
        return False
    return True


# 科中文名不可以有的字元: 來源缺字時會用括號拆字 (TaiCOL 的「(魚丹)科」) 或問號代替。
# 物種中文名不查這一項: 舊表用「(似)」標記 cf. 的鑑定 (例「點斑鱷牛尾魚 (似)」)。
# (全形括號與全形問號寫成跳脫碼: i18n 稽核把含全形字元的字面值當成要翻譯的中文)
FAMILY_CN_PLACEHOLDER = re.compile(r"[()\uff08\uff09?\uff1f]")
# 科名後的括號註記 (NCBI 的「Cepolidae (in: ray-finned fishes)」): 科名只能是學名本身
FAMILY_NOTE = re.compile(r"\s*\([^)]*\)")


@dataclass(frozen=True)
class Fixed:
    """一個中文值經過 R6 更正的結果; keys 是用到的更正條目 (CN_CHAR_FIXES 或 CN_VALUE_FIXES 的鍵)"""

    text: str
    keys: tuple[str, ...] = ()


class CnFixer:
    """R6 用字更正的唯一入口, 並記錄每一筆更正條目命中幾次 (找出沒有用的死條目)

    命中的定義: 某一列在某個來源的值 (不論最後有沒有被選用) 含有這個條目。
    這樣「名錄與 TaiCOL 都有同一個錯字、輸出取名錄的值」時, TaiCOL 的條目也算有用;
    死條目代表任何來源都已經沒有這個錯字, 可以從清單刪掉。
    """

    def __init__(
        self,
        chars: Mapping[str, tuple[str, str]] = CN_CHAR_FIXES,
        values: Mapping[str, tuple[str, str]] = CN_VALUE_FIXES,
    ) -> None:
        self.chars = chars
        self.values = values
        self.used: Counter[str] = Counter()

    def fix(self, text: str) -> Fixed:
        value = text.strip()
        keys: list[str] = []
        for char, (new, _reason) in self.chars.items():
            if char in value:
                value = value.replace(char, new)
                keys.append(char)
        if value in self.values:
            keys.append(value)
            value = self.values[value][0]
        self.used.update(keys)
        return Fixed(value, tuple(keys))

    def reasons(self, fixed: Fixed) -> str:
        """更正的理由 (給 changes.csv; 已 tr)"""
        table = {**self.chars, **self.values}
        return tr(SEP).join(tr(table[key][1]) for key in fixed.keys)

    def dead_entries(self) -> list[str]:
        return [key for key in [*self.chars, *self.values] if not self.used[key]]


def usable_cn(fixed: Fixed) -> bool:
    """更正後的值能不能用: 空白與含私用區字元 (壞字) 的值視同沒有。超出 BMP 的字 (例「𩼧」) 是正確的字。"""
    return bool(fixed.text) and not has_private_use(fixed.text)


def clean_family(name: str) -> str:
    """科名去掉括號註記與多餘空白 (例「Cepolidae (in: ray-finned fishes)」→「Cepolidae」)"""
    return normalize_name(FAMILY_NOTE.sub("", name))


# ---------------------------------------------------------------------------
# 純函式: 各來源的判讀 (ECoF、FishBase、臺灣魚類資料庫)
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class Verdict:
    """一個來源對一個學名的判定

    status 是 VERDICT_ACCEPTED (被接受的名稱)、VERDICT_SYNONYM (異名, valid_name 是有效名) 或
    VERDICT_NONE (查無或無法判定; note 寫原因)。source / date 是判定所依的來源與取得日期 (FishBase 是版本)。
    family 是這個學名所指的有效物種現在所屬的科 (ECoF、FishBase 才有; 其他來源是空字串)。
    """

    status: str
    valid_name: str = ""
    source: str = ""
    date: str = ""
    note: str = ""
    family: str = ""


@dataclass(frozen=True)
class FishdbEntry:
    """臺灣魚類資料庫魚類名錄的一個物種 (cn 是名錄的原值, 還沒經過 R6)"""

    cn: str
    family: str
    family_cn: str


@dataclass(frozen=True)
class FishBaseIndex:
    """FishBase 的查詢表 (由 build_fishbase_index 建立)

    synonyms: 學名 (SynGenus + SynSpecies) → {(狀態小寫, SpecCode)}
    species: SpecCode → (有效學名, 科)
    genera: 有效屬名 → 科 (同名對到多個科的屬不收)
    """

    synonyms: Mapping[str, frozenset[tuple[str, int]]]
    species: Mapping[int, tuple[str, str]]
    genera: Mapping[str, str]
    version: str = FISHBASE_VERSION


def _text(value: Any) -> str:
    """parquet / DataFrame 的儲存格 → 字串 (None 與 NaN 是空字串)"""
    if value is None or (isinstance(value, float) and value != value):
        return ""
    return normalize_name(str(value))


def _code(value: Any) -> int | None:
    text = _text(value)
    try:
        return int(float(text)) if text else None
    except ValueError:
        return None


def build_fishbase_index(
    species: Iterable[Mapping[str, Any]],
    families: Iterable[Mapping[str, Any]],
    synonyms: Iterable[Mapping[str, Any]],
    genera: Iterable[Mapping[str, Any]],
    version: str = FISHBASE_VERSION,
) -> FishBaseIndex:
    """由 FishBase 四張表的列建立查詢表 (欄名同 parquet: SpecCode、Genus、Species、FamCode、Family、
    SynGenus、SynSpecies、Status、GenName、GenStatus)

    synonyms 表的 SpecCode <= 0 (沒有對到物種) 的列不收; genera 表只收 GenStatus 是 valid 的屬。
    """
    family_of: dict[int, str] = {}
    for row in families:
        code, name = _code(row.get("FamCode")), _text(row.get("Family"))
        if code is not None and name:
            family_of[code] = name
    species_map: dict[int, tuple[str, str]] = {}
    for row in species:
        code = _code(row.get("SpecCode"))
        name = normalize_name(f"{_text(row.get('Genus'))} {_text(row.get('Species'))}")
        if code is not None and SPECIES_NAME.fullmatch(name):
            species_map[code] = (name, family_of.get(_code(row.get("FamCode")) or -1, ""))
    found: dict[str, set[tuple[str, int]]] = defaultdict(set)
    for row in synonyms:
        code = _code(row.get("SpecCode"))
        genus, epithet = _text(row.get("SynGenus")), _text(row.get("SynSpecies"))
        if code is None or code <= 0 or not genus or not epithet:
            continue
        found[f"{genus} {epithet}"].add((_text(row.get("Status")).lower(), code))
    genus_families: dict[str, set[str]] = defaultdict(set)
    for row in genera:
        if _text(row.get("GenStatus")).lower() != FISHBASE_VALID_GENUS:
            continue
        family = family_of.get(_code(row.get("FamCode")) or -1, "")
        if family and _text(row.get("GenName")):
            genus_families[_text(row.get("GenName"))].add(family)
    return FishBaseIndex(
        {name: frozenset(hits) for name, hits in found.items()},
        species_map,
        {genus: next(iter(fams)) for genus, fams in genus_families.items() if len(fams) == 1},
        version,
    )


def interpret_fishbase(name: str, index: FishBaseIndex) -> Verdict:
    """FishBase 對一個學名的判定 (R1 第 2 步、R2 第 2 步)

    synonyms 表以「SynGenus SynSpecies」比對 name:
        - 狀態是 accepted name / provisionally accepted name 且只對到一個物種 → 有效名。
        - 否則, 狀態不是 misapplied name 的紀錄只對到一個物種 → 異名, 有效名是該物種的「Genus Species」。
        - 對到多個物種、只有 misapplied name、或查無 → 沒有判定。
    family 是對到的物種的科 (species 表的 FamCode)。
    """
    source, version = SOURCE_FISHBASE, index.version
    hits = index.synonyms.get(name)
    if not hits:
        return Verdict(VERDICT_NONE, source=source, note=_detail_note(source, tr(DETAIL_NOT_FOUND)))
    accepted = {code for status, code in hits if status in FISHBASE_ACCEPTED}
    if len(accepted) == 1:
        code, status = accepted.pop(), VERDICT_ACCEPTED
    elif accepted:
        return Verdict(
            VERDICT_NONE, source=source, note=_detail_note(source, tr(DETAIL_INCONSISTENT))
        )
    else:
        codes = {code for status, code in hits if status != FISHBASE_MISAPPLIED}
        if len(codes) != 1:
            detail = DETAIL_INCONSISTENT if codes else DETAIL_MISAPPLIED
            return Verdict(VERDICT_NONE, source=source, note=_detail_note(source, tr(detail)))
        code, status = codes.pop(), VERDICT_SYNONYM
    if code not in index.species:
        return Verdict(VERDICT_NONE, source=source, note=_detail_note(source, tr(DETAIL_NO_VALID)))
    valid, family = index.species[code]
    if status == VERDICT_ACCEPTED or valid == name:
        return Verdict(VERDICT_ACCEPTED, "", source, version, family=family)
    return Verdict(VERDICT_SYNONYM, valid, source, version, family=family)


def interpret_ecof(name: str, records: list[dict[str, str]], fetched: str = "") -> Verdict:
    """ECoF 對一個學名的判定 (R1 第 1 步; family 供 R2 第 1 步)

    - 有紀錄是「Valid as N」(current 等於 name) → 有效名。
    - 否則取原始組合等於 name 的紀錄 (genus + epithet): 處置唯一、且是「Valid as X」或「Synonym of X」
      → 異名, 有效名 X。X 必須是二名法 (例: Apolemichthys armitagei 的 current 只有屬名, 是雜交種之類的
      特殊處置, 不採用)。
    - Uncertain as、Uncertain.、Unknown. 等不確定的處置、同名多筆而處置不同、查無 → 沒有判定。
    """
    source = SOURCE_ECOF

    def none(detail: str) -> Verdict:
        return Verdict(VERDICT_NONE, source=source, date=fetched, note=_detail_note(source, detail))

    if not records:
        return none(tr(DETAIL_NOT_FOUND))
    valid_self = [r for r in records if r.get("status") == ECOF_VALID and r.get("current") == name]
    if valid_self:
        families = {r.get("family", "") for r in valid_self}
        family = families.pop() if len(families) == 1 else ""
        return Verdict(VERDICT_ACCEPTED, "", source, fetched, family=family)
    original = [r for r in records if f"{r.get('genus', '')} {r.get('epithet', '')}" == name]
    if not original:
        return none(tr(DETAIL_NOT_EXACT))
    outcomes = {(r.get("status", ""), r.get("current", "")) for r in original}
    if len(outcomes) > 1:
        return none(tr(DETAIL_INCONSISTENT))
    ((status, current),) = outcomes
    if status not in (ECOF_VALID, ECOF_SYNONYM):
        return none(tr(DETAIL_STATUS, status=status or "(null)"))
    if not ECOF_NAME.fullmatch(current):
        return none(tr(DETAIL_NO_VALID))
    families = {r.get("family", "") for r in original}
    family = families.pop() if len(families) == 1 else ""
    if current == name:
        return Verdict(VERDICT_ACCEPTED, "", source, fetched, family=family)
    return Verdict(VERDICT_SYNONYM, current, source, fetched, family=family)


def ecof_valid_record(
    species: str, entries: Iterable[tuple[str, list[dict[str, str]]]]
) -> tuple[dict[str, str], str] | None:
    """有效物種 species 在 ECoF 的「Valid as species」紀錄與其取得日期 (R7 的棲地與分布); 沒有就回傳 None

    entries 是各查詢名稱的 (取得日期, 紀錄): 查有效名會帶回它的紀錄, 查異名通常只帶回異名本身的紀錄。
    """
    for fetched, records in entries:
        for record in records:
            if record.get("status") == ECOF_VALID and record.get("current") == species:
                return record, fetched
    return None


def build_fishdb_index(
    rows: Iterable[Mapping[str, str]],
) -> tuple[dict[str, FishdbEntry], dict[str, str]]:
    """臺灣魚類資料庫的名錄列 → (學名 → FishdbEntry, 科 → 科中文名)

    學名取 name 欄開頭的二名法 (去掉命名者與年份, 例「Clarias fuscus (Lacepède, 1803)」→「Clarias fuscus」);
    只收階層是 Species 的列。科與科中文名由 parent 欄解析 (例「Family:Clariidae 鬍鯰科」)。
    同一個學名出現多次而中文名不同時, 該學名不收 (無法判定); 同一個科有多個中文名時取最多的。
    """
    entries: dict[str, FishdbEntry] = {}
    conflicts: set[str] = set()
    family_cns: dict[str, Counter[str]] = defaultdict(Counter)
    for row in rows:
        if row.get("rank") != FISHDB_RANK_SPECIES:
            continue
        match = FISHDB_SPECIES.match(normalize_name(row.get("name", "")))
        if not match:
            continue
        parent = FISHDB_PARENT.fullmatch(normalize_name(row.get("parent", "")))
        family, family_cn = (parent.group(1), parent.group(2)) if parent else ("", "")
        if family and family_cn:
            family_cns[family][family_cn] += 1
        name, entry = (
            match.group(1),
            FishdbEntry(normalize_name(row.get("cn", "")), family, family_cn),
        )
        if name in entries and entries[name].cn != entry.cn:
            conflicts.add(name)
        entries.setdefault(name, entry)
    for name in conflicts:
        del entries[name]
    family_map = {
        family: sorted(counts.items(), key=lambda item: (-item[1], item[0]))[0][0]
        for family, counts in family_cns.items()
    }
    return entries, family_map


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
    """review.csv 的一筆: 需要人確認、而程式沒有自動改的項目

    kind 是 DIFF_* 常數 (寫檔時才 tr), 也是「該看哪些列」的分類; current / other 是這一列目前的值與
    另一個來源的值 (依分類而定, 見 REVIEW_KINDS)。
    """

    kind: str
    name: str
    current: str = ""
    other: str = ""
    note: str = ""


@dataclass(frozen=True)
class NcbiNode:
    """NCBI 的一個魚類物種 / 亞種節點與它的所有名稱 (名稱, 名稱類別)"""

    taxid: int
    names: tuple[tuple[str, str], ...]
    family: str = ""  # 沿 lineage 找到的 family 名稱; 找不到是空字串


@dataclass(frozen=True)
class SourceLabels:
    """寫進 changes.csv「來源」欄的各來源名稱 (含版本或取得日期); build_reference 依實際資料填入"""

    taicol: str = "TaiCOL"
    taicol_family: str = "TaiCOL API"
    fishdb: str = "fishdb"
    ncbi: str = "NCBI"


@dataclass
class Sources:
    """merge_reference 的輸入 (都已讀進記憶體, 或包成查詢函式; merge_reference 本身不讀檔、不連網)

    ecof_for: 學名清單 → {學名: (取得日期, ECoF 紀錄)}; 只回傳查過的名稱 (沒查過的不在結果裡)。
    worms_for: 學名清單 → {學名: WoRMS 的 Verdict}; 只對 ECoF 與 FishBase 都沒有判定的名稱呼叫。
    taicol_family_cn_for: 科清單 → {科: TaiCOL 的科中文名}; 只對名錄與舊表都沒有中文名的科呼叫。
    ncbi_genera: build_genus_rows 的結果 (屬表的收錄範圍與 R3 第 3 步的科)。
    None / 空的來源代表不使用 (該步驟沒有判定)。
    """

    lookup: Lookup = field(default_factory=Lookup)
    fishdb: Mapping[str, FishdbEntry] = field(default_factory=dict)
    fishdb_family_cn: Mapping[str, str] = field(default_factory=dict)
    ecof_for: Callable[[list[str]], Mapping[str, tuple[str, list[dict[str, str]]]]] | None = None
    fishbase: FishBaseIndex | None = None
    worms_for: Callable[[list[str]], Mapping[str, Verdict]] | None = None
    taicol_family_cn_for: Callable[[list[str]], Mapping[str, str]] | None = None
    ncbi_nodes: Iterable[NcbiNode] = ()
    ncbi_genera: list[dict[str, str]] = field(default_factory=list)
    labels: SourceLabels = field(default_factory=SourceLabels)


@dataclass(frozen=True)
class NameVerdicts:
    """一個學名在各來源的判定與 R1 選中的結果 (chosen 是第一個有判定的來源; 都沒有是 VERDICT_NONE)"""

    ecof: Verdict
    fishbase: Verdict
    chosen: Verdict


@dataclass(frozen=True)
class FamilyMode:
    """科的第一順位 (R2 / R3): 表內每一個二名法學名都有 ECoF 快取時才是 ECoF, 否則全表從 FishBase 起算"""

    ecof_first: bool
    binomials: int  # 表內二名法學名數
    covered: int  # 其中有 ECoF 快取的


def choose_family_mode(names: Iterable[str], ecof_names: Iterable[str]) -> FamilyMode:
    """科以 ECoF 或 FishBase 為第一順位的唯一決定點

    逐列「ECoF 有就用 ECoF」會讓字母序前段的屬照 ECoF 分科、後段照 FishBase 分科, 同一群魚在同一張表
    被分到兩個科 (兩者的差異是成批的, 例 Oxudercidae 對 Gobiidae), 所以科要全表一致: ECoF 覆蓋完整
    才用 ECoF。有效名是逐列的事, 不受此限 (見 decide_valid_names)。
    """
    binomials = {name for name in names if ECOF_NAME.fullmatch(name)}
    covered = binomials & set(ecof_names)
    return FamilyMode(bool(binomials) and covered == binomials, len(binomials), len(covered))


def primary_family(verdicts: NameVerdicts, mode: FamilyMode) -> tuple[str, str]:
    """R2 第 1、2 步: (科, 來源); 都沒有是 ("", "")

    ECoF 為第一順位時, 用 R1 選中的 ECoF 紀錄的科 (異名紀錄的科也是現行的科; 亞科不用);
    其次是 FishBase 對到的有效物種的科。
    """
    if mode.ecof_first and verdicts.ecof.status != VERDICT_NONE and verdicts.ecof.family:
        return verdicts.ecof.family, SOURCE_ECOF
    if verdicts.fishbase.status != VERDICT_NONE and verdicts.fishbase.family:
        return verdicts.fishbase.family, SOURCE_FISHBASE
    return "", ""


def family_votes(
    rows: Iterable[Mapping[str, str]], primary: Mapping[str, tuple[str, str]]
) -> dict[str, Counter[str]]:
    """R3 第 1 步的票: 屬 → 物種表裡這個屬的有效名列 (Valid_name 空白) 經 R2 第 1、2 步得到的科的列數"""
    votes: dict[str, Counter[str]] = defaultdict(Counter)
    for row in rows:
        family = primary.get(row["Scientific_name"], ("", ""))[0]
        if family and not row["Valid_name"]:
            votes[row["Scientific_name"].split(" ")[0]][family] += 1
    return votes


@dataclass
class GenusTable:
    """R3 的屬表 (Family_cn 由 R4 填入)"""

    rows: list[dict[str, str]]
    source_of: dict[str, str]  # 屬 → GENUS_FROM_* (屬表的科來自哪一步)
    split: dict[str, Counter[str]]  # 同屬的有效名列分屬多個科: 屬 → 各科的列數


def build_genus_table(
    ncbi_genera: Iterable[Mapping[str, str]],
    votes: Mapping[str, Counter[str]],
    fishbase_genera: Mapping[str, str],
) -> GenusTable:
    """R3: 收錄範圍是 NCBI 的魚類屬 (ncbi_genera); 科依序取

    1. 物種表裡這個屬的有效名列經 R2 第 1、2 步得到的科 (votes); 同屬有多個科時取多數
       (同數時取字母序在前的), 記在 split。
    2. FishBase 的 genera 表。
    3. NCBI。
    科名一律去掉括號註記 (clean_family)。
    """
    rows: list[dict[str, str]] = []
    source_of: dict[str, str] = {}
    split: dict[str, Counter[str]] = {}
    for item in sorted(ncbi_genera, key=lambda r: r["Genus"]):
        genus = item["Genus"]
        counts = votes.get(genus)
        if counts:
            family = sorted(counts.items(), key=lambda kv: (-kv[1], kv[0]))[0][0]
            source_of[genus] = GENUS_FROM_SPECIES
            if len(counts) > 1:
                split[genus] = counts
        elif genus in fishbase_genera:
            family, source_of[genus] = fishbase_genera[genus], GENUS_FROM_FISHBASE
        else:
            family, source_of[genus] = item["Family"], GENUS_FROM_NCBI
        rows.append({"Genus": genus, "Family": clean_family(family), "Family_cn": ""})
    return GenusTable(rows, source_of, split)


@dataclass
class FamilyCn:
    """R4 的科中文名對照 (兩張表共用)"""

    names: dict[str, str]  # 科 → 科中文名 (已經過 R6)
    source_of: dict[str, str]  # 科 → 來源 (FAMILY_CN_FROM_*)
    missing: list[str]  # 都沒有中文名的科


def build_family_cn(
    families: Iterable[str],
    fishdb_family_cn: Mapping[str, str],
    old_family_cn: Mapping[str, Counter[str]],
    taicol_for: Callable[[list[str]], Mapping[str, str]] | None,
    fixer: CnFixer,
) -> FamilyCn:
    """R4: 科 → 科中文名, 依序取魚類名錄的 parent 欄、舊表該科最常見的科中文名、TaiCOL API

    都沒有的科留空 (missing), 不自行翻譯或編造。每個來源的值都先經過 R6; 空白與含私用區字元的值視同沒有。
    TaiCOL 只查前兩步都沒有、且科名格式正確 (FAMILY_NAME) 的科。
    """
    names: dict[str, str] = {}
    source_of: dict[str, str] = {}
    pending: list[str] = []
    for family in sorted(set(families)):
        if not family:
            continue
        fixed = fixer.fix(fishdb_family_cn.get(family, ""))
        if usable_cn(fixed):
            names[family], source_of[family] = fixed.text, FAMILY_CN_FROM_FISHDB
            continue
        counts: Counter[str] = Counter()
        for value, count in old_family_cn.get(family, Counter()).items():
            fixed = fixer.fix(value)
            if usable_cn(fixed):
                counts[fixed.text] += count
        if counts:
            names[family] = sorted(counts.items(), key=lambda kv: (-kv[1], kv[0]))[0][0]
            source_of[family] = FAMILY_CN_FROM_OLD
            continue
        pending.append(family)
    sendable = [family for family in pending if FAMILY_NAME.fullmatch(family)]
    taicol = taicol_for(sendable) if taicol_for and sendable else {}
    missing: list[str] = []
    for family in pending:
        fixed = fixer.fix(taicol.get(family, ""))
        if usable_cn(fixed):
            names[family], source_of[family] = fixed.text, FAMILY_CN_FROM_TAICOL
        else:
            missing.append(family)
    return FamilyCn(names, source_of, missing)


def resolve_species_cn(
    name: str,
    valid_name: str,
    base_cn: str,
    fishdb: Mapping[str, FishdbEntry],
    taicol_cn: str,
    fixer: CnFixer,
) -> tuple[Fixed, str]:
    """R5: (更正後的中文名, 來源 CN_FROM_*); 都沒有是 (Fixed(""), CN_FROM_NONE)

    依序: 魚類名錄以學名完全比對 → 學名是異名且有效名在名錄 → 這一列原本的值 (舊表) → TaiCOL。
    每個來源的值都先經過 R6; 空白與含私用區字元的值視同沒有, 往下一個來源。
    """
    candidates = [
        (fishdb[name].cn if name in fishdb else "", CN_FROM_FISHDB),
        (
            fishdb[valid_name].cn
            if valid_name and valid_name != name and valid_name in fishdb
            else "",
            CN_FROM_FISHDB_VALID,
        ),
        (base_cn, CN_FROM_OLD),
        (taicol_cn, CN_FROM_TAICOL),
    ]
    chosen: tuple[Fixed, str] | None = None
    for value, step in candidates:
        fixed = fixer.fix(value)  # 每個來源都更正一次: 命中計數見 CnFixer
        if chosen is None and usable_cn(fixed):
            chosen = (fixed, step)
    return chosen or (Fixed(""), CN_FROM_NONE)


def audit_output(
    rows: Iterable[Mapping[str, str]],
    genus_rows: Iterable[Mapping[str, str]],
    exempt: set[str],
) -> list[str]:
    """輸出前的守門 (已 tr 的問題描述; 空清單代表通過)

    - 物種表每一列有效名 (Valid_name 空白) 的科, 必須等於屬表中同屬的科 (exempt: R3 第 1 步取多數時
      被否決的少數列, 已列入 review.csv)。
    - 同一個科在兩張表只有一個科中文名。
    - 中文不可含「鳚」、簡體魚字旁、私用區字元 (CN_FORBIDDEN), 也不可含其他簡體或大陸字形
      (is_mainland_form); 科名不可有括號註記;
      科中文名不可有括號或問號 (FAMILY_CN_PLACEHOLDER)。
    """
    rows, genus_rows = list(rows), list(genus_rows)
    problems: list[str] = []
    genus_family = {g["Genus"]: g["Family"] for g in genus_rows}
    for row in rows:
        name = row["Scientific_name"]
        genus = name.split(" ")[0]
        if row["Valid_name"] or name in exempt or genus not in genus_family:
            continue
        if row["Family"] != genus_family[genus]:
            problems.append(
                tr(
                    AUDIT_GENUS_MISMATCH,
                    name=name,
                    family=row["Family"],
                    genus=genus,
                    genus_family=genus_family[genus],
                )
            )
    family_cns: dict[str, set[str]] = defaultdict(set)
    for item in [*rows, *genus_rows]:
        family_cns[item["Family"]].add(item["Family_cn"])
        if "(" in item["Family"] or ")" in item["Family"]:
            problems.append(tr(AUDIT_FAMILY_NOTE, family=item["Family"]))
        if FAMILY_CN_PLACEHOLDER.search(item["Family_cn"]):
            problems.append(tr(AUDIT_FAMILY_CN_PLACEHOLDER, value=item["Family_cn"]))
        for column in ("Family_cn", "Scientific_name_cn"):
            value = item.get(column, "")
            if value and (CN_FORBIDDEN.search(value) or any(map(is_mainland_form, value))):
                problems.append(tr(AUDIT_FORBIDDEN_CHAR, value=visible(value)))
    for family, values in sorted(family_cns.items()):
        if len(values) > 1:
            problems.append(
                tr(AUDIT_FAMILY_CN_SPLIT, family=family, values=" / ".join(sorted(values)))
            )
    return problems


# ---------------------------------------------------------------------------
# R9 逐列查證更正
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class RowFix:
    """R9 的一筆: 逐一查過來源後, 對某個學名指定的值; None = 這一欄照規則的結果, 不動

    valid_name 是空字串表示「本身就是有效名」(照表的慣例留空); cn 是空字串表示「沒有可靠的中文名, 留空白」。
    source 寫查到的出處 (N_() 標記, 寫進 changes.csv 時才 tr)。
    """

    valid_name: str | None = None
    cn: str | None = None
    source: str = ""


# 什麼時候用: R1-R7 的規則得不出正確結果、而且逐筆查過來源的列 (不是用來繞過來源順序)。
# 2026-12-13 使用者請我們上網逐一確認 23 個學名 (ECoF 網頁、FishBase v26.06、WoRMS、TaiCOL API、魚類名錄快取);
# 下列是其中依使用者的來源順序 (有效名 ECoF 優先) 該改、而規則沒有得出的 6 筆, 加上使用者看過查證結果後決定的 2 筆
# (Tetrodon ocellatus、Malthopsis jordani)。規則得不出的原因:
# 三名法的亞種按種小名查不到自己的 ECoF 紀錄; ECoF 同名多筆時規則保守地判為沒有判定;
# 中文名沿用舊表, 而舊表是照當時填的 (已不成立的) 有效名取的。
ROW_FIXES: dict[str, RowFix] = {
    "Anguilla bicolor pacifica": RowFix(
        valid_name="Anguilla pacifica",
        source=N_(
            "ECoF 的現況是 Valid as Anguilla pacifica Schmidt 1928；FishBase 與 WoRMS 併入 A. bicolor"
        ),
    ),
    "Jaydia carinatus": RowFix(
        valid_name="Jaydia carinata",
        source=N_(
            "ECoF 的現況是 Valid as Jaydia carinata（Cuvier 1828）；TaiCOL 與魚類名錄相同，種小名配合屬名的性別"
        ),
    ),
    "Acrossocheilus wuyiensis": RowFix(
        cn="",
        source=N_(
            "舊表的中文名是 A. labiatus 的名字（舊表把本種當成它的異名）；本種查不到有出處的中文名"
        ),
    ),
    "Lethrinus scoparius": RowFix(
        cn="",
        source=N_(
            "ECoF 的現況是 Valid as Lethrinus scoparius（Holleman 等，2022）；舊表的中文名是魚類名錄給 L. nebulosus 的名字"
        ),
    ),
    "Rhinobatos formosensis": RowFix(
        valid_name="Rhinobatos schlegelii",
        cn="薛氏琵琶鱝",
        source=N_(
            "ECoF 與 WoRMS 判為 Rhinobatos schlegelii 的異名（Last 等，2016）；FishBase 與 TaiCOL 仍列為有效"
        ),
    ),
    "Tetraodon ocellatus": RowFix(
        valid_name="Takifugu ocellatus",
        source=N_(
            "ECoF（Linnaeus 1758 那一筆）、FishBase、WoRMS、TaiCOL、NCBI 一致；ECoF 另一筆是 Bleeker 的裸名"
        ),
    ),
    "Tetrodon ocellatus": RowFix(
        valid_name="Takifugu ocellatus",
        source=N_(
            "Tetrodon 是 Tetraodon 的誤拼；FishBase、WoRMS、TaiCOL、NCBI 歸 Takifugu ocellatus，ECoF 則把這個拼法記成 Bennett 與 Peters 的同名異物（使用者 2026-12-13 決定依前者）"
        ),
    ),
    "Malthopsis jordani": RowFix(
        cn="",
        source=N_(
            "ECoF 的現況是 Valid as Malthopsis jordani Gilbert 1905（夏威夷）；舊表的中文名是魚類名錄給 M. gigas 的名字"
        ),
    ),
}


def apply_row_fixes(
    rows: list[dict[str, str]],
    fixes: Mapping[str, RowFix],
    changes: list[Change],
    stats: Counter[str],
) -> list[str]:
    """R9: 把 ROW_FIXES 套到對應的列; 回傳沒有作用的條目 (學名不在表裡, 或規則已經得出同樣的值)

    沒有作用的條目寫進 summary.txt: 留著它們, 讀的人會以為這些列還靠人工指定。
    有效名指到表裡沒有的學名時不套用並回報 (輸出的有效名都要在表裡找得到)。
    """
    by_name = {row["Scientific_name"]: row for row in rows}
    dead: list[str] = []
    for name, fix in fixes.items():
        row = by_name.get(name)
        if row is None:
            dead.append(tr("{name}（表裡沒有這個學名）", name=name))
            continue
        if fix.valid_name and fix.valid_name not in by_name:
            dead.append(
                tr("{name}（有效名 {valid} 不在表裡，沒有套用）", name=name, valid=fix.valid_name)
            )
            continue
        changed = False
        for column, value in (("Valid_name", fix.valid_name), ("Scientific_name_cn", fix.cn)):
            if value is None or row[column] == value:
                continue
            changes.append(Change(name, column, row[column], value, REASON_ROW_FIX, tr(fix.source)))
            row[column] = value
            changed = True
        if changed:
            stats["row_fixed"] += 1
        else:
            dead.append(tr("{name}（規則已經得出同樣的值）", name=name))
    return dead


@dataclass
class MergeResult:
    rows: list[dict[str, str]]
    genus_rows: list[dict[str, str]]
    changes: list[Change]
    review: list[ReviewItem]
    skipped: list[tuple[str, str, str, str]]  # (項目種類, 名稱, 原因, 細節)
    stats: Counter[str]
    mode: FamilyMode
    family_cn: FamilyCn
    fixer: CnFixer
    verdicts: dict[str, NameVerdicts]
    problems: list[str]  # audit_output 的結果; 不是空的就不可輸出
    dead_row_fixes: list[str] = field(default_factory=list)  # R9 沒有作用的條目


def _completeness(row: Mapping[str, str]) -> int:
    return sum(1 for column in REF_COLUMNS if row.get(column, "").strip())


def merge_reference(
    old_rows: list[dict[str, str]],
    sources: Sources,
    old_genus: Iterable[Mapping[str, str]] = (),
) -> MergeResult:
    """依 R1-R8 把舊表與各來源合併成新表 (純函式: 不讀檔、不連網; 規則見檔頭與各函式)

    Args:
        old_rows: 舊表的列 (欄名見 REF_COLUMNS, 值都是字串, 空白為 "")。
        sources: 各來源的資料與查詢函式。
        old_genus: 舊表的 genus 工作表 (Genus、Family、Family_cn; 實驗室原表沒有)。只用在 R4 第 2 步:
            只出現在屬表的科 (例: 物種都改歸別科的 Characidae) 也要找得到舊的科中文名,
            否則以輸出為舊表重跑時, 這些科的中文名會消失。
    """
    stats: Counter[str] = Counter()
    changes: list[Change] = []
    review: list[ReviewItem] = []
    lookup, labels = sources.lookup, sources.labels
    skipped = [(str(KIND_TAICOL), n, reason, detail) for n, reason, detail in lookup.skipped]
    stats["old_rows"] = len(old_rows)
    stats["homonym_skipped"] = sum(1 for _, reason, _ in lookup.skipped if reason == SKIP_HOMONYM)
    stats["untrusted_skipped"] = sum(
        1 for _, reason, _ in lookup.skipped if reason == SKIP_UNTRUSTED
    )
    stats["ambiguous_skipped"] = sum(
        1 for _, reason, _ in lookup.skipped if reason in (SKIP_AMBIGUOUS, SKIP_DUP_ACCEPTED)
    )

    # 1. 學名正規化與去重複; 舊表的科中文名先記下來 (R4 第 2 步要用改動前的值)
    kept = _normalize_rows(old_rows, changes, stats)
    old_family_cn: dict[str, Counter[str]] = defaultdict(Counter)
    for row in [*kept, *old_genus]:
        if row.get("Family_cn", "").strip():
            old_family_cn[clean_family(row.get("Family", ""))][row["Family_cn"]] += 1
    for row in kept:
        _strip_cells(row, changes, stats)

    # 2. 新增列: TaiCOL 的有效名與同模異名、魚類名錄有而表裡沒有的學名 (初值之後一律經過 R1-R6)
    existing = {row["Scientific_name"] for row in kept}
    added = _add_taicol_rows(existing, lookup, labels.taicol, changes, stats)
    existing |= {row["Scientific_name"] for row in added}
    added += _add_fishdb_rows(existing, sources.fishdb, labels.fishdb, changes, stats)
    rows = [*kept, *added]

    # 3. R1 有效名、R5 中文名
    fixer = CnFixer()
    ecof: dict[str, tuple[str, list[dict[str, str]]]] = {}
    verdicts = decide_valid_names(rows, sources, ecof, changes, review, stats)
    decide_species_cn(rows, sources, fixer, changes, review, stats)

    # 4. NCBI 的異名 (BLAST 回傳的是 NCBI 的名稱); 對得上的列的科用 R2 的暫定結果
    #    (與最後的 R2 同一條路徑: 第 1、2 步 → 暫定屬表 → 原值; 否則以輸出為舊表重跑時結果會不同)
    fishbase_genera = sources.fishbase.genera if sources.fishbase else {}
    draft_mode = choose_family_mode((row["Scientific_name"] for row in rows), ecof)
    draft_primary = {name: primary_family(v, draft_mode) for name, v in verdicts.items()}
    draft_genus = {
        g["Genus"]: g["Family"]
        for g in build_genus_table(
            sources.ncbi_genera, family_votes(rows, draft_primary), fishbase_genera
        ).rows
    }

    def draft_family(row: dict[str, str]) -> str:
        name = row["Scientific_name"]
        genus_name = (row["Valid_name"] or name).split(" ")[0]
        return draft_primary[name][0] or draft_genus.get(genus_name) or row["Family"]

    added_ncbi = _add_ncbi_synonyms(
        rows, lookup, sources.ncbi_nodes, draft_family, labels.ncbi, changes, skipped, stats
    )
    verdicts.update(decide_valid_names(added_ncbi, sources, ecof, changes, review, stats))
    decide_species_cn(added_ncbi, sources, fixer, changes, review, stats)
    rows = [*rows, *added_ncbi]

    # 5. R2 科 (第 1、2 步) → R3 屬表 → R2 第 3、4 步
    mode = choose_family_mode((row["Scientific_name"] for row in rows), ecof)
    primary = {
        row["Scientific_name"]: primary_family(verdicts[row["Scientific_name"]], mode)
        for row in rows
    }
    genus = build_genus_table(sources.ncbi_genera, family_votes(rows, primary), fishbase_genera)
    exempt = decide_families(rows, verdicts, primary, genus, labels, changes, review, stats)
    _review_genus_table(genus, review, stats)

    # 6. R4 科中文名 (兩張表共用同一份對照)
    families = {row["Family"] for row in rows} | {g["Family"] for g in genus.rows}
    family_cn = build_family_cn(
        families, sources.fishdb_family_cn, old_family_cn, sources.taicol_family_cn_for, fixer
    )
    apply_family_cn(rows, genus.rows, family_cn, labels, changes, review, stats)

    # 7. R7 棲地與分布
    fill_habitat(rows, ecof, changes, stats)

    # 8. R9 逐列查證更正 (在所有規則之後: 它指定的就是最後的值)
    dead_row_fixes = apply_row_fixes(rows, ROW_FIXES, changes, stats)

    rows = sorted(rows, key=lambda r: (r["Family"], r["Scientific_name"]))
    stats["species_rows"] = len(rows)
    stats["species_with_cn"] = sum(1 for r in rows if r["Scientific_name_cn"])
    stats["genus_rows"] = len(genus.rows)
    stats["genus_with_family_cn"] = sum(1 for r in genus.rows if r["Family_cn"])
    stats["review_rows"] = len(review)
    problems = audit_output(rows, genus.rows, exempt)
    return MergeResult(
        rows,
        genus.rows,
        changes,
        review,
        skipped,
        stats,
        mode,
        family_cn,
        fixer,
        verdicts,
        problems,
        dead_row_fixes,
    )


def _normalize_rows(
    old_rows: list[dict[str, str]], changes: list[Change], stats: Counter[str]
) -> list[dict[str, str]]:
    """學名正規化, 重複者保留資訊較完整的一列 (同樣完整時取較前面的)"""
    normalized: list[tuple[str, dict[str, str]]] = []
    for row in old_rows:
        name = normalize_name(row.get("Scientific_name", ""))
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
    return kept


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


def _strip_cells(row: dict[str, str], changes: list[Change], stats: Counter[str]) -> None:
    """科 / 有效名的前後空白 (例: 'Chaetodontidae\\t') 與科名的括號註記; 中文欄位由 R6 處理"""
    for column, cleaned in (
        ("Family", clean_family(row["Family"])),
        ("Valid_name", normalize_name(row["Valid_name"])),
    ):
        if cleaned != row[column]:
            stats["whitespace_fixed"] += 1
            _set_cell(row, column, cleaned, REASON_STRIP, "", changes)


def _new_row(name: str, family: str = "", cn: str = "") -> dict[str, str]:
    row = dict.fromkeys(REF_COLUMNS, "")
    row.update(Family=clean_family(family), Scientific_name=name, Scientific_name_cn=cn)
    return row


def _add_taicol_rows(
    existing: set[str],
    lookup: Lookup,
    source: str,
    changes: list[Change],
    stats: Counter[str],
) -> list[dict[str, str]]:
    """TaiCOL 的有效名與同模異名, 表裡沒有的各新增一列 (科與中文名是初值, 之後經過 R1-R6)"""
    added: list[dict[str, str]] = []
    for name, info in sorted(lookup.names.items()):
        if name in existing:
            continue
        row = _new_row(name, info.family, info.cn)
        added.append(row)
        synonym = info.status == "synonym"
        stats["added_synonym" if synonym else "added_accepted"] += 1
        reason = REASON_ADDED_SYNONYM if synonym else REASON_ADDED_ACCEPTED
        summary = " | ".join(v for v in (row["Family"], row["Scientific_name_cn"]) if v)
        changes.append(Change(name, COL_WHOLE_ROW, "", summary, reason, source))
    return added


def _add_fishdb_rows(
    existing: set[str],
    fishdb: Mapping[str, FishdbEntry],
    source: str,
    changes: list[Change],
    stats: Counter[str],
) -> list[dict[str, str]]:
    """R8: 魚類名錄有、表裡沒有的學名各新增一列 (科與中文名是名錄的值, 之後經過 R1-R6)"""
    added: list[dict[str, str]] = []
    for name, entry in sorted(fishdb.items()):
        if name in existing:
            continue
        row = _new_row(name, entry.family, entry.cn)
        added.append(row)
        stats["added_fishdb"] += 1
        summary = " | ".join(v for v in (row["Family"], row["Scientific_name_cn"]) if v)
        changes.append(Change(name, COL_WHOLE_ROW, "", summary, REASON_ADDED_FISHDB, source))
    return added


def is_ncbi_species_name(name: str) -> bool:
    """是不是「Genus species」或「Genus species subspecies」: 只有字母、全小寫種小名、不是 sp. / cf. 等記號"""
    return bool(NCBI_SPECIES_NAME.fullmatch(name)) and not (
        set(name.split()[1:]) & NCBI_NOT_EPITHETS
    )


def _add_ncbi_synonyms(
    rows: list[dict[str, str]],
    lookup: Lookup,
    nodes: Iterable[NcbiNode],
    family_of: Callable[[dict[str, str]], str],
    source: str,
    changes: list[Change],
    skipped: list[tuple[str, str, str, str]],
    stats: Counter[str],
) -> list[dict[str, str]]:
    """為 NCBI 節點「不在表裡」的名稱新增列, 回傳新增的列 (中文名與科是初值, 之後經過 R1-R6)

    只有名稱類別在 NCBI_NAME_CLASSES、而且符合 is_ncbi_species_name 的名稱才算。節點的名稱有對得上
    表裡的列, 而且那些列的中文名相同 (非空白)、科相同 (family_of), 才確定是同一個物種; 其餘名稱複製那些列的
    科與中文名。節點沿 lineage 找到的科必須與對得上的列的科相同 (名稱字串相同可能是同名異物;
    找不到科也不新增)。對得上的列必須全部是 TaiCOL 查得到的; 只有舊表有的列不可靠, 對到它們就不新增,
    就算其他對得上的列一致也一樣。不一致就不新增 (記入 skipped); 同一個名稱出現在多個節點、內容不同時也不新增。
    """
    by_name = {row["Scientific_name"]: row for row in rows}
    proposals: dict[str, dict[tuple[str, str], list[str]]] = defaultdict(lambda: defaultdict(list))
    for node in sorted(nodes, key=lambda n: n.taxid):
        names = list(
            dict.fromkeys(
                normalize_name(name)
                for name, name_class in node.names
                if name_class in NCBI_NAME_CLASSES
            )
        )
        matched = [by_name[name] for name in names if name in by_name]
        not_in_taicol = [
            row
            for row in matched
            if row["Scientific_name"] not in lookup.names
            or row["Scientific_name"] in lookup.ambiguous
        ]
        candidates = [name for name in names if name not in by_name and is_ncbi_species_name(name)]
        if not matched or not candidates:
            continue
        detail = f"taxid {node.taxid}: " + " / ".join(row["Scientific_name"] for row in matched)
        profiles = {(row["Scientific_name_cn"].strip(), family_of(row)) for row in matched}
        reason = None
        node_family = clean_family(node.family)
        if not_in_taicol:
            reason = SKIP_NCBI_NOT_IN_TAICOL
        elif len(profiles) > 1:
            reason = SKIP_NCBI_MISMATCH
        elif not all(next(iter(profiles))):
            reason = SKIP_NCBI_NO_CN
        elif next(iter(profiles))[1] != node_family:
            # 名稱字串相同不代表是同一種魚 (同名異物): NCBI 節點的科要與對得上的列相同才確定
            reason = SKIP_NCBI_FAMILY
            detail = f"{detail}; Family={next(iter(profiles))[1]}; NCBI={node_family}"
            stats["ncbi_skipped_family"] += len(candidates)
        if reason is not None:
            for name in candidates:
                stats["ncbi_skipped"] += 1
                skipped.append((str(KIND_NCBI), name, reason, detail))
            continue
        profile = next(iter(profiles))
        for name in candidates:
            proposals[name][profile].append(detail)

    added: list[dict[str, str]] = []
    for name in sorted(proposals):
        found = proposals[name]
        if len(found) > 1:
            stats["ncbi_skipped"] += 1
            detail = " / ".join(f"{cn}|{family}" for cn, family in sorted(found))
            skipped.append((str(KIND_NCBI), name, SKIP_NCBI_MULTI_NODE, detail))
            continue
        ((cn, family),) = found
        added.append(_new_row(name, family, cn))
        stats["added_ncbi"] += 1
        summary = " | ".join(v for v in (family, cn) if v)
        changes.append(Change(name, COL_WHOLE_ROW, "", summary, REASON_ADDED_NCBI, source))
    return added


def verdict_label(verdict: Verdict) -> str:
    """changes.csv 的來源欄: ECoF / WoRMS 寫取得日期, FishBase 寫版本"""
    if verdict.source == SOURCE_FISHBASE:
        return f"{verdict.source} {verdict.date}"
    return tr("{source}（{date} 取得）", source=verdict.source, date=verdict.date)


def resolve_valid_name(*verdicts: Verdict) -> Verdict:
    """R1: 依序取第一個有判定的來源 (ECoF → FishBase → WoRMS); 都沒有時 note 串起各來源的原因"""
    for verdict in verdicts:
        if verdict.status != VERDICT_NONE:
            return verdict
    return Verdict(VERDICT_NONE, note="; ".join(v.note for v in verdicts if v.note))


def decide_valid_names(
    rows: list[dict[str, str]],
    sources: Sources,
    ecof: dict[str, tuple[str, list[dict[str, str]]]],
    changes: list[Change],
    review: list[ReviewItem],
    stats: Counter[str],
) -> dict[str, NameVerdicts]:
    """R1: 每一列的 Valid_name (有效名留空, 異名填有效名); 回傳各學名在各來源的判定

    ECoF 只對二名法的學名, 只用已查過的 (ecof_for 回傳的; 結果也記進 ecof, 供 R2、R7 使用)。
    WoRMS 只查 ECoF 與 FishBase 都沒有判定的名稱。都沒有判定時保留原值 (與學名相同的除外), 列入 review。
    """
    names = list(dict.fromkeys(row["Scientific_name"] for row in rows))
    if sources.ecof_for is not None:
        binomials = [name for name in names if ECOF_NAME.fullmatch(name)]
        ecof.update(sources.ecof_for(binomials))
    first: dict[str, tuple[Verdict, Verdict]] = {}
    pending: list[str] = []
    for name in names:
        if name in ecof:
            fetched, records = ecof[name]
            ecof_verdict = interpret_ecof(name, records, fetched)
        else:
            detail = DETAIL_NOT_QUERIED if ECOF_NAME.fullmatch(name) else DETAIL_NOT_SENT
            ecof_verdict = Verdict(
                VERDICT_NONE, source=SOURCE_ECOF, note=_detail_note(SOURCE_ECOF, tr(detail))
            )
        if sources.fishbase is not None:
            fishbase_verdict = interpret_fishbase(name, sources.fishbase)
        else:
            fishbase_verdict = Verdict(
                VERDICT_NONE,
                source=SOURCE_FISHBASE,
                note=_detail_note(SOURCE_FISHBASE, tr(DETAIL_NOT_QUERIED)),
            )
        first[name] = (ecof_verdict, fishbase_verdict)
        if VERDICT_NONE == ecof_verdict.status == fishbase_verdict.status:
            pending.append(name)
    worms = sources.worms_for(pending) if sources.worms_for is not None and pending else {}
    result: dict[str, NameVerdicts] = {}
    for name in names:
        ecof_verdict, fishbase_verdict = first[name]
        worms_verdict = worms.get(name) or Verdict(
            VERDICT_NONE,
            source=SOURCE_WORMS,
            note=_detail_note(SOURCE_WORMS, tr(DETAIL_NOT_QUERIED)),
        )
        result[name] = NameVerdicts(
            ecof_verdict,
            fishbase_verdict,
            resolve_valid_name(ecof_verdict, fishbase_verdict, worms_verdict),
        )

    for row in rows:
        name, old = row["Scientific_name"], row["Valid_name"]
        chosen = result[name].chosen
        if chosen.status == VERDICT_NONE:
            stats["valid_src_kept"] += 1
            if old == name:
                _set_cell(row, "Valid_name", "", REASON_VALID_SELF, "", changes)
            review.append(
                ReviewItem(DIFF_VALID_UNDECIDED, name, row["Valid_name"], "", chosen.note)
            )
        else:
            stats[VALID_STAT_KEYS[chosen.source]] += 1
            if chosen.status == VERDICT_ACCEPTED or chosen.valid_name == name:
                new, reason = "", REASON_VALID_ACCEPTED
            else:
                new, reason = chosen.valid_name, REASON_VALID_SYNONYM
            _set_cell(row, "Valid_name", new, reason, verdict_label(chosen), changes)
        if row["Valid_name"] != old:
            stats["valid_changed"] += 1
    return result


def decide_species_cn(
    rows: list[dict[str, str]],
    sources: Sources,
    fixer: CnFixer,
    changes: list[Change],
    review: list[ReviewItem],
    stats: Counter[str],
) -> None:
    """R5 + R6: 每一列的 Scientific_name_cn (見 resolve_species_cn)

    這一列原本的值 (舊表) 與 TaiCOL 不同、而魚類名錄沒有這個物種時, 保留原本的值並列入 review。
    """
    lookup, labels = sources.lookup, sources.labels
    for row in rows:
        name, valid = row["Scientific_name"], row["Valid_name"]
        info = None if name in lookup.ambiguous else lookup.names.get(name)
        taicol_cn = info.cn if info is not None else ""
        old = row["Scientific_name_cn"]
        fixed, step = resolve_species_cn(name, valid, old, sources.fishdb, taicol_cn, fixer)
        stats[f"cn_src_{step}"] += 1
        if fixed.keys and step != CN_FROM_NONE:
            stats["cn_fixed"] += 1
        source = {
            CN_FROM_FISHDB: labels.fishdb,
            CN_FROM_FISHDB_VALID: labels.fishdb,
            CN_FROM_TAICOL: labels.taicol,
        }.get(step, "")
        if fixed.keys:
            source = tr(SEP).join(v for v in (source, fixer.reasons(fixed)) if v)
        _set_cell(row, "Scientific_name_cn", fixed.text, CN_REASONS[step], source, changes)
        in_fishdb = name in sources.fishdb or (valid and valid in sources.fishdb)
        old_text, taicol_text = old.strip(), taicol_cn.strip()
        if (
            step == CN_FROM_OLD
            and not in_fishdb
            and taicol_text
            and fixer.fix(old_text).text != fixer.fix(taicol_text).text
        ):
            review.append(
                ReviewItem(DIFF_CN_OLD_VS_TAICOL, name, row["Scientific_name_cn"], taicol_text)
            )


def decide_families(
    rows: list[dict[str, str]],
    verdicts: Mapping[str, NameVerdicts],
    primary: Mapping[str, tuple[str, str]],
    genus: GenusTable,
    labels: SourceLabels,
    changes: list[Change],
    review: list[ReviewItem],
    stats: Counter[str],
) -> set[str]:
    """R2: 每一列的 Family; 回傳 R3 第 1 步取多數時被否決的少數列 (守門時豁免, 已列入 review)

    第 1、2 步 (primary) → 第 3 步: 屬表 (以有效名, 沒有就用學名的屬名查) → 第 4 步: 保留原值並列入 review。
    ECoF 有判定、而輸出的科與 ECoF 不同的列 (FishBase 起算時) 列入 review, 兩邊的值都寫出來。
    """
    genus_family = {g["Genus"]: g["Family"] for g in genus.rows}
    exempt: set[str] = set()
    for row in rows:
        name = row["Scientific_name"]
        family, source = primary[name]
        if family:
            stats[FAMILY_STAT_KEYS[source]] += 1
            reason, label = (
                REASON_FAMILY_SOURCE,
                verdict_label(
                    verdicts[name].ecof if source == SOURCE_ECOF else verdicts[name].fishbase
                ),
            )
        else:
            genus_name = (row["Valid_name"] or name).split(" ")[0]
            if genus_name in genus_family:
                family = genus_family[genus_name]
                stats["family_src_genus"] += 1
                reason = REASON_FAMILY_GENUS
                label = tr(
                    GENUS_FROM_LABEL, genus=genus_name, source=tr(genus.source_of[genus_name])
                )
            else:
                family = row["Family"]
                stats["family_src_kept"] += 1
                review.append(ReviewItem(DIFF_FAMILY_UNDECIDED, name, family))
                reason, label = "", ""
        if family != row["Family"]:
            stats["family_changed"] += 1
            _set_cell(row, "Family", clean_family(family), reason, label, changes)
        ecof_verdict = verdicts[name].ecof
        if (
            ecof_verdict.status != VERDICT_NONE
            and ecof_verdict.family
            and ecof_verdict.family != row["Family"]
        ):
            stats["family_ecof_differs"] += 1
            review.append(
                ReviewItem(DIFF_FAMILY_ECOF, name, row["Family"], ecof_verdict.family, label)
            )
        genus_name = name.split(" ")[0]
        if (
            not row["Valid_name"]
            and genus_name in genus.split
            and row["Family"] != genus_family[genus_name]
        ):
            exempt.add(name)
            review.append(
                ReviewItem(DIFF_GENUS_MINORITY, name, row["Family"], genus_family[genus_name])
            )
    stats["genus_minority_rows"] = len(exempt)
    return exempt


def _review_genus_table(genus: GenusTable, review: list[ReviewItem], stats: Counter[str]) -> None:
    """屬表: 同屬多科 (取多數) 與科依 NCBI 的屬列入 review"""
    for row in genus.rows:
        name, source = row["Genus"], genus.source_of[row["Genus"]]
        stats[GENUS_STAT_KEYS[source]] += 1
        if name in genus.split:
            counts = genus.split[name]
            note = ", ".join(f"{family}: {count}" for family, count in sorted(counts.items()))
            review.append(ReviewItem(DIFF_GENUS_SPLIT, name, row["Family"], "", note))
        elif source == GENUS_FROM_NCBI:
            review.append(ReviewItem(DIFF_GENUS_NCBI, name, row["Family"]))
    stats["genus_split"] = len(genus.split)


def apply_family_cn(
    rows: list[dict[str, str]],
    genus_rows: list[dict[str, str]],
    family_cn: FamilyCn,
    labels: SourceLabels,
    changes: list[Change],
    review: list[ReviewItem],
    stats: Counter[str],
) -> None:
    """R4: 兩張表的 Family_cn 都取同一份對照; 沒有中文名的科列入 review (附受影響的列數)"""
    source_labels = {
        FAMILY_CN_FROM_FISHDB: labels.fishdb,
        FAMILY_CN_FROM_OLD: tr(SOURCE_OLD),
        FAMILY_CN_FROM_TAICOL: labels.taicol_family,
    }
    for row in rows:
        family = row["Family"]
        new = family_cn.names.get(family, "")
        if new != row["Family_cn"]:
            stats["family_cn_changed"] += 1
            source = source_labels.get(family_cn.source_of.get(family, ""), "")
            _set_cell(row, "Family_cn", new, REASON_FAMILY_CN, source, changes)
    for row in genus_rows:
        row["Family_cn"] = family_cn.names.get(row["Family"], "")
    for source in family_cn.source_of.values():
        stats[FAMILY_CN_STAT_KEYS[source]] += 1
    affected = Counter(row["Family"] for row in rows if row["Family"] in family_cn.missing)
    affected_genus = Counter(g["Family"] for g in genus_rows if g["Family"] in family_cn.missing)
    for family in family_cn.missing:
        note = tr(
            NOTE_FAMILY_CN_ROWS, rows=affected.get(family, 0), genera=affected_genus.get(family, 0)
        )
        review.append(ReviewItem(DIFF_FAMILY_CN_MISSING, family, "", "", note))
    stats["family_cn_missing"] = len(family_cn.missing)
    stats["family_cn_missing_rows"] = sum(affected.values())


def fill_habitat(
    rows: list[dict[str, str]],
    ecof: Mapping[str, tuple[str, list[dict[str, str]]]],
    changes: list[Change],
    stats: Counter[str],
) -> None:
    """R7: Habitat / Distribution 原本有值的不動; 空白的格子若 ECoF 有該有效物種的紀錄就填入"""
    for row in rows:
        name = row["Scientific_name"]
        species = row["Valid_name"] or name
        blank = [c for c in ("Habitat", "Distribution") if not row[c].strip()]
        if not blank:
            continue
        found = ecof_valid_record(
            species, [ecof[n] for n in dict.fromkeys([species, name]) if n in ecof]
        )
        if found is None:
            continue
        record, fetched = found
        label = tr("{source}（{date} 取得）", source=SOURCE_ECOF, date=fetched)
        for column in blank:
            value = normalize_name(record.get(column.lower(), ""))
            if value:
                stats[f"{column.lower()}_filled"] += 1
                _set_cell(row, column, value, REASON_HABITAT_ECOF, label, changes)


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
            logger.warning(tr("NCBI taxdump 找不到魚類分類群：{name}", name=root_name))
    return roots


def build_genus_rows(
    parent: Mapping[int, int],
    rank: Mapping[int, str],
    name_of: Mapping[int, str],
    roots: set[int],
) -> tuple[list[dict[str, str]], list[tuple[str, str, str, str]], Counter[str]]:
    """魚類各綱底下所有 rank 為 genus 的節點 → (屬, NCBI 的科): 屬表的收錄範圍與 R3 第 3 步

    Args:
        parent: taxid → 父節點 taxid (根節點的父節點是自己)。
        rank: taxid → rank (至少要有 genus 與 family 節點)。
        name_of: taxid → 學名 (scientific name; 至少要有 genus 與 family 節點)。
        roots: 魚類各綱的 taxid。

    科名去掉括號註記 (clean_family)。同一個屬名對到多個科時不收錄 (BLAST 回傳的是名稱,
    對不到唯一的科就寧可不顯示), 記入 skipped。科與科中文名由 build_genus_table / build_family_cn 決定。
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
            families_of[genus].add(clean_family(name_of[family_id]))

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
        rows.append({"Genus": genus, "Family": family})
    for genus in sorted(no_family - set(families_of)):
        stats["genus_no_family"] += 1
        skipped.append((str(KIND_NCBI), genus, SKIP_GENUS_NO_FAMILY, ""))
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
        logger.info(tr("續傳下載 {url}（已有 {size} 位元組）", url=url, size=start))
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
                tr("{url} 回應 {code}，已停止，不重試也不繞過", url=url, code=e.code)
            ) from e
        if e.code == 416 and start:
            part.unlink()  # 續傳範圍不合 (檔案可能已更新): 丟掉殘檔, 重跑會重新下載
        raise UpdateError(tr("下載失敗：{url} 回應 {code}", url=url, code=e.code)) from e
    except (urllib.error.URLError, TimeoutError, OSError) as e:
        raise UpdateError(tr("下載失敗：{url} ({error})", url=url, error=e)) from e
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
                    "下載中斷：{url}（已保留 {size} 位元組，重跑會接著下載；原因：{error}）",
                    url=url,
                    size=part.stat().st_size,
                    error=e,
                )
            ) from e
    size = part.stat().st_size
    if total is not None and size != total:
        raise UpdateError(
            tr(
                "下載不完整：{url} 預期 {total} 位元組，實際 {size}；重跑會接著下載",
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
            logger.info(tr("使用快取（{days} 天前取得）：{path}", days=age, path=dest))
            return cached
        logger.info(tr("快取已 {days} 天，重新下載：{path}", days=age, path=dest))
    elif offline:
        raise UpdateError(tr("離線模式但沒有快取：{path}", path=dest))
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
            raise UpdateError(tr("科名格式異常，不送出請求：{name}", name=repr(family)))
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
            "科中文名：快取 {cached} 個，需查詢 {todo} 個",
            cached=len(set(results) - set(todo)),
            todo=len(todo),
        )
    )
    if todo and offline:
        raise UpdateError(
            tr("離線模式但科中文名快取缺 {count} 個（例：{name}）", count=len(todo), name=todo[0])
        )
    cache_dir.mkdir(parents=True, exist_ok=True)
    failed: list[str] = []
    last_request = 0.0
    for index, family in enumerate(todo, 1):
        if log.this_run[API_HOST] >= MAX_API_REQUESTS:
            raise UpdateError(
                tr(
                    "這次執行對 {host} 的請求已達上限 {limit}，停止（已查的結果有保留）",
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
            logger.info(tr("科中文名進度：{done} / {total}", done=index, total=len(todo)))
    if failed:
        raise UpdateError(
            tr(
                "{count} 個科查詢失敗（例：{name}）；已查的結果有保留，重跑會接著查",
                count=len(failed),
                name=failed[0],
            )
        )
    return results


def _get_json(
    url: str, log: RequestLog, retry_wait: float = API_MIN_INTERVAL, *, no_content_ok: bool = False
) -> Any:
    """GET 一個 JSON; 重試與停止的規則同 _get_bytes"""
    raw = _get_bytes(url, log, retry_wait, no_content_ok=no_content_ok)
    if raw is None:
        return None
    try:
        return json.loads(raw.decode("utf-8"))
    except ValueError as e:
        raise UpdateError(tr("請求失敗：{url} ({error})", url=url, error=e)) from e


def _get_bytes(
    url: str, log: RequestLog, retry_wait: float = API_MIN_INTERVAL, *, no_content_ok: bool = False
) -> bytes | None:
    """GET 一個網址的內容; 暫時性錯誤重試 RETRIES 次 (間隔加倍), 429 / 403 立刻停止

    no_content_ok: 回應 204 時回傳 None (而不是當成格式錯誤)。
    """
    last_error: Exception | None = None
    for attempt in range(RETRIES):
        if attempt:
            time.sleep(retry_wait * 2**attempt)
        try:
            with urllib.request.urlopen(
                urllib.request.Request(url, headers={"User-Agent": USER_AGENT}),
                timeout=HTTP_TIMEOUT,
            ) as response:
                log.record(url, response.status)
                if no_content_ok and response.status == 204:
                    return None
                return response.read()
        except urllib.error.HTTPError as e:
            log.record(url, e.code)
            if e.code in BLOCKED_CODES:
                raise BlockedError(
                    tr("{url} 回應 {code}，已停止，不重試也不繞過", url=url, code=e.code)
                ) from e
            last_error = e
            if e.code < 500:
                break  # 4xx 重試沒有意義
        except (urllib.error.URLError, TimeoutError, OSError, ValueError) as e:
            last_error = e
    raise UpdateError(tr("請求失敗：{url} ({error})", url=url, error=last_error))


# ---------------------------------------------------------------------------
# WoRMS (有效名的第三順位)
# ---------------------------------------------------------------------------


def _detail_note(source: str, detail: str) -> str:
    return tr(NOTE_SOURCE_DETAIL, source=source, detail=detail)


def interpret_worms(name: str, records: list[dict[str, Any]]) -> tuple[str, str, str]:
    """WoRMS 對一個學名的紀錄 → (VERDICT_*, 有效名, 無法判定的原因)

    只採用完全比對 (match_type exact、名稱相同)、phylum 是 Chordata 且 class 是魚類的紀錄。
    status 只認 accepted (被接受) 與 WORMS_SYNONYM_STATUSES (異名, 要有有效名); 其他狀態 (nomen dubium、
    taxon inquirendum、uncertain 等) 與誤用名都不採用。同名多筆而判定不同, 也不採用。
    """
    if not records:
        return VERDICT_NONE, "", tr(DETAIL_NOT_FOUND)
    exact = [
        r for r in records if r.get("match_type") == "exact" and r.get("scientificname") == name
    ]
    if not exact:
        return VERDICT_NONE, "", tr(DETAIL_NOT_EXACT)
    fish = [
        r for r in exact if r.get("phylum") == FISH_PHYLUM and r.get("class") in INTL_FISH_CLASSES
    ]
    if not fish:
        return VERDICT_NONE, "", tr(DETAIL_NOT_FISH)
    outcomes: set[tuple[str, str]] = set()
    for record in fish:
        status = str(record.get("status") or "")
        if status == "accepted":
            outcomes.add((VERDICT_ACCEPTED, ""))
        elif status in WORMS_SYNONYM_STATUSES:
            reason = str(record.get("unacceptreason") or "")
            if any(word in reason.lower() for word in WORMS_UNTRUSTED_REASONS):
                detail = tr(DETAIL_STATUS, status=f"{status} ({reason})")
                return VERDICT_NONE, "", detail
            valid = normalize_name(str(record.get("valid_name") or ""))
            if not SPECIES_NAME.fullmatch(valid):
                return VERDICT_NONE, "", tr(DETAIL_NO_VALID)
            outcomes.add((VERDICT_SYNONYM, valid))
        else:
            return VERDICT_NONE, "", tr(DETAIL_STATUS, status=status or "(null)")
    if len(outcomes) > 1:
        return VERDICT_NONE, "", tr(DETAIL_INCONSISTENT)
    ((status, valid),) = outcomes
    return status, valid, ""


class NameCache:
    """學名 → (取得日期, 回應內容) 的快取, 一行一筆 JSON; 成功的結果 (含「查無」) 都寫入

    同一個名稱有多行時以最後一行為準 (重新查詢時直接附加)。壞行 (例如寫到一半被中斷) 會略過並
    記警告, 該名稱重跑時會重新查詢。
    """

    def __init__(self, path: Path) -> None:
        self.path = path
        self.entries: dict[str, tuple[str, Any]] = {}
        if not path.exists():
            return
        bad = 0
        for line in path.read_text(encoding="utf-8").splitlines():
            try:
                item = json.loads(line)
                self.entries[item["name"]] = (item["fetched"], item["data"])
            except (ValueError, KeyError, TypeError):
                bad += 1
        if bad:
            logger.warning(tr("快取有 {count} 行讀不了，略過：{path}", count=bad, path=path))

    def put(self, name: str, fetched: str, data: Any) -> None:
        self.entries[name] = (fetched, data)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        line = json.dumps({"name": name, "fetched": fetched, "data": data}, ensure_ascii=False)
        with self.path.open("a", encoding="utf-8") as f:
            f.write(line + "\n")


@dataclass(frozen=True)
class SourceSpec:
    """一個國際名錄的請求規格 (網域、間隔、上限、一次幾個名稱、如何組網址與拆回應)"""

    label: str
    host: str
    min_interval: float
    max_requests: int
    batch_size: int
    url: Callable[[list[str]], str]
    split: Callable[
        [Any, list[str]], list[Any]
    ]  # 回應 → 各名稱的內容 (與 names 同序); 格式不符就 raise
    # 回應內容 → split 的輸入; 預設是 JSON, 網頁來源 (ECoF、臺灣魚類資料庫) 用 _decode_text
    decode: Callable[[bytes], Any] = lambda raw: json.loads(raw.decode("utf-8"))
    max_age_days: int = CACHE_MAX_AGE_DAYS  # 快取超過這麼多天, 連網執行時重新查詢


def _split_worms(payload: Any, names: list[str]) -> list[Any]:
    """AphiaRecordsByMatchNames 的回應: 每個名稱一個陣列 (查無是空陣列), 順序與請求相同"""
    if payload is None:  # 204 No Content: 這一批都沒有結果
        return [[] for _ in names]
    if not isinstance(payload, list) or len(payload) != len(names):
        raise UpdateError(
            tr(
                "{source} 回應的格式不符預期（請求 {count} 個名稱）",
                source=SOURCE_WORMS,
                count=len(names),
            )
        )
    return [
        [{key: item.get(key) for key in WORMS_FIELDS} for item in (matches or [])]
        for matches in payload
    ]


def _worms_url(names: list[str]) -> str:
    query = "&".join("scientificnames%5B%5D=" + urllib.parse.quote(name) for name in names)
    return WORMS_URL.format(names=query)


WORMS_SPEC = SourceSpec(
    SOURCE_WORMS,
    WORMS_HOST,
    WORMS_MIN_INTERVAL,
    MAX_WORMS_REQUESTS,
    WORMS_BATCH,
    _worms_url,
    _split_worms,
)


def fetch_named(
    names: Iterable[str],
    cache: NameCache,
    log: RequestLog,
    spec: SourceSpec,
    offline: bool,
    sleep: Callable[[float], None] = time.sleep,
    now: datetime | None = None,
) -> dict[str, tuple[str, Any]]:
    """查詢學名並回傳 名稱 → (取得日期, 內容); 有快取、可續跑

    成功的結果 (含「查無」) 都寫進快取; 失敗的不寫, 重跑時只補缺的。連網執行時, 超過
    CACHE_MAX_AGE_DAYS 的快取會重新查詢; 離線模式一律用快取。

    Raises:
        BlockedError: 429 / 403
        UpdateError: 離線模式快取不足、這次執行的請求數超過上限、或有請求反覆失敗
    """
    unique = sorted(set(names))
    today = (now or datetime.now(UTC)).date()
    todo: list[str] = []
    for name in unique:
        entry = cache.entries.get(name)
        stale = (
            entry is not None
            and not offline
            and (today - datetime.fromisoformat(entry[0]).date()).days > spec.max_age_days
        )
        if entry is None or stale:
            todo.append(name)
    logger.info(
        tr(
            "{source}：快取 {cached} 個，需查詢 {todo} 個",
            source=spec.label,
            cached=len(unique) - len(todo),
            todo=len(todo),
        )
    )
    if todo and offline:
        raise UpdateError(
            tr(
                "離線模式但 {source} 的快取缺 {count} 個名稱（例：{name}）",
                source=spec.label,
                count=len(todo),
                name=todo[0],
            )
        )
    failed: list[str] = []
    streak = 0  # 連續失敗的請求數
    last_request = 0.0
    for start in range(0, len(todo), spec.batch_size):
        batch = todo[start : start + spec.batch_size]
        if log.this_run[spec.host] >= spec.max_requests:
            raise UpdateError(
                tr(
                    "這次執行對 {host} 的請求已達上限 {limit}，停止（已查的結果有保留）",
                    host=spec.host,
                    limit=spec.max_requests,
                )
            )
        wait = last_request + spec.min_interval - time.monotonic()
        if wait > 0:
            sleep(wait)
        last_request = time.monotonic()
        try:
            raw = _get_bytes(spec.url(batch), log, spec.min_interval, no_content_ok=True)
            data = spec.split(None if raw is None else spec.decode(raw), batch)
        except BlockedError:
            raise
        except (UpdateError, ValueError) as e:
            logger.error(str(e))
            failed.extend(batch)
            streak += 1
            if streak >= MAX_CONSECUTIVE_FAILURES:
                raise UpdateError(
                    tr(
                        "{source} 連續 {count} 個請求失敗，停止（可能被擋或網頁改版；"
                        "已查的結果有保留）",
                        source=spec.label,
                        count=streak,
                    )
                ) from e
            continue
        streak = 0
        for name, item in zip(batch, data, strict=True):
            cache.put(name, today.isoformat(), item)
        done = start + len(batch)
        if (start // spec.batch_size + 1) % 20 == 0:
            logger.info(
                tr("{source} 進度：{done} / {total}", source=spec.label, done=done, total=len(todo))
            )
    if failed:
        raise UpdateError(
            tr(
                "{source}：{count} 個名稱查詢失敗（例：{name}）；已查的結果有保留，重跑會接著查",
                source=spec.label,
                count=len(failed),
                name=failed[0],
            )
        )
    return {name: cache.entries[name] for name in unique}


def lookup_worms(
    names: Iterable[str],
    cache_dir: Path,
    log: RequestLog,
    offline: bool,
    sleep: Callable[[float], None] = time.sleep,
    now: datetime | None = None,
) -> dict[str, Verdict]:
    """各學名在 WoRMS 的 Verdict (R1 第 3 步); 沒有判定的 status 是 VERDICT_NONE, note 寫原因

    格式不像學名的名稱不送出請求, 直接是 VERDICT_NONE。離線模式時快取沒有的名稱也是 VERDICT_NONE,
    note 是 DETAIL_OFFLINE_MISSING (不是查無; build_reference 把筆數寫進 summary.txt)。
    WoRMS 是有效名的最後一個來源, 只為少數名稱 (多半是新增列) 讓整個離線執行失敗不划算;
    ECoF 的快取缺口也是同樣處理。
    """
    verdicts: dict[str, Verdict] = {}
    sendable: list[str] = []
    cache = NameCache(cache_dir / "worms.jsonl")
    for name in sorted(set(names)):
        if not SPECIES_NAME.fullmatch(name):
            note = _detail_note(SOURCE_WORMS, tr(DETAIL_NOT_SENT))
            verdicts[name] = Verdict(VERDICT_NONE, source=SOURCE_WORMS, note=note)
        elif offline and name not in cache.entries:
            note = _detail_note(SOURCE_WORMS, tr(DETAIL_OFFLINE_MISSING))
            verdicts[name] = Verdict(VERDICT_NONE, source=SOURCE_WORMS, note=note)
        else:
            sendable.append(name)
    worms = fetch_named(sendable, cache, log, WORMS_SPEC, offline, sleep, now)
    for name in sendable:
        fetched, records = worms[name]
        status, valid, detail = interpret_worms(name, records)
        note = _detail_note(SOURCE_WORMS, detail) if detail else ""
        verdicts[name] = Verdict(status, valid, SOURCE_WORMS, fetched, note)
    return verdicts


# ---------------------------------------------------------------------------
# 網頁來源: ECoF (科與有效名) 與臺灣魚類資料庫 (物種中文名)
# ---------------------------------------------------------------------------

_TAG = re.compile(r"<[^>]+>")
_ECOF_RECORD = re.compile(r'<p class="result"[^>]*>(.*?)</p>', re.S)
_ECOF_HEAD = re.compile(r"<b>\s*<i>(.*?)</i>\s*,\s*<i>(.*?)</i>", re.S)  # 種小名, 原始的屬
_ECOF_CURRENT = re.compile(r"<b>Current status:</b>(.*)", re.S)
_ECOF_ITALIC = re.compile(r"<i>(.*?)</i>", re.S)
_ECOF_FAMILY = re.compile(r"\.\s+([A-Z][a-z]+idae)(?::\s*([A-Z][a-z]+inae))?\.")
_ECOF_HABITAT = re.compile(r"Habitat:\s*([^.]+)\.")
_ECOF_DISTRIBUTION = re.compile(r"Distribution:\s*(.*?)(?=\s+IUCN \(|\s+Habitat:|$)", re.S)
_FISHDB_ROW = re.compile(r"<tr[^>]*>(.*?)</tr>", re.S)
_FISHDB_CELL = re.compile(r"<td[^>]*>(.*?)</td>", re.S)
_FISHDB_TAXON_LINK = re.compile(r'href="/taxon/\d+-fishdb"')  # 名錄的資料列才有
_FISHDB_PAGE_LINK = re.compile(r"taxalist\?page=(\d+)")
FISHDB_COLUMNS = 6  # 學名、中文名、有效性、物種屬性、階層、上層分類


def _decode_text(raw: bytes) -> str:
    return raw.decode("utf-8", errors="replace")


def _plain(fragment: str) -> str:
    """HTML 片段 → 純文字 (去標籤、還原字元實體、壓空白)"""
    return normalize_name(html.unescape(_TAG.sub("", fragment)))


def parse_ecof(page: str) -> list[dict[str, str]]:
    """ECoF 物種查詢的結果頁 → 各筆紀錄 (查無是空清單); 只留判讀要用的欄位

    一筆紀錄是一個原始描述 (種小名 + 原始的屬), 結尾的 Current status 寫現在的處置, 例:
    「Valid as Ostorhinchus cyanosoma (Bleeker 1853). Apogonidae: Apogoninae. Distribution: ... Habitat: marine.」
    查一個有效名時, 它名下的所有異名紀錄也會一起回來。

    Raises:
        UpdateError: 不是結果頁 (被擋時回的是 200 加一頁說明, 或網站改版)
    """
    if not any(marker in page for marker in ECOF_MARKERS):
        raise UpdateError(
            tr("{source} 回應的格式不符預期（請求 {count} 個名稱）", source=SOURCE_ECOF, count=1)
        )
    records: list[dict[str, str]] = []
    for body in _ECOF_RECORD.findall(page):
        head = _ECOF_HEAD.search(body)
        current = _ECOF_CURRENT.search(body)
        tail = current.group(1) if current else ""
        name = _ECOF_ITALIC.search(tail)
        text = _plain(tail)
        family = _ECOF_FAMILY.search(text)
        habitat = _ECOF_HABITAT.search(text)
        distribution = _ECOF_DISTRIBUTION.search(text)
        records.append(
            {
                "epithet": _plain(head.group(1)) if head else "",
                "genus": _plain(head.group(2)) if head else "",
                # 「Valid as」「Synonym of」等; 沒有學名的處置 (例如 nomen dubium) 整句留著
                "status": _plain(tail[: name.start()]) if name else text[:80],
                "current": _plain(name.group(1)) if name else "",
                "family": family.group(1) if family else "",
                "subfamily": (family.group(2) or "") if family else "",
                "habitat": normalize_name(habitat.group(1)) if habitat else "",
                "distribution": normalize_name(distribution.group(1)) if distribution else "",
            }
        )
    return records


def parse_fishdb_page(page: str) -> dict[str, Any]:
    """臺灣魚類資料庫「魚類名錄」的一頁 → {"last_page": 最後一頁的頁碼, "rows": [各列]}

    Raises:
        UpdateError: 這一頁沒有任何名錄資料列 (被擋或網站改版)
    """
    rows: list[dict[str, str]] = []
    for body in _FISHDB_ROW.findall(page):
        cells = _FISHDB_CELL.findall(body)
        if len(cells) != FISHDB_COLUMNS or not _FISHDB_TAXON_LINK.search(body):
            continue
        name, cn, status, _attrs, rank, parent = (_plain(cell) for cell in cells)
        rows.append({"name": name, "cn": cn, "status": status, "rank": rank, "parent": parent})
    if not rows:
        raise UpdateError(
            tr(
                "{source} 回應的格式不符預期（請求 {count} 個名稱）",
                source=tr(SOURCE_FISHDB),
                count=1,
            )
        )
    pages = [int(number) for number in _FISHDB_PAGE_LINK.findall(page)]
    return {"last_page": max(pages, default=0), "rows": rows}


def _ecof_url(names: list[str]) -> str:
    genus, species = names[0].split(" ", 1)
    return ECOF_URL.format(genus=urllib.parse.quote(genus), species=urllib.parse.quote(species))


ECOF_SPEC = SourceSpec(
    SOURCE_ECOF,
    ECOF_HOST,
    ECOF_MIN_INTERVAL,
    MAX_ECOF_REQUESTS,
    1,
    _ecof_url,
    lambda page, _names: [parse_ecof(page)],
    _decode_text,
    SLOW_SOURCE_MAX_AGE_DAYS,
)
ECOF_GENUS_SPEC = SourceSpec(
    SOURCE_ECOF,
    ECOF_HOST,
    ECOF_MIN_INTERVAL,
    MAX_ECOF_REQUESTS,
    1,
    lambda genera: ECOF_GENUS_URL.format(genus=urllib.parse.quote(genera[0])),
    lambda page, _genera: [parse_ecof(page)],
    _decode_text,
    SLOW_SOURCE_MAX_AGE_DAYS,
)
# 以頁碼 ("0"、"1"...) 當快取的鍵; 名錄的總頁數寫在每一頁的分頁連結裡
FISHDB_SPEC = SourceSpec(
    SOURCE_FISHDB,
    FISHDB_HOST,
    FISHDB_MIN_INTERVAL,
    MAX_FISHDB_REQUESTS,
    1,
    lambda pages: FISHDB_URL.format(page=pages[0]),
    lambda page, _pages: [parse_fishdb_page(page)],
    _decode_text,
    SLOW_SOURCE_MAX_AGE_DAYS,
)


def fetch_ecof(
    names: Iterable[str],
    cache_dir: Path,
    log: RequestLog,
    offline: bool,
    sleep: Callable[[float], None] = time.sleep,
    now: datetime | None = None,
) -> dict[str, tuple[str, list[dict[str, str]]]]:
    """各學名在 ECoF 的紀錄: 名稱 → (取得日期, 紀錄清單); 不是二名法的名稱不送出, 也不在結果裡"""
    sendable = [name for name in set(names) if ECOF_NAME.fullmatch(name)]
    cache = NameCache(cache_dir / "ecof.jsonl")
    return fetch_named(sendable, cache, log, ECOF_SPEC, offline, sleep, now)


def fetch_ecof_genera(
    genera: Iterable[str],
    cache_dir: Path,
    log: RequestLog,
    offline: bool,
    sleep: Callable[[float], None] = time.sleep,
    now: datetime | None = None,
) -> dict[str, tuple[str, list[dict[str, str]]]]:
    """各屬在 ECoF 的屬頁紀錄: 屬名 → (取得日期, 現在歸在這個屬的所有紀錄); 快取在 ecof_genus.jsonl"""
    sendable = [genus for genus in set(genera) if ECOF_GENUS_NAME.fullmatch(genus)]
    cache = NameCache(cache_dir / "ecof_genus.jsonl")
    return fetch_named(sendable, cache, log, ECOF_GENUS_SPEC, offline, sleep, now)


@dataclass
class EcofState:
    """這次執行對 ECoF 做了什麼 (summary 與 about 要照實寫出)

    fetch: 是否允許查詢 (--fetch-ecof); 否則只讀既有快取, 不發任何請求。
    stopped: 查詢被擋或連續失敗而停止的原因 (已 tr); 空字串代表沒有停。停止後這次執行不再查。
    used: 實際用到的紀錄 (名稱 → (取得日期, 紀錄))。
    """

    fetch: bool = False
    stopped: str = ""
    used: dict[str, tuple[str, list[dict[str, str]]]] = field(default_factory=dict)
    # used 之中不是按種查到、而是由屬頁重組出來的名稱 (見 derive_from_genus_pages)
    from_genus: dict[str, tuple[str, list[dict[str, str]]]] = field(default_factory=dict)


def derive_from_genus_pages(
    names: Iterable[str], genus_entries: Mapping[str, tuple[str, list[dict[str, str]]]]
) -> dict[str, tuple[str, list[dict[str, str]]]]:
    """能由屬頁判定的學名 → (取得日期, 紀錄); 判定不了的不在結果裡 (要按種查, 不可當成查無)

    按種查一個學名 N 會回傳「現行名是 N」與「原始組合是 N」的紀錄; 屬頁只有「現行名在這個屬」的紀錄。
    所以把所有查過的屬頁當成一個紀錄池, 用同樣的兩個條件重組, 再交給 interpret_ecof:
    - 有「Valid as N」→ 有效名。這筆紀錄一定在 N 自己的屬頁裡, 與按種查的判定相同。
    - 異名: 原始組合是 N 的紀錄在「它現在所屬的屬」的屬頁裡, 那個屬查過才找得到。只在 N 自己的屬也查過時
      才採用 (否則可能漏掉「Valid as N」)。若同一個原始組合另有一筆同名異物落在沒查過的屬, 按種查會判為
      不一致, 這裡看不到 (已知的落差; 筆數寫進 summary, 之後可以按種查確認)。
    - 查無或沒有判定 → 不採用: 池裡沒有不代表 ECoF 沒有。
    """
    by_current: dict[str, list[tuple[str, dict[str, str]]]] = {}
    by_original: dict[str, list[tuple[str, dict[str, str]]]] = {}
    for fetched, records in genus_entries.values():
        for record in records:
            by_current.setdefault(record.get("current", ""), []).append((fetched, record))
            original = f"{record.get('genus', '')} {record.get('epithet', '')}"
            by_original.setdefault(original, []).append((fetched, record))
    derived: dict[str, tuple[str, list[dict[str, str]]]] = {}
    for name in names:
        if name.split(" ", 1)[0] not in genus_entries:
            continue
        hits = by_current.get(name, []) + [
            hit for hit in by_original.get(name, []) if hit[1].get("current") != name
        ]
        records = [record for _, record in hits]
        if interpret_ecof(name, records).status != VERDICT_NONE:
            derived[name] = (max(fetched for fetched, _ in hits), records)
    return derived


def ecof_records(
    names: Iterable[str],
    cache_dir: Path,
    log: RequestLog,
    state: EcofState,
    sleep: Callable[[float], None] = time.sleep,
    now: datetime | None = None,
) -> dict[str, tuple[str, list[dict[str, str]]]]:
    """R1 / R2 / R7 用的 ECoF 紀錄: 名稱 → (取得日期, 紀錄); 沒有快取的名稱不在結果裡 (代表沒查過, 不是查無)

    state.fetch 為 False (預設) 時只讀既有快取。為 True 時先查快取沒有的名稱; 被擋 (403 / 429) 或
    連續失敗時只停止 ECoF 的查詢, 已查到的保留, 流程其餘部分照常完成 (原因記在 state.stopped)。

    查詢分兩段以減少請求數 (按種一個一個查約 5,500 個請求; 2026-12-13 實測分屬 1,613 個屬):
    先查還沒有按種快取的名稱所屬的屬頁, 屬頁判定不了的名稱才按種查。按種的快取優先於屬頁的重組結果。
    """
    sendable = sorted({name for name in names if ECOF_NAME.fullmatch(name)})
    species_path = cache_dir / "ecof.jsonl"
    genus_path = cache_dir / "ecof_genus.jsonl"
    if state.fetch and not state.stopped and sendable:
        try:
            cached = NameCache(species_path).entries
            missing = [name for name in sendable if name not in cached]
            genera = {name.split(" ", 1)[0] for name in missing}
            fetch_ecof_genera(genera, cache_dir, log, False, sleep, now)
            derived = derive_from_genus_pages(missing, NameCache(genus_path).entries)
            # 已有按種快取的名稱照舊交給 fetch_ecof (過期的會重查)
            fetch_ecof(
                [name for name in sendable if name not in derived],
                cache_dir,
                log,
                False,
                sleep,
                now,
            )
        except UpdateError as e:  # 含 BlockedError
            state.stopped = tr(ECOF_STOPPED, error=e)
            logger.error(state.stopped)
    species = NameCache(species_path).entries
    found = {name: species[name] for name in sendable if name in species}
    from_genus = derive_from_genus_pages(
        [name for name in sendable if name not in found], NameCache(genus_path).entries
    )
    found.update(from_genus)
    state.used.update(found)
    state.from_genus.update(from_genus)
    return found


@dataclass(frozen=True)
class FishBaseData:
    index: FishBaseIndex
    fetched: str  # 各表的檔案日期 (一天或「起~迄」)


def load_fishbase(
    downloads: Path, log: RequestLog, offline: bool, version: str = FISHBASE_VERSION
) -> FishBaseData:
    """下載 (或用快取) FishBase 的四張表並建立查詢表; 讀 parquet 需要 pyarrow

    Raises:
        UpdateError: 沒有安裝 pyarrow (訊息寫明怎麼裝)、離線而沒有快取、下載失敗
    """
    if importlib.util.find_spec("pyarrow") is None:
        raise UpdateError(tr(NEED_PYARROW))
    tables: dict[str, list[dict[str, Any]]] = {}
    dates: list[str] = []
    for table, columns in FISHBASE_TABLES.items():
        got = ensure_download(
            FISHBASE_URL.format(version=version, table=table),
            downloads / "fishbase" / version / f"{table}.parquet",
            log,
            offline,
        )
        frame = pd.read_parquet(got.path, columns=list(columns))
        tables[table] = frame.to_dict("records")
        dates.append(got.last_modified)
    index = build_fishbase_index(
        tables["species"], tables["families"], tables["synonyms"], tables["genera"], version
    )
    dates.sort()
    return FishBaseData(index, "~".join(dict.fromkeys([dates[0], dates[-1]])))


def fetch_fishdb(
    cache_dir: Path,
    log: RequestLog,
    offline: bool,
    sleep: Callable[[float], None] = time.sleep,
    now: datetime | None = None,
) -> tuple[str, list[dict[str, str]]]:
    """臺灣魚類資料庫的整份魚類名錄: (最早一頁的取得日期, 各列)

    先取第 0 頁得知總頁數, 再取其餘各頁; 有快取、可續跑。
    """
    cache = NameCache(cache_dir / "fishdb.jsonl")
    first = fetch_named(["0"], cache, log, FISHDB_SPEC, offline, sleep, now)["0"]
    pages = [str(number) for number in range(int(first[1]["last_page"]) + 1)]
    fetched = fetch_named(pages, cache, log, FISHDB_SPEC, offline, sleep, now)
    rows = [row for page in pages for row in fetched[page][1]["rows"]]
    return min(date for date, _ in fetched.values()), rows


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
            raise UpdateError(
                tr("DwC-A 內容不符預期（缺 taxon.txt 或 eml.xml）：{path}", path=path)
            )
        eml = archive.read("eml.xml").decode("utf-8")
        with archive.open("taxon.txt") as raw:
            text = io.TextIOWrapper(raw, encoding="utf-8", newline="")
            reader = csv.DictReader(text, delimiter="\t", quoting=csv.QUOTE_NONE)
            rows = [dict(row) for row in reader if row.get("class") in FISH_CLASSES]
    version = re.search(r'packageId="[^"]*/v([\d.]+)"', eml)
    released = re.search(r"<pubDate>\s*(\S+)\s*</pubDate>", eml)
    if not version or not released:
        raise UpdateError(tr("DwC-A 的 eml.xml 讀不到版本或發布日期：{path}", path=path))
    return TaicolArchive(rows, version.group(1), released.group(1))


def _dmp_fields(raw: bytes) -> list[str]:
    return raw.decode("utf-8").rstrip("\n").removesuffix("\t|").split("\t|\t")


def read_taxdump(
    path: Path,
) -> tuple[dict[int, int], dict[int, str], dict[int, str], set[int]]:
    """讀 taxdump.tar.gz 的 nodes.dmp 與 names.dmp (串流讀取, 不解壓到磁碟)

    Returns:
        (parent, rank, name_of, roots): parent 含所有節點; rank 只留 genus、family、species、
        subspecies; name_of 只留 genus、family 與魚類各綱; roots 是魚類各綱 taxid。
    """
    parent: dict[int, int] = {}
    rank: dict[int, str] = {}
    with tarfile.open(path, "r:gz") as tar:
        member = tar.extractfile("nodes.dmp")
        if member is None:
            raise UpdateError(tr("taxdump 缺少 nodes.dmp：{path}", path=path))
        for raw in member:
            fields = _dmp_fields(raw)
            taxid = int(fields[0])
            parent[taxid] = int(fields[1])
            if fields[2] in NCBI_KEPT_RANKS:
                rank[taxid] = fields[2]
    name_of: dict[int, str] = {}
    root_ids: dict[str, list[int]] = defaultdict(list)
    with tarfile.open(path, "r:gz") as tar:
        member = tar.extractfile("names.dmp")
        if member is None:
            raise UpdateError(tr("taxdump 缺少 names.dmp：{path}", path=path))
        for raw in member:
            fields = _dmp_fields(raw)
            if fields[3] != SCIENTIFIC_NAME_CLASS:
                continue
            taxid = int(fields[0])
            if rank.get(taxid) in (NCBI_RANK_GENUS, NCBI_RANK_FAMILY):
                name_of[taxid] = fields[1]
            if fields[1] in NCBI_FISH_ROOT_NAMES:
                root_ids[fields[1]].append(taxid)
                name_of[taxid] = fields[1]
    return parent, rank, name_of, find_fish_roots(root_ids)


def fish_species_taxids(
    parent: Mapping[int, int], rank: Mapping[int, str], roots: set[int]
) -> set[int]:
    """魚類各綱底下 rank 為 species 或 subspecies 的節點 (往上走到魚類各綱才算)"""
    in_fish: dict[int, bool] = {}

    def is_fish(taxid: int) -> bool:
        path: list[int] = []
        node, found = taxid, False
        for _ in range(100):  # 上限只為防止資料損壞時的無窮迴圈
            if node in in_fish:
                found = in_fish[node]
                break
            path.append(node)
            if node in roots:
                found = True
                break
            up = parent.get(node)
            if up is None or up == node:
                break
            node = up
        for visited in path:
            in_fish[visited] = found
        return found

    return {
        taxid
        for taxid, node_rank in rank.items()
        if node_rank in (NCBI_RANK_SPECIES, NCBI_RANK_SUBSPECIES) and is_fish(taxid)
    }


def fish_species_families(
    parent: Mapping[int, int],
    rank: Mapping[int, str],
    name_of: Mapping[int, str],
    taxids: Iterable[int],
) -> dict[int, str]:
    """各節點沿 lineage 往上找到的第一個 family 的名稱 (找不到的不在結果裡)"""
    families: dict[int, str] = {}
    for taxid in taxids:
        node = taxid
        for _ in range(100):  # 上限只為防止資料損壞時的無窮迴圈
            up = parent.get(node)
            if up is None or up == node:
                break
            node = up
            if rank.get(node) == NCBI_RANK_FAMILY:
                if node in name_of:
                    families[taxid] = clean_family(name_of[node])
                break
    return families


def read_ncbi_names(path: Path, taxids: set[int], families: Mapping[int, str]) -> list[NcbiNode]:
    """names.dmp 裡指定節點的所有名稱 (名稱, 名稱類別); 名稱類別的過濾留給 _add_ncbi_synonyms"""
    names: dict[int, list[tuple[str, str]]] = defaultdict(list)
    with tarfile.open(path, "r:gz") as tar:
        member = tar.extractfile("names.dmp")
        if member is None:
            raise UpdateError(tr("taxdump 缺少 names.dmp：{path}", path=path))
        for raw in member:
            fields = _dmp_fields(raw)
            taxid = int(fields[0])
            if taxid in taxids:
                names[taxid].append((fields[1], fields[3]))
    return [
        NcbiNode(taxid, tuple(items), families.get(taxid, ""))
        for taxid, items in sorted(names.items())
    ]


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
    """changes.csv、review.csv、skipped.csv (欄名與原因文字依目前語言)

    review.csv 依差異類型 (REVIEW_KINDS 的順序) 排序; 「兩欄的意思」寫出「目前的值」與「比對的值」各是什麼。
    """
    work_dir.mkdir(parents=True, exist_ok=True)
    _write_csv(
        work_dir / "changes.csv",
        [tr("學名"), tr("欄位"), tr("舊值"), tr("新值"), tr("原因"), tr("來源")],
        [[c.name, tr(c.column), c.old, c.new, tr(c.reason), c.source] for c in result.changes],
    )
    order = {kind: index for index, (kind, _, _) in enumerate(REVIEW_KINDS)}
    meaning = {
        kind: tr(SEP).join(tr(label) for label in (current, other) if label)
        for kind, current, other in REVIEW_KINDS
    }
    _write_csv(
        work_dir / "review.csv",
        [tr("差異類型"), tr("名稱"), tr("目前的值"), tr("比對的值"), tr("兩欄的意思"), tr("備註")],
        [
            [tr(r.kind), r.name, r.current, r.other, meaning.get(r.kind, ""), r.note]
            for r in sorted(result.review, key=lambda r: (order.get(r.kind, len(order)), r.name))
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


def review_counts(review: Iterable[ReviewItem]) -> list[str]:
    """summary.txt 的「review.csv 各分類筆數」各行 (已 tr; 依 REVIEW_KINDS 的順序, 0 筆的也列出)"""
    counts = Counter(item.kind for item in review)
    return [
        tr("  {kind}：{count}", kind=tr(kind), count=counts.get(kind, 0))
        for kind, _, _ in REVIEW_KINDS
    ]


def format_summary(stats: Mapping[str, int], extra: list[str]) -> str:
    """summary.txt 的內容"""
    lines = [tr(label, count=stats.get(key, 0)) for key, label in SUMMARY_LINES]
    with_cn = stats.get("genus_with_family_cn", 0)
    genus = stats.get("genus_rows", 0)
    ratio = f"{with_cn / genus:.1%}" if genus else tr("無資料")
    lines.append(tr("屬表有科中文名的比例：{ratio}", ratio=ratio))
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


def read_old_genus(path: Path) -> list[dict[str, str]]:
    """讀舊表的 genus 工作表 (沒有這個工作表或欄位不齊時是空清單; 實驗室原表就沒有)"""
    sheets = pd.read_excel(
        path, sheet_name=None, dtype=str, keep_default_na=False, engine="openpyxl"
    )
    frame = sheets.get(SHEET_GENUS)
    if frame is None or any(c not in frame.columns for c in GENUS_COLUMNS):
        return []
    return [
        {column: str(value) for column, value in record.items()}
        for record in frame.loc[:, list(GENUS_COLUMNS)].to_dict("records")
    ]


def read_old_table(path: Path) -> list[dict[str, str]]:
    """讀舊表的第一個工作表; 欄位必須與 REF_COLUMNS 一致"""
    frame = pd.read_excel(path, sheet_name=0, dtype=str, keep_default_na=False, engine="openpyxl")
    missing = [c for c in REF_COLUMNS if c not in frame.columns]
    if missing:
        raise UpdateError(
            tr("舊表缺少欄位 {columns}：{path}", columns=", ".join(missing), path=path)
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
        description=tr(
            "更新中文名對照表（不覆蓋舊檔，另存新版）。讀 FishBase 需要 pyarrow："
            "uv run --group ref python scripts/update_ref.py"
        )
    )
    parser.add_argument(
        "--old", help=tr("舊表路徑（預設：ref/ 中最新的 ref_*.xlsx；建議用實驗室原表）")
    )
    parser.add_argument("--output", help=tr("新對照表路徑（預設：ref/ref_<今天日期>.xlsx）"))
    parser.add_argument(
        "--work-dir",
        default=str(get_app_root() / "logs" / "ref_update"),
        help=tr("下載快取與報告的位置（預設：app/logs/ref_update/）"),
    )
    parser.add_argument("--offline", action="store_true", help=tr("只用快取，不連網"))
    parser.add_argument(
        "--fetch-ecof",
        action="store_true",
        help=tr(
            "查詢 ECoF 快取沒有的學名（預設只用既有快取）：先按屬查，判定不了的才按種查，間隔 5 秒。"
            "2026-12-13 曾在約 1,000 個請求後被擋數小時；被擋時腳本會停下，不要繞過"
        ),
    )
    return parser.parse_args(argv)


def _date_range(dates: Iterable[str]) -> str:
    """取得日期的範圍 (一天或「起~迄」); 沒有就是空字串"""
    found = sorted({d for d in dates if d})
    return "~".join(dict.fromkeys([found[0], found[-1]])) if found else ""


@dataclass(frozen=True)
class RunInfo:
    """about 與 summary 要寫的各來源版本、取得日期與這次執行的狀態"""

    taicol: str = ""
    taicol_family: str = ""
    fishdb: str = ""
    fishbase: str = ""
    ncbi: str = ""
    ecof_fetched: str = ""
    worms_fetched: str = ""
    ecof_fetch: bool = False
    ecof_stopped: str = ""
    ecof_from_genus: int = 0  # 由屬頁重組出紀錄的學名數
    ecof_genus_synonyms: int = 0  # 其中判定為異名的 (沒有按種查確認)


def ecof_status_lines(mode: FamilyMode, info: RunInfo) -> list[str]:
    """ECoF 的實情 (summary 與 about 共用, 已 tr): 用了幾個名稱、為什麼不完整、科因此依哪個來源"""
    lines = [
        tr(
            ECOF_COVERAGE,
            covered=mode.covered,
            total=mode.binomials,
            dates=info.ecof_fetched or tr("無"),
        ),
        tr(ECOF_FETCHED if info.ecof_fetch else ECOF_NOT_FETCHED),
    ]
    if info.ecof_from_genus:
        lines.append(
            tr(ECOF_FROM_GENUS, count=info.ecof_from_genus, synonyms=info.ecof_genus_synonyms)
        )
    if info.ecof_stopped:
        lines.append(info.ecof_stopped)
    lines.append(tr(FAMILY_MODE_ECOF if mode.ecof_first else FAMILY_MODE_FISHBASE))
    return lines


def about_rows(result: MergeResult, info: RunInfo) -> list[tuple[str, str]]:
    """about 工作表: 每一欄的來源順序、各來源的版本或取得日期、判定筆數"""
    s, mode = result.stats, result.mode
    return [
        ("generated_at", datetime.now().replace(microsecond=0).isoformat()),
        ("generator", GENERATOR),
        ("species_rows", str(len(result.rows))),
        ("genus_rows", str(len(result.genus_rows))),
        ("ecof", " ".join(ecof_status_lines(mode, info))),
        (
            "source_Valid_name",
            tr(
                ABOUT_VALID,
                worms=info.worms_fetched or tr("無"),
                fishbase=info.fishbase,
                ecof=s["valid_src_ecof"],
                fb=s["valid_src_fishbase"],
                w=s["valid_src_worms"],
                kept=s["valid_src_kept"],
            ),
        ),
        (
            "source_Family",
            tr(
                ABOUT_FAMILY_ECOF if mode.ecof_first else ABOUT_FAMILY_FISHBASE,
                ecof=s["family_src_ecof"],
                fb=s["family_src_fishbase"],
                genus=s["family_src_genus"],
                kept=s["family_src_kept"],
                differs=s["family_ecof_differs"],
            ),
        ),
        (
            "source_genus",
            tr(
                ABOUT_GENUS,
                ncbi=info.ncbi,
                species=s["genus_src_species"],
                fb=s["genus_src_fishbase"],
                n=s["genus_src_ncbi"],
                split=s["genus_split"],
            ),
        ),
        (
            "source_Family_cn",
            tr(
                ABOUT_FAMILY_CN,
                fishdb=info.fishdb,
                api=info.taicol_family,
                a=s["family_cn_src_fishdb"],
                b=s["family_cn_src_old"],
                c=s["family_cn_src_taicol"],
                missing=s["family_cn_missing"],
                rows=s["family_cn_missing_rows"],
            ),
        ),
        (
            "source_Scientific_name_cn",
            tr(
                ABOUT_CN,
                fishdb=info.fishdb,
                taicol=info.taicol,
                a=s["cn_src_fishdb"],
                b=s["cn_src_fishdb_valid"],
                c=s["cn_src_old"],
                d=s["cn_src_taicol"],
                none=s["cn_src_none"],
            ),
        ),
        ("source_cn_fixes", tr(ABOUT_FIXES, values=len(CN_VALUE_FIXES), rows=s["cn_fixed"])),
        (
            "source_Habitat_Distribution",
            tr(ABOUT_HABITAT, h=s["habitat_filled"], d=s["distribution_filled"]),
        ),
        (
            "source_rows",
            tr(
                ABOUT_ROWS,
                kept=s["kept_rows"],
                a=s["added_accepted"],
                b=s["added_synonym"],
                c=s["added_fishdb"],
                d=s["added_ncbi"],
                taicol=info.taicol,
                ncbi=info.ncbi,
            ),
        ),
        ("license", tr(ABOUT_LICENSE)),
    ]


def build_reference(args: argparse.Namespace) -> str:
    """執行整個更新, 回傳 summary 文字

    Raises:
        UpdateError: 無法繼續 (含 BlockedError), 或輸出前的檢查 (audit_output) 沒有通過
    """
    if args.fetch_ecof and args.offline:
        raise UpdateError(tr("--fetch-ecof 與 --offline 不能同時使用"))
    work_dir = Path(args.work_dir)
    work_dir.mkdir(parents=True, exist_ok=True)
    old_path = Path(args.old) if args.old else Path(find_latest_ref_file())
    if not old_path.is_file():
        raise UpdateError(tr("找不到舊對照表：{path}", path=old_path))
    today = datetime.now()
    output = Path(args.output) if args.output else get_ref_dir() / f"ref_{today:%Y%m%d}.xlsx"
    if output.resolve() == old_path.resolve():
        raise UpdateError(
            tr(
                "輸出與來源是同一個檔案 ({path})：這份對照表就是今天產生的，不需要再更新；"
                "真的要重做請用 --output 指定另一個檔名",
                path=output,
            )
        )

    log = RequestLog(work_dir / "requests.log")
    downloads, cache_dir = work_dir / "downloads", work_dir / "cache"

    # 1. TaiCOL 名錄
    dwca = ensure_download(TAICOL_DWCA_URL, downloads / "taicol_dwca.zip", log, args.offline)
    archive = read_taicol_archive(dwca.path)
    lookup = build_taicol_lookup(archive.rows)
    logger.info(
        tr(
            "TaiCOL 名錄 v{version}（發布 {released}）：魚類 {rows} 列，可查學名 {names} 個",
            version=archive.version,
            released=archive.released,
            rows=len(archive.rows),
            names=len(lookup.names),
        )
    )

    # 2. 臺灣魚類資料庫魚類名錄、FishBase
    fishdb_date, fishdb_rows = fetch_fishdb(cache_dir, log, args.offline)
    fishdb, fishdb_family_cn = build_fishdb_index(fishdb_rows)
    fishbase = load_fishbase(downloads, log, args.offline)

    # 3. NCBI: 屬表的範圍、各物種的異名
    taxdump = ensure_download(NCBI_TAXDUMP_URL, downloads / "taxdump.tar.gz", log, args.offline)
    logger.info(tr("讀取 NCBI taxdump（約需一分鐘）"))
    parent, rank, name_of, roots = read_taxdump(taxdump.path)
    ncbi_genera, genus_skipped, genus_stats = build_genus_rows(parent, rank, name_of, roots)
    fish_ids = fish_species_taxids(parent, rank, roots)
    ncbi_nodes = read_ncbi_names(
        taxdump.path, fish_ids, fish_species_families(parent, rank, name_of, fish_ids)
    )
    logger.info(tr("NCBI 魚類物種與亞種節點：{count} 個", count=len(ncbi_nodes)))

    # 4. 合併
    taicol_label = tr(
        "TaiCOL 名錄 v{version} ({released})", version=archive.version, released=archive.released
    )
    fishdb_label = tr("{source}（{date} 取得）", source=tr(SOURCE_FISHDB), date=fishdb_date)
    ncbi_label = tr("NCBI taxdump ({date})", date=taxdump.last_modified)
    ecof_state = EcofState(fetch=args.fetch_ecof)
    used_worms: dict[str, Verdict] = {}
    family_dates: list[str] = []

    def worms_for(names: list[str]) -> Mapping[str, Verdict]:
        verdicts = lookup_worms(names, cache_dir, log, args.offline)
        used_worms.update(verdicts)
        return verdicts

    family_not_queried: list[str] = []

    def taicol_family_for(families: list[str]) -> Mapping[str, str]:
        # 離線時只用有快取的科; 其餘留空並把科數寫進 summary (不是查無, 也不讓整個離線執行失敗)
        if args.offline:
            family_not_queried.extend(
                f for f in families if not (cache_dir / "family" / f"{f}.json").exists()
            )
            families = [f for f in families if f not in family_not_queried]
        results = fetch_family_cn(families, cache_dir / "family", log, args.offline)
        family_dates.extend(r.fetched for r in results.values())
        return {name: r.cn for name, r in results.items() if r.cn}

    result = merge_reference(
        read_old_table(old_path),
        old_genus=read_old_genus(old_path),
        sources=Sources(
            lookup=lookup,
            fishdb=fishdb,
            fishdb_family_cn=fishdb_family_cn,
            ecof_for=lambda names: ecof_records(names, cache_dir, log, ecof_state),
            fishbase=fishbase.index,
            worms_for=worms_for,
            taicol_family_cn_for=taicol_family_for,
            ncbi_nodes=ncbi_nodes,
            ncbi_genera=ncbi_genera,
            labels=SourceLabels(
                taicol=taicol_label,
                taicol_family="TaiCOL API",
                fishdb=fishdb_label,
                ncbi=ncbi_label,
            ),
        ),
    )
    result.stats.update(genus_stats)
    info = RunInfo(
        taicol=taicol_label,
        taicol_family=tr("TaiCOL API（{dates} 取得）", dates=_date_range(family_dates) or tr("無")),
        fishdb=fishdb_label,
        fishbase=tr(
            "FishBase {version}（檔案日期 {date}）",
            version=fishbase.index.version,
            date=fishbase.fetched,
        ),
        ncbi=ncbi_label,
        ecof_fetched=_date_range(date for date, _ in ecof_state.used.values()),
        worms_fetched=_date_range(v.date for v in used_worms.values()),
        ecof_fetch=args.fetch_ecof,
        ecof_stopped=ecof_state.stopped,
        ecof_from_genus=len(ecof_state.from_genus),
        ecof_genus_synonyms=sum(
            1
            for name, (_, records) in ecof_state.from_genus.items()
            if interpret_ecof(name, records).status == VERDICT_SYNONYM
        ),
    )

    # 5. 輸出 (守門沒過就不寫對照表; 報告照寫, 方便查原因)
    write_reports(work_dir, result, genus_skipped)
    dead = result.fixer.dead_entries()
    offline_missing = _detail_note(SOURCE_WORMS, tr(DETAIL_OFFLINE_MISSING))
    extra = [
        tr("review.csv 各分類筆數："),
        *review_counts(result.review),
        *ecof_status_lines(result.mode, info),
        tr(
            "TaiCOL 名錄：v{version}，發布 {released}",
            version=archive.version,
            released=archive.released,
        ),
        info.fishbase,
        fishdb_label,
        tr("NCBI taxdump 日期：{date}", date=taxdump.last_modified),
        tr(
            "WoRMS：離線而快取沒有、因此沒有判定的名稱 {count} 個",
            count=sum(1 for v in used_worms.values() if v.note == offline_missing),
        ),
        tr(
            "TaiCOL 科中文名：離線而快取沒有、因此沒有查詢的科 {count} 個",
            count=len(family_not_queried),
        ),
        tr(
            "沒有科中文名的科：{families}", families=", ".join(result.family_cn.missing) or tr("無")
        ),
        tr("用字更正清單沒有命中的條目：{entries}", entries=", ".join(dead) or tr("無")),
        tr(
            "逐列查證清單沒有作用的條目：{entries}",
            entries=", ".join(result.dead_row_fixes) or tr("無"),
        ),
        *[
            tr(
                "對 {host} 的請求：本次 {run} 個（累計 {total} 個）",
                host=host,
                run=log.this_run[host],
                total=log.total(host),
            )
            for host in sorted(set(log.before) | set(log.this_run))
        ],
    ]
    if result.problems:
        extra += [tr("輸出前的檢查沒有通過：{count} 項", count=len(result.problems))]
        extra += result.problems
    else:
        extra.append(tr("輸出：{path}", path=output))
    summary = format_summary(result.stats, extra)
    (work_dir / "summary.txt").write_text(summary, encoding="utf-8-sig")
    if result.problems:
        raise UpdateError(
            tr(
                "輸出前的檢查沒有通過（{count} 項，例：{first}）；沒有寫出對照表，明細見 {path}",
                count=len(result.problems),
                first=result.problems[0],
                path=work_dir / "summary.txt",
            )
        )
    write_workbook(output, result.rows, result.genus_rows, about_rows(result, info))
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
        logger.error(tr("對方拒絕請求，已停止：{error}", error=e))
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
