"""中文名對照表 (ref) 更新腳本

Rebuild the Chinese-name reference table (ref) from TaiCOL and NCBI Taxonomy.

為什麼需要更新: 學名、歸屬的科與中文名會隨分類修訂而過時, 而 BLAST 資料庫回傳的是 NCBI 的名稱。
這支腳本由維護者或使用者定期執行 (建議一年一次), 以目前的對照表為基礎產生新版, 另存成新檔。

資料來源 (只連這五個網域, 其他網站一律不連):
    - TaiCOL 臺灣物種名錄 DwC-A (ipt.taibif.tw, CC BY 4.0): 魚類學名、有效名 / 異名、有效名的中文名、科
    - TaiCOL API (api.taicol.tw): 科的中文名 (DwC-A 沒有); 每次請求間隔 >= 1 秒, 單次執行上限 600
    - NCBI Taxonomy taxdump (ftp.ncbi.nlm.nih.gov): 屬 -> 科、各物種的異名 (BLAST 回傳的是 NCBI 的名稱);
      單一連線、可續傳
    - WoRMS (www.marinespecies.org): 現行有效名; 一次 50 個名稱, 間隔 >= 1 秒, 單次執行上限 300
    - GBIF Backbone (api.gbif.org): WoRMS 查不到時的有效名; 一次一個, 間隔 >= 0.5 秒, 單次執行上限 3000

合併規則 (build_reference 與其下的純函式, tests/test_update_ref.py 逐條測試):
    - 舊表每一列都保留; 新的學名 (有效名與異名各一列) 只新增不覆蓋
    - 物種中文名以 TaiCOL 為準: 與舊值不同就採用 TaiCOL (舊值記在 changes.csv); TaiCOL 沒有時保留舊值
    - Valid_name 依序採用 WoRMS、GBIF、TaiCOL (同模異名), 都沒有判定就保留舊值 (列入 review.csv)。
      中文名與科不經由國際名錄的有效名借用
    - NCBI 的異名若對得上的列都是同一個物種, 就為其餘名稱新增列
    - Habitat / Distribution 沿用舊值, 新增列留空

用法 / Usage:
    uv run python scripts/update_ref.py                  # 以 ref/ 裡最新的對照表為基礎, 另存 ref/ref_<今天>.xlsx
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
import html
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
# WoRMS / GBIF 的有效名只收「屬名 種小名 (亞種名)」的學名本體
SPECIES_NAME = re.compile(r"[A-Z][a-z]+(?: [a-z][a-z-]*){1,2}")

# --- 國際名錄 (WoRMS / GBIF) ---
# 魚類的 class: TaiCOL 的四個, 加上 WoRMS / GBIF 對輻鰭魚的稱呼 (Teleostei 等) 與其他魚類各綱。
# 兩個來源都要求 phylum 是 Chordata; 這個清單只用來排除同名的非魚類紀錄。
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
SOURCE_WORMS, SOURCE_GBIF = "WoRMS", "GBIF"
WORMS_HOST, GBIF_HOST = "www.marinespecies.org", "api.gbif.org"
WORMS_URL = "https://www.marinespecies.org/rest/AphiaRecordsByMatchNames?{names}&marine_only=false"
GBIF_URL = "https://api.gbif.org/v1/species/match?name={name}&strict=true"
WORMS_BATCH = 50  # 單次請求的名稱數 (WoRMS 的上限)
WORMS_MIN_INTERVAL = 1.2  # 秒; 規定至少 1 秒
MAX_WORMS_REQUESTS = 300  # 單次執行對 WoRMS 的請求上限
GBIF_MIN_INTERVAL = 0.6  # 秒; 規定至少 0.5 秒
MAX_GBIF_REQUESTS = 3000  # 單次執行對 GBIF 的請求上限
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
GBIF_SYNONYM_STATUSES = frozenset({"SYNONYM", "HETEROTYPIC_SYNONYM", "HOMOTYPIC_SYNONYM"})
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
GBIF_FIELDS = ("matchType", "status", "rank", "canonicalName", "phylum", "class", "species")
VERDICT_ACCEPTED, VERDICT_SYNONYM, VERDICT_NONE = "accepted", "synonym", "none"

# --- Eschmeyer's Catalog of Fishes (ECoF, 加州科學院): 科與有效名的第一順位 (使用者 2026-12-13 指定) ---
# 沒有整包下載也沒有 API, 只能逐一查物種頁。首頁對腳本的規定 (2026-12-13 讀到): 每 2 秒最多 1 個請求、
# 同時只跑一份、不可從 VPN 或租用的雲端主機連線 (那些位址整批封鎖, 無法解除)。
# 查詢只認「原始組合」與「現行組合」; 其他組合 (例: Chelon affinis, 原始 Mugil、現行 Planiliza) 查無。
SOURCE_ECOF = "ECoF"
ECOF_HOST = "researcharchive.calacademy.org"
ECOF_URL = (
    "https://researcharchive.calacademy.org/research/ichthyology/catalog/fishcatget.asp"
    "?tbl=species&genus={genus}&species={species}"
)
ECOF_MIN_INTERVAL = 2.5  # 秒; 規定至少 2 秒
MAX_ECOF_REQUESTS = 9000  # 對照表約 6,700 個學名, 超過代表有東西不對
ECOF_NAME = re.compile(r"[A-Z][a-z]+ [a-z-]+")  # 只送二名法的學名 (亞種、cf.、sp. 不送)
ECOF_MARKER = "Species related to"  # 正常的結果頁 (含查無) 一定有; 沒有就是被擋或改版
# --- 臺灣魚類資料庫 (中研院): 物種中文名的第一順位 (使用者 2026-12-13 指定, 並同意以慢速取得) ---
# 只讀「魚類名錄」的分頁清單 (每頁 25 筆, 約 142 頁), 不逐一開物種頁, 也不用 robots.txt 禁止的 /search/。
SOURCE_FISHDB = N_("臺灣魚類資料庫")
FISHDB_HOST = "fishdb.sinica.edu.tw"
FISHDB_URL = "https://fishdb.sinica.edu.tw/taxalist?page={page}"
FISHDB_MIN_INTERVAL = 11.0  # 秒; robots.txt 的 Crawl-delay 是 10
MAX_FISHDB_REQUESTS = 400  # 名錄約 142 頁, 超過代表有東西不對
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
REASON_NAME_NORMALIZED = N_("學名正規化（去頭尾空白、特殊空白換成一般空白、多重空白壓成一個）")
REASON_DUP_DROPPED = N_("正規化後與另一列的學名重複，保留資訊較完整的一列，這一列捨棄")
REASON_DUP_KEPT = N_("正規化後與另一列的學名重複，這一列資訊較完整而保留")
REASON_STRIP = N_("去除前後空白")
REASON_CN_EMPTY = N_("舊表中文名空白，採用 TaiCOL")
REASON_CN_PUA = N_("舊表中文名含私用區壞字，採用 TaiCOL")
REASON_CN_TAICOL = N_("中文名採用 TaiCOL")
REASON_VALID_FILL = N_("TaiCOL 判定此學名是異名，填入現行有效名")
REASON_VALID_UPDATE = N_("舊表有效名與 TaiCOL 不同，採用 TaiCOL")
REASON_VALID_SELF = N_("有效名與學名相同，依舊表慣例留空")
REASON_VALID_INTL = N_("有效名依國際名錄")
REASON_VALID_INTL_ACCEPTED = N_("國際名錄視為有效名，有效名留空")
REASON_FAMILY_UPDATE = N_("科與 TaiCOL 不同，採用 TaiCOL")
REASON_FAMILY_CN_UPDATE = N_("科中文名與 TaiCOL 不同，採用 TaiCOL")
REASON_FAMILY_CN_CLEARED = N_(
    "科已改為 TaiCOL 的科，但 TaiCOL 沒有該科的中文名；舊中文名屬於舊的科，故清空"
)
REASON_ADDED_ACCEPTED = N_("新增：TaiCOL 的有效名，舊表沒有")
REASON_ADDED_SYNONYM = N_("新增：TaiCOL 的異名，舊表沒有（中文名取自其有效名）")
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
DIFF_INTL_MISSING = N_("國際名錄查無")
DIFF_FAMILY_NCBI = N_("科與 NCBI 不同")
SKIP_NCBI_FAMILY = DIFF_FAMILY_NCBI  # 補列時略過與 review 列出, 用同一個字串
DETAIL_NOT_FOUND = N_("查無")
DETAIL_NOT_EXACT = N_("沒有完全比對的紀錄")
DETAIL_NOT_FISH = N_("只有非魚類的紀錄")
DETAIL_INCONSISTENT = N_("同名多筆，有效名不一致")
DETAIL_STATUS = N_("狀態為 {status}")
DETAIL_NO_VALID = N_("是異名但沒有可用的有效名")
DETAIL_SUBSPECIES = N_("非物種階層的異名，無法取得有效名")
DETAIL_NOT_SENT = N_("名稱格式不送出查詢")
NOTE_SOURCE_DETAIL = N_("{source}: {detail}")
NOTE_TAICOL_ACCEPTED = N_("TaiCOL 視為有效名，保留舊有效名")
KIND_TAICOL = N_("TaiCOL 名錄")
KIND_NCBI = N_("NCBI 分類")

# summary.txt 的各行: (統計鍵, 說明); 順序即輸出順序
SUMMARY_LINES = (
    ("old_rows", N_("舊表列數：{count}")),
    ("kept_rows", N_("輸出的舊表列（全部保留，正規化後重複者除外）：{count}")),
    ("dup_dropped", N_("學名正規化後重複而捨棄的列：{count}")),
    ("name_normalized", N_("學名經過正規化的列：{count}")),
    ("cn_same", N_("中文名與 TaiCOL 相同（不動）：{count}")),
    ("cn_adopted_empty", N_("中文名採用 TaiCOL（舊表空白）：{count}")),
    ("cn_adopted_pua", N_("中文名採用 TaiCOL（舊表含私用區壞字）：{count}")),
    ("cn_replaced", N_("中文名採用 TaiCOL（與舊值不同）：{count}")),
    ("cn_taicol_missing", N_("TaiCOL 查得到但沒有中文名（中文名不動）：{count}")),
    ("valid_src_worms", N_("有效名依 WoRMS 判定的列：{count}")),
    ("valid_src_gbif", N_("有效名依 GBIF 判定的列：{count}")),
    ("valid_src_taicol", N_("有效名依 TaiCOL 判定的列：{count}")),
    ("valid_src_kept", N_("有效名沿用舊值的列（國際名錄與 TaiCOL 都沒有判定）：{count}")),
    ("valid_changed", N_("有效名有變動的列：{count}")),
    ("valid_blanked", N_("有效名與學名相同而清空：{count}")),
    ("old_valid_acc_total", N_("舊表有有效名而 TaiCOL 視為有效名：{count}")),
    ("old_valid_acc_worms_cleared", N_("  其中 WoRMS 視為有效名，有效名清空：{count}")),
    ("old_valid_acc_worms_confirmed", N_("  其中 WoRMS 判定為異名，有效名與舊值相同：{count}")),
    ("old_valid_acc_worms_replaced", N_("  其中 WoRMS 判定為異名，有效名與舊值不同：{count}")),
    ("old_valid_acc_gbif_cleared", N_("  其中 GBIF 視為有效名，有效名清空：{count}")),
    ("old_valid_acc_gbif_confirmed", N_("  其中 GBIF 判定為異名，有效名與舊值相同：{count}")),
    ("old_valid_acc_gbif_replaced", N_("  其中 GBIF 判定為異名，有效名與舊值不同：{count}")),
    ("old_valid_acc_kept", N_("  其中國際名錄查無，保留舊值：{count}")),
    ("family_updated", N_("更新科 (Family)：{count}")),
    ("family_cn_updated", N_("更新科中文名 (Family_cn)：{count}")),
    ("family_cn_cleared", N_("科已更新但查無科中文名而清空：{count}")),
    ("whitespace_fixed", N_("科 / 科中文名 / 有效名去除前後空白：{count}")),
    ("added_accepted", N_("新增列 - TaiCOL 有效名：{count}")),
    ("added_synonym", N_("新增列 - TaiCOL 異名：{count}")),
    ("added_ncbi", N_("新增列 - NCBI 異名：{count}")),
    ("ncbi_skipped", N_("NCBI 異名未新增（見 skipped.csv）：{count}")),
    ("ncbi_skipped_family", N_("  其中科與 NCBI 不同：{count}")),
    ("homonym_skipped", N_("同名異物而未新增（見 skipped.csv）：{count}")),
    ("untrusted_skipped", N_("TaiCOL 標為 invalid 而不採用（見 skipped.csv）：{count}")),
    ("ambiguous_skipped", N_("無法判定而未新增（見 skipped.csv）：{count}")),
    ("not_in_source", N_("舊表有、來源查無的列（原樣保留）：{count}")),
    ("ambiguous_old", N_("舊表的列對到無法判定的名稱（原樣保留）：{count}")),
    ("species_rows", N_("新表物種列數：{count}")),
    ("species_with_cn", N_("新表有物種中文名的列：{count}")),
    ("family_ncbi_diff", N_("科與 NCBI 不同（只列出，不改；review.csv）：{count}")),
    ("family_ncbi_diff_taicol", N_("  其中 TaiCOL 查得到：{count}")),
    ("family_ncbi_diff_source_missing", N_("  其中來源查無：{count}")),
    ("review_rows", N_("待確認 (review.csv)：{count}")),
    ("genus_rows", N_("屬表列數：{count}")),
    ("genus_with_family_cn", N_("屬表有科中文名的列：{count}")),
    ("genus_conflict", N_("屬名對到多個科而不收錄：{count}")),
    ("genus_no_family", N_("屬沒有 family 階層而不收錄：{count}")),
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
    cn: str  # 這一列目前的中文名
    taicol_cn: str
    kind: str  # DIFF_* 常數
    note: str = ""


@dataclass(frozen=True)
class Verdict:
    """國際名錄 (WoRMS / GBIF) 對一個學名的判定

    status 是 VERDICT_ACCEPTED (被接受的名稱)、VERDICT_SYNONYM (異名, valid_name 是有效名) 或
    VERDICT_NONE (查無或無法判定; note 寫原因)。source / date 是判定所依的來源與取得日期。
    """

    status: str
    valid_name: str = ""
    source: str = ""
    date: str = ""
    note: str = ""


@dataclass(frozen=True)
class NcbiNode:
    """NCBI 的一個魚類物種 / 亞種節點與它的所有名稱 (名稱, 名稱類別)"""

    taxid: int
    names: tuple[tuple[str, str], ...]
    family: str = ""  # 沿 lineage 找到的 family 名稱; 找不到是空字串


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
    ncbi_nodes: Iterable[NcbiNode] = (),
    ncbi_source: str = "",
    verdicts_for: Callable[[list[str]], Mapping[str, Verdict]] | None = None,
    genus_family: Mapping[str, str] | None = None,
) -> MergeResult:
    """依規則把舊表、TaiCOL、NCBI 異名與國際名錄合併成新表 (純函式: 不讀檔、不連網)

    Args:
        old_rows: 舊表的列 (欄名見 REF_COLUMNS, 值都是字串, 空白為 "")。
        lookup: build_taicol_lookup 的結果。
        family_cn: 科 (拉丁名) → 科中文名; 沒有的科不在表中。
        taicol_source / family_source / ncbi_source: 寫進 changes.csv 的「來源」欄。
        ncbi_nodes: NCBI 的魚類物種節點; 用來為 NCBI 的異名新增列。
        verdicts_for: 給學名清單、回傳各名稱的 Verdict (讀取快取或查詢 WoRMS / GBIF)。
            None 代表不使用國際名錄: 有效名只依 TaiCOL, 也不產生「國際名錄查無」的待確認項。
        genus_family: 屬 → NCBI 的科 (genus 表)。列的科與它不同時只列入 review, 不改資料。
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

    # 2. 逐列與 TaiCOL 比對 (中文名、科; 有效名在第 5 步決定)
    for row in kept:
        _merge_row(row, lookup, family_cn, taicol_source, family_source, changes, stats)

    # 3. 新增舊表沒有的學名 (有效名與異名各一列; 有效名欄在第 5 步填)
    existing = {row["Scientific_name"] for row in kept}
    added: list[dict[str, str]] = []
    for name, info in sorted(lookup.names.items()):
        if name in existing:
            continue
        row = dict.fromkeys(REF_COLUMNS, "")
        row.update(
            Family=info.family,
            Family_cn=family_cn.get(info.family, ""),
            Scientific_name=name,
            Scientific_name_cn=info.cn,
        )
        added.append(row)
        key = "added_synonym" if info.status == "synonym" else "added_accepted"
        stats[key] += 1
        reason = REASON_ADDED_SYNONYM if info.status == "synonym" else REASON_ADDED_ACCEPTED
        summary = " | ".join(v for v in (row["Family"], row["Scientific_name_cn"]) if v)
        changes.append(Change(name, COL_WHOLE_ROW, "", summary, reason, taicol_source))

    # 4. NCBI 的異名: BLAST 回傳的是 NCBI 的名稱, 不在表裡就對不到
    added_ncbi = _add_ncbi_synonyms(
        [*kept, *added], lookup, ncbi_nodes, ncbi_source, changes, skipped, stats
    )

    # 5. 有效名 (含新增的列)
    all_rows = [*kept, *added, *added_ncbi]
    _decide_valid_names(all_rows, lookup, verdicts_for, taicol_source, changes, review, stats)

    _review_family_vs_ncbi(all_rows, lookup, genus_family or {}, review, stats)

    rows = sorted(all_rows, key=lambda r: (r["Family"], r["Scientific_name"]))
    stats["species_rows"] = len(rows)
    stats["species_with_cn"] = sum(1 for r in rows if r["Scientific_name_cn"].strip())
    stats["review_rows"] = len(review)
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
        return

    # 物種中文名以 TaiCOL 為準: 與舊值不同就採用 TaiCOL (舊值留在 changes.csv); TaiCOL 沒有就不動
    old_cn, new_cn = row["Scientific_name_cn"].strip(), info.cn
    if not new_cn:
        stats["cn_taicol_missing"] += 1
    elif old_cn == new_cn:
        stats["cn_same"] += 1
    else:
        if not old_cn:
            stats["cn_adopted_empty"] += 1
            reason = REASON_CN_EMPTY
        elif has_private_use(old_cn):
            stats["cn_adopted_pua"] += 1
            reason = REASON_CN_PUA
        else:
            stats["cn_replaced"] += 1
            reason = REASON_CN_TAICOL
        _set_cell(row, "Scientific_name_cn", new_cn, reason, taicol_source, changes)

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


def is_ncbi_species_name(name: str) -> bool:
    """是不是「Genus species」或「Genus species subspecies」: 只有字母、全小寫種小名、不是 sp. / cf. 等記號"""
    return bool(NCBI_SPECIES_NAME.fullmatch(name)) and not (
        set(name.split()[1:]) & NCBI_NOT_EPITHETS
    )


def _review_family_vs_ncbi(
    rows: list[dict[str, str]],
    lookup: Lookup,
    genus_family: Mapping[str, str],
    review: list[ReviewItem],
    stats: Counter[str],
) -> None:
    """列的科與 NCBI 對該屬的科不同時列入 review (只列出, 不改資料)

    TaiCOL 與 NCBI 的科本來就有不同 (例: Scaridae 與 Labridae), 所以交給人看。分開統計
    TaiCOL 查得到的列與來源查無的列 (後者的科只來自舊表)。
    """
    for row in rows:
        name = row["Scientific_name"]
        ncbi_family = genus_family.get(name.split(" ")[0], "")
        if not ncbi_family or row["Family"] == ncbi_family:
            continue
        in_taicol = name in lookup.names and name not in lookup.ambiguous
        stats["family_ncbi_diff"] += 1
        stats["family_ncbi_diff_taicol" if in_taicol else "family_ncbi_diff_source_missing"] += 1
        review.append(
            ReviewItem(
                name,
                row["Valid_name"] or name,
                visible(row["Scientific_name_cn"]),
                "",
                DIFF_FAMILY_NCBI,
                f"Family={row['Family']}; NCBI={ncbi_family}",
            )
        )


def _add_ncbi_synonyms(
    rows: list[dict[str, str]],
    lookup: Lookup,
    nodes: Iterable[NcbiNode],
    source: str,
    changes: list[Change],
    skipped: list[tuple[str, str, str, str]],
    stats: Counter[str],
) -> list[dict[str, str]]:
    """為 NCBI 節點「不在表裡」的名稱新增列, 回傳新增的列

    只有名稱類別在 NCBI_NAME_CLASSES、而且符合 is_ncbi_species_name 的名稱才算。節點的名稱有對得上
    表裡的列, 而且那些列的中文名相同 (非空白)、科相同, 才確定是同一個物種; 其餘名稱複製那些列的
    科、科中文名與中文名。節點沿 lineage 找到的科必須與對得上的列的科相同 (名稱字串相同可能是
    同名異物; 找不到科也不新增)。對得上的列必須全部是 TaiCOL 查得到的 (中文名與科是 TaiCOL 的); 只有舊表有的
    列不可靠 (科可能是錯的), 對到它們就不新增, 就算其他對得上的列一致也一樣。不一致就不新增 (記入 skipped); 同一個名稱出現在多個節點、內容不同時也不新增。
    """
    by_name = {row["Scientific_name"]: row for row in rows}
    proposals: dict[str, dict[tuple[str, str, str], list[str]]] = defaultdict(
        lambda: defaultdict(list)
    )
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
        profiles = {(row["Scientific_name_cn"].strip(), row["Family"].strip()) for row in matched}
        family_cns = {row["Family_cn"] for row in matched if row["Family_cn"]}
        reason = None
        if not_in_taicol:
            reason = SKIP_NCBI_NOT_IN_TAICOL
        elif len(profiles) > 1 or len(family_cns) > 1:
            reason = SKIP_NCBI_MISMATCH
        elif not all(next(iter(profiles))):
            reason = SKIP_NCBI_NO_CN
        elif next(iter(profiles))[1] != node.family:
            # 名稱字串相同不代表是同一種魚 (同名異物): NCBI 節點的科要與對得上的列相同才確定
            reason = SKIP_NCBI_FAMILY
            detail = f"{detail}; Family={next(iter(profiles))[1]}; NCBI={node.family}"
            stats["ncbi_skipped_family"] += len(candidates)
        if reason is not None:
            for name in candidates:
                stats["ncbi_skipped"] += 1
                skipped.append((str(KIND_NCBI), name, reason, detail))
            continue
        cn, family = next(iter(profiles))
        profile = (cn, family, next(iter(family_cns), ""))
        for name in candidates:
            proposals[name][profile].append(detail)

    added: list[dict[str, str]] = []
    for name in sorted(proposals):
        found = proposals[name]
        if len(found) > 1:
            stats["ncbi_skipped"] += 1
            detail = " / ".join(f"{cn}|{family}" for cn, family, _ in sorted(found))
            skipped.append((str(KIND_NCBI), name, SKIP_NCBI_MULTI_NODE, detail))
            continue
        ((cn, family, family_cn),) = found
        row = dict.fromkeys(REF_COLUMNS, "")
        row.update(Family=family, Family_cn=family_cn, Scientific_name=name, Scientific_name_cn=cn)
        added.append(row)
        stats["added_ncbi"] += 1
        summary = " | ".join(v for v in (family, cn) if v)
        changes.append(Change(name, COL_WHOLE_ROW, "", summary, REASON_ADDED_NCBI, source))
    return added


def _decide_valid_names(
    rows: list[dict[str, str]],
    lookup: Lookup,
    verdicts_for: Callable[[list[str]], Mapping[str, Verdict]] | None,
    taicol_source: str,
    changes: list[Change],
    review: list[ReviewItem],
    stats: Counter[str],
) -> None:
    """決定每一列的 Valid_name: 國際名錄 (WoRMS, 其次 GBIF) > TaiCOL (同模異名才填) > 保留舊值

    Valid_name 只是顯示用: 這裡不動中文名與科, 也不借用有效名的中文名與科。查不到不等於被接受,
    所以國際名錄沒有判定時絕不清空舊值, 並列入 review。
    """
    verdicts = verdicts_for([row["Scientific_name"] for row in rows]) if verdicts_for else None
    for row in rows:
        name, old = row["Scientific_name"], row["Valid_name"]
        info = None if name in lookup.ambiguous else lookup.names.get(name)
        verdict = verdicts.get(name) if verdicts is not None else None
        taicol_says_accepted = info is not None and info.status == "accepted"
        old_conflicts = taicol_says_accepted and old not in ("", name)
        if old_conflicts:
            stats["old_valid_acc_total"] += 1
        if old == name:
            stats["valid_blanked"] += 1

        if verdict is not None and verdict.status in (VERDICT_ACCEPTED, VERDICT_SYNONYM):
            source_key = "worms" if verdict.source == SOURCE_WORMS else "gbif"
            stats[f"valid_src_{source_key}"] += 1
            if verdict.status == VERDICT_ACCEPTED or verdict.valid_name == name:
                new, reason, outcome = "", REASON_VALID_INTL_ACCEPTED, "cleared"
            else:
                new, reason = verdict.valid_name, REASON_VALID_INTL
                outcome = "confirmed" if new == old else "replaced"
            if old_conflicts:
                stats[f"old_valid_acc_{source_key}_{outcome}"] += 1
            source = tr("{source}（{date} 取得）", source=verdict.source, date=verdict.date)
            _set_cell(row, "Valid_name", new, reason, source, changes)
        else:
            if info is not None and info.status == "synonym":
                stats["valid_src_taicol"] += 1
                reason = REASON_VALID_UPDATE if old else REASON_VALID_FILL
                _set_cell(row, "Valid_name", info.valid_name, reason, taicol_source, changes)
            else:
                stats["valid_src_kept"] += 1
                if old_conflicts:
                    stats["old_valid_acc_kept"] += 1
                if old == name:
                    _set_cell(row, "Valid_name", "", REASON_VALID_SELF, "", changes)
            if verdicts is not None:
                notes = [verdict.note] if verdict is not None and verdict.note else []
                if old_conflicts:
                    notes.append(tr(NOTE_TAICOL_ACCEPTED))
                if old and old != name:
                    notes.append(f"Valid_name={old}")
                review.append(
                    ReviewItem(
                        name,
                        row["Valid_name"] or name,
                        visible(row["Scientific_name_cn"]),
                        info.cn if info is not None else "",
                        DIFF_INTL_MISSING,
                        "; ".join(notes),
                    )
                )
        if row["Valid_name"] != old:
            stats["valid_changed"] += 1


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
# 國際名錄: WoRMS (主要) 與 GBIF Backbone (WoRMS 查不到時)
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


def interpret_gbif(name: str, record: dict[str, Any]) -> tuple[str, str, str]:
    """GBIF Backbone 對一個學名的紀錄 → (VERDICT_*, 有效名, 無法判定的原因)

    只採用 matchType EXACT、名稱相同、phylum 是 Chordata 且 class (有的話) 是魚類的紀錄; GBIF 對輻鰭魚
    常常沒有 class 欄, 所以沒有 class 不當成非魚類。status 只認 ACCEPTED 與單純的異名 (SYNONYM、
    HETEROTYPIC_SYNONYM、HOMOTYPIC_SYNONYM); 異名的有效名取 species 欄, 所以只處理種階層的異名。
    """
    match_type = record.get("matchType")
    if match_type in (None, "NONE"):
        return VERDICT_NONE, "", tr(DETAIL_NOT_FOUND)
    if match_type != "EXACT" or record.get("canonicalName") != name:
        return VERDICT_NONE, "", tr(DETAIL_NOT_EXACT)
    fish_class = record.get("class")
    if record.get("phylum") != FISH_PHYLUM or (fish_class and fish_class not in INTL_FISH_CLASSES):
        return VERDICT_NONE, "", tr(DETAIL_NOT_FISH)
    status = str(record.get("status") or "")
    if status == "ACCEPTED":
        return VERDICT_ACCEPTED, "", ""
    if status in GBIF_SYNONYM_STATUSES:
        if record.get("rank") != "SPECIES":
            return VERDICT_NONE, "", tr(DETAIL_SUBSPECIES)
        valid = normalize_name(str(record.get("species") or ""))
        if not SPECIES_NAME.fullmatch(valid):
            return VERDICT_NONE, "", tr(DETAIL_NO_VALID)
        return VERDICT_SYNONYM, valid, ""
    return VERDICT_NONE, "", tr(DETAIL_STATUS, status=status or "(null)")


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


def _split_gbif(payload: Any, names: list[str]) -> list[Any]:
    if not isinstance(payload, dict):
        raise UpdateError(
            tr(
                "{source} 回應的格式不符預期（請求 {count} 個名稱）",
                source=SOURCE_GBIF,
                count=len(names),
            )
        )
    return [{key: payload.get(key) for key in GBIF_FIELDS}]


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
GBIF_SPEC = SourceSpec(
    SOURCE_GBIF,
    GBIF_HOST,
    GBIF_MIN_INTERVAL,
    MAX_GBIF_REQUESTS,
    1,
    lambda names: GBIF_URL.format(name=urllib.parse.quote(names[0])),
    _split_gbif,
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


def lookup_international(
    names: Iterable[str],
    cache_dir: Path,
    log: RequestLog,
    offline: bool,
    sleep: Callable[[float], None] = time.sleep,
    now: datetime | None = None,
) -> dict[str, Verdict]:
    """各學名的 Verdict: 先查 WoRMS, 沒有判定的再查 GBIF; 都沒有判定的 status 是 VERDICT_NONE

    格式不像學名的名稱不送出請求, 直接是 VERDICT_NONE。兩個來源判定不同時以 WoRMS 為準
    (WoRMS 有判定就不再查 GBIF)。
    """
    verdicts: dict[str, Verdict] = {}
    sendable: list[str] = []
    for name in sorted(set(names)):
        if SPECIES_NAME.fullmatch(name):
            sendable.append(name)
        else:
            verdicts[name] = Verdict(VERDICT_NONE, note=tr(DETAIL_NOT_SENT))
    worms = fetch_named(
        sendable, NameCache(cache_dir / "worms.jsonl"), log, WORMS_SPEC, offline, sleep, now
    )
    notes: dict[str, str] = {}
    pending: list[str] = []
    for name in sendable:
        fetched, records = worms[name]
        status, valid, detail = interpret_worms(name, records)
        if status == VERDICT_NONE:
            pending.append(name)
            notes[name] = _detail_note(SOURCE_WORMS, detail)
        else:
            verdicts[name] = Verdict(status, valid, SOURCE_WORMS, fetched)
    gbif = fetch_named(
        pending, NameCache(cache_dir / "gbif.jsonl"), log, GBIF_SPEC, offline, sleep, now
    )
    for name in pending:
        fetched, record = gbif[name]
        status, valid, detail = interpret_gbif(name, record)
        if status == VERDICT_NONE:
            note = f"{notes[name]}; {_detail_note(SOURCE_GBIF, detail)}"
            verdicts[name] = Verdict(VERDICT_NONE, note=note)
        else:
            verdicts[name] = Verdict(status, valid, SOURCE_GBIF, fetched)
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
    if ECOF_MARKER not in page:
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
                    families[taxid] = name_of[node]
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
            tr("中文名"),
            tr("TaiCOL 中文名"),
            tr("差異類型"),
            tr("備註"),
        ],
        [
            [r.name, r.valid_name, r.cn, r.taicol_cn, tr(r.kind), r.note]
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
        description=tr("由 TaiCOL 與 NCBI 更新中文名對照表（不覆蓋舊檔，另存新版）")
    )
    parser.add_argument("--old", help=tr("舊對照表路徑（預設：ref/ 中最新的 ref_*.xlsx）"))
    parser.add_argument("--output", help=tr("新對照表路徑（預設：ref/ref_<今天日期>.xlsx）"))
    parser.add_argument(
        "--work-dir",
        default=str(get_app_root() / "logs" / "ref_update"),
        help=tr("下載快取與報告的位置（預設：app/logs/ref_update/）"),
    )
    parser.add_argument("--offline", action="store_true", help=tr("只用快取，不連網"))
    return parser.parse_args(argv)


def _fetched_range(verdicts: Iterable[Verdict], source: str) -> str:
    """某個來源的判定所依的取得日期 (一天或「起~迄」); 沒有就是空字串"""
    dates = sorted({v.date for v in verdicts if v.source == source and v.date})
    return "~".join(dict.fromkeys([dates[0], dates[-1]])) if dates else ""


def _source_notes(
    archive: TaicolArchive,
    taxdump_date: str,
    family_source: str,
    verdicts: Mapping[str, Verdict],
) -> list[tuple[str, str]]:
    """about 工作表: 各欄位的來源與版本 (Habitat / Distribution 沿用 2024 年的舊表, 不會更新)"""
    taicol = tr(
        "TaiCOL 名錄 v{version} ({released})", version=archive.version, released=archive.released
    )
    return [
        (
            "source_Scientific_name_cn",
            tr(
                "{taicol}。與舊表不同時採用 TaiCOL，TaiCOL 沒有時沿用舊表。",
                taicol=taicol,
            ),
        ),
        (
            "source_Family",
            tr(
                "{taicol} 的科。科中文名取自 {family}。NCBI 異名列複製自對應物種的列。",
                taicol=taicol,
                family=family_source,
            ),
        ),
        (
            "source_Valid_name",
            tr(
                "依 WoRMS（{worms} 取得）；查不到再依 GBIF（{gbif} 取得）；"
                "都沒有判定依 TaiCOL，再沒有則沿用舊表。",
                worms=_fetched_range(verdicts.values(), SOURCE_WORMS),
                gbif=_fetched_range(verdicts.values(), SOURCE_GBIF),
            ),
        ),
        (
            "source_ncbi_synonym_rows",
            tr("NCBI taxdump ({date}) 的魚類異名。", date=taxdump_date),
        ),
        (
            "source_Habitat_Distribution",
            tr("沿用 2024 年的舊表，不會更新。新增列留空。"),
        ),
    ]


def build_reference(args: argparse.Namespace) -> str:
    """執行整個更新, 回傳 summary 文字

    Raises:
        UpdateError: 無法繼續 (含 BlockedError)
    """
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
    downloads = work_dir / "downloads"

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

    # 2. 科中文名 (只查名錄裡有魚類的科)
    families = {info.family for info in lookup.names.values() if info.family}
    family_results = fetch_family_cn(families, work_dir / "cache" / "family", log, args.offline)
    family_cn = {name: r.cn for name, r in family_results.items() if r.cn}
    fetched_dates = sorted({r.fetched for r in family_results.values()})

    # 3. NCBI 屬 -> 科
    taxdump = ensure_download(NCBI_TAXDUMP_URL, downloads / "taxdump.tar.gz", log, args.offline)
    logger.info(tr("讀取 NCBI taxdump（約需一分鐘）"))
    parent, rank, name_of, roots = read_taxdump(taxdump.path)
    genus_rows, genus_skipped, genus_stats = build_genus_rows(
        parent, rank, name_of, roots, family_cn
    )
    fish_ids = fish_species_taxids(parent, rank, roots)
    ncbi_nodes = read_ncbi_names(
        taxdump.path, fish_ids, fish_species_families(parent, rank, name_of, fish_ids)
    )
    logger.info(tr("NCBI 魚類物種與亞種節點：{count} 個", count=len(ncbi_nodes)))

    # 4. 合併
    taicol_source = tr(
        "TaiCOL 名錄 v{version} ({released})", version=archive.version, released=archive.released
    )
    family_source = tr(
        "TaiCOL API（{dates} 取得）",
        dates="~".join(dict.fromkeys([fetched_dates[0], fetched_dates[-1]]))
        if fetched_dates
        else "",
    )
    used_verdicts: dict[str, Verdict] = {}

    def verdicts_for(names: list[str]) -> Mapping[str, Verdict]:
        used_verdicts.update(lookup_international(names, work_dir / "cache", log, args.offline))
        return used_verdicts

    result = merge_reference(
        read_old_table(old_path),
        lookup,
        family_cn,
        taicol_source=taicol_source,
        family_source=family_source,
        ncbi_nodes=ncbi_nodes,
        ncbi_source=tr("NCBI taxdump ({date})", date=taxdump.last_modified),
        verdicts_for=verdicts_for,
        genus_family={row["Genus"]: row["Family"] for row in genus_rows},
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
        *_source_notes(archive, taxdump.last_modified, family_source, used_verdicts),
    ]
    write_workbook(output, result.rows, genus_rows, about)
    write_reports(work_dir, result, genus_skipped)
    extra = [
        tr(
            "TaiCOL 名錄：v{version}，發布 {released}",
            version=archive.version,
            released=archive.released,
        ),
        tr("NCBI taxdump 日期：{date}", date=taxdump.last_modified),
        *[
            tr(
                "對 {host} 的請求：本次 {run} 個（累計 {total} 個）",
                host=host,
                run=log.this_run[host],
                total=log.total(host),
            )
            for host in sorted(set(log.before) | set(log.this_run))
        ],
        tr("輸出：{path}", path=output),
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
