"""說明卡片的內容: 每則的編號、標題、內文與外部連結 (區塊標題旁的「?」只用編號取用)

Help card content (id, title, body, links); the UI looks cards up by id only.

不依賴 Qt。文字用 N_() 標記, 顯示時才 tr() (英文在 utils/translations/help.py)。
編號: 頁面-區塊, 例如 ngs-samples。內文照程式實際行為寫 (參數與流程見 src/ngs.py、src/sanger.py、
src/blastdb.py 與 README), 不寫沒有根據的數字或門檻; 一則約 120 字以內, 流程類 (LONG_CARDS) 可以較長。
連結只放官方文件或原始論文; 論文用 DOI。tests/test_ui_help.py 檢查: 編號都有被用到、連結格式、翻譯齊全。
"""

from dataclasses import dataclass

from src.utils.i18n import N_


@dataclass(frozen=True)
class HelpLink:
    """外部連結: label 是 N_() 標記的顯示文字, url 必須是 https"""

    label: str
    url: str


@dataclass(frozen=True)
class HelpEntry:
    """一則說明: 標題、內文 (流程類可用換行分行)、0–3 個連結"""

    title: str
    body: str
    links: tuple[HelpLink, ...] = ()


# 連結 (唯一決定點; 網址都實際請求過, 驗證紀錄見工作包報告)
CUTADAPT_GUIDE = HelpLink(
    N_("cutadapt 使用手冊"), "https://cutadapt.readthedocs.io/en/stable/guide.html"
)
VSEARCH_REPO = HelpLink(N_("VSEARCH 專案頁與手冊"), "https://github.com/torognes/vsearch")
VSEARCH_PAPER = HelpLink(
    N_("VSEARCH 論文（Rognes 等，2016）"), "https://doi.org/10.7717/peerj.2584"
)
UNOISE_PAPER = HelpLink(N_("UNOISE2 論文（Edgar，2016）"), "https://doi.org/10.1101/081257")
BLAST_PAPER = HelpLink(
    N_("BLAST+ 論文（Camacho 等，2009）"), "https://doi.org/10.1186/1471-2105-10-421"
)
MIFISH_PAPER = HelpLink(
    N_("MiFish Primer 論文（Miya 等，2015）"), "https://doi.org/10.1098/rsos.150088"
)
BLASTDB_README = HelpLink(
    N_("NCBI BLAST 資料庫說明"), "https://ftp.ncbi.nlm.nih.gov/blast/db/README"
)
BLASTDB_FTP = HelpLink(
    N_("NCBI BLAST 資料庫下載位置（含 taxdb）"), "https://ftp.ncbi.nlm.nih.gov/blast/db/"
)
ACCESSION2TAXID_README = HelpLink(
    N_("accession2taxid 說明（NCBI FTP）"),
    "https://ftp.ncbi.nlm.nih.gov/pub/taxonomy/accession2taxid/README",
)
NCBI_TAXONOMY = HelpLink(
    N_("NCBI Taxonomy（用學名查 taxid）"), "https://www.ncbi.nlm.nih.gov/taxonomy"
)
NUCCORE = HelpLink(
    N_("NCBI Nucleotide（查詢、下載 FASTA）"), "https://www.ncbi.nlm.nih.gov/nuccore"
)
# 這兩個檔 NCBI 固定用同一個檔名、原地更新 (每週), 連結不會過期; 大小會一直變, 所以卡片與連結都不寫數字
# (2026-12 查到 nucl_gb 約 2.7 GB、taxdb.tar.gz 約 66 MB; tests/test_ui_help.py 擋下寫死的大小)
ACCESSION2TAXID_FILE = HelpLink(
    N_("下載 nucl_gb.accession2taxid.gz"),
    "https://ftp.ncbi.nlm.nih.gov/pub/taxonomy/accession2taxid/nucl_gb.accession2taxid.gz",
)
TAXDB_FILE = HelpLink(N_("下載 taxdb.tar.gz"), "https://ftp.ncbi.nlm.nih.gov/blast/db/taxdb.tar.gz")
FASTA_FORMAT = HelpLink(
    N_("NCBI FASTA 格式說明"), "https://www.ncbi.nlm.nih.gov/genbank/fastaformat/"
)
FISHBASE = HelpLink(N_("FishBase"), "https://www.fishbase.se/search.php")
TAICOL = HelpLink(N_("臺灣物種名錄 TaiCOL"), "https://taicol.tw/")
FISHDB = HelpLink(N_("臺灣魚類資料庫"), "https://fishdb.sinica.edu.tw/")

CARDS: dict[str, HelpEntry] = {
    # --- NGS 頁 ---
    "ngs-samples": HelpEntry(
        N_("樣本與 BLAST 資料庫"),
        N_(
            "每個樣本要有成對的 R1／R2，樣本名稱取 R1 之前的部分，配不上對就不能開始。"
            "學名來自 BLAST 資料庫，缺 taxdb 時是 N/A。"
            "開始時清除上次的步驟資料夾（A 到 I）、彙整表與報告，其他檔案不動；"
            "run.json 記下這次的設定，可按「載入」填回。"
        ),
        (BLASTDB_README, BLAST_PAPER),
    ),
    "ngs-settings": HelpEntry(
        N_("分析設定"),
        N_(
            "「參數」可改 Primer 組合、門檻與工具路徑，只記住 Primer 組合。"
            "中文名來自「中文名對照表」：物種在表裡帶出中文名與科，不在表裡由屬名補科，屬也查不到就空白。"
            "「樣本資訊表」選填，樣本名要與彙整表相同；格式錯擋開始，對不上只提醒；「範本」列出目前的樣本。"
        ),
        (FISHDB, TAICOL, FISHBASE),
    ),
    "ngs-primer": HelpEntry(
        N_("Primer 與門檻"),
        N_(
            "cutadapt 剪掉兩端 Primer，沒有的 read 丟棄。"
            "正反向都填訂購或文獻上的 5'→3'（5.0 起反向不再填反向互補）。"
            "品質門檻用 Phred 值，長度看截斷後。"
            "命名的組合按「確定」後存進 ref/custom_primers.json。"
        ),
        (CUTADAPT_GUIDE, VSEARCH_REPO, MIFISH_PAPER),
    ),
    "ngs-tools": HelpEntry(
        N_("外部工具"),
        N_(
            "分析用三個外部程式：cutadapt 修剪 Primer，VSEARCH 合併與去噪，blastn 比對。"
            "cutadapt 隨程式安裝，VSEARCH 與 BLAST+ 在啟動時自動下載，開始前都會檢查。"
            "要用自己安裝的版本，按「選擇」指定路徑。"
        ),
        (CUTADAPT_GUIDE, VSEARCH_REPO, BLAST_PAPER),
    ),
    "ngs-flow": HelpEntry(
        N_("九個步驟"),
        N_(
            "A · Primer：cutadapt 剪 Primer，沒有的 read 丟棄。\n"
            "B · 合併：VSEARCH 依重疊區把 R1、R2 接成一條。\n"
            "C · 品質：從第一個品質 ≤ 門檻的鹼基起截斷。\n"
            "D · 長度：只留長度達門檻的序列。\n"
            "E · 去重：完全相同的序列併成一筆並計次。\n"
            "F · ZOTU：去定序錯誤與嵌合體，少於 8 次的捨棄。\n"
            "G · OTU 表：合併的 read 依 97% 相似對回 ZOTU。\n"
            "H · BLAST：每條 ZOTU 比對資料庫，取前三筆。\n"
            "I · 整理：合併比對與讀數，輸出 Excel。"
        ),
        (CUTADAPT_GUIDE, VSEARCH_PAPER, UNOISE_PAPER),
    ),
    # --- 結果頁 ---
    "results-ngs-table": HelpEntry(
        N_("結果表怎麼看"),
        N_(
            "每列一個樣本。"
            "讀數是結果檔 Reads 欄的總和；OTU 是不重複的 ZOTU 數；物種是代表列（Identity 達 97%）的不同學名數，不含 N/A。"
            "百分比以該樣本的總讀數為分母；NO HIT 是 BLAST 沒有任何比對的讀數比例。"
            "「—」是沒有算，不是 0。"
        ),
    ),
    "results-ngs-file": HelpEntry(
        N_("結果檔的欄位"),
        N_(
            "每個樣本一個 xlsx；有對照表時另有含中文名的 _zh_added 版本。"
            "Identity 是與資料庫序列的相似度，Ratio 是佔總讀數的比例。"
            "Stat 空白是代表列（Identity 達 97%）；*DUPE*：另一物種也達 97%，無法區分；*FILTERED*：未達 97%；*NO HIT*：沒有任何比對。"
            "summary.xlsx 彙整全部樣本，「報告」開啟 report.html。"
        ),
    ),
    # --- Sanger 頁 ---
    "sanger-samples": HelpEntry(
        N_("樣本與 BLAST 資料庫"),
        N_(
            "BLAST 資料庫與 NGS 是同一種，可以選同一個資料夾，但基因片段要和定序的相同（12S 的庫配 12S 的 Primer）；缺 taxdb 時學名是 N/A。"
            "樣本資料夾放 .ab1 檔；樣本編號取自檔名（去掉 _Primer-Added），編號重複就不能開始。"
        ),
        (BLASTDB_README, MIFISH_PAPER),
    ),
    "sanger-settings": HelpEntry(
        N_("分析設定"),
        N_(
            "「參數」可改 Primer 組合、品質修剪門檻與工具路徑；關閉程式後只記住 Primer 組合，與 NGS 分開記。"
            "中文名來自「中文名對照表」（以臺灣的魚為主）：物種在表裡，帶出表上的中文名與科，表上空白的照樣空白；不在表裡，由屬名補科；屬也查不到就全部空白。"
        ),
        (FISHDB, TAICOL, FISHBASE),
    ),
    "sanger-primer": HelpEntry(
        N_("Primer 與門檻"),
        N_(
            "cutadapt 從兩個方向找 Primer，剪掉它與外側的序列；沒找到的序列照樣比對，結果會寫幾條找到。"
            "正反向都填訂購或文獻上的 5'→3'。品質修剪門檻用 Phred 值，從兩端修剪。"
            "組合與 NGS 共用，命名的組合按「確定」後儲存。"
        ),
        (CUTADAPT_GUIDE, MIFISH_PAPER),
    ),
    "sanger-tools": HelpEntry(
        N_("外部工具"),
        N_(
            "分析用兩個外部程式：cutadapt 修剪 Primer 與低品質端，blastn 比對。"
            "cutadapt 隨程式安裝，BLAST+ 在啟動時自動下載，開始前都會檢查。"
            "要用自己安裝的版本，按「選擇」指定路徑。"
        ),
        (CUTADAPT_GUIDE, BLAST_PAPER),
    ),
    "sanger-flow": HelpEntry(
        N_("四個步驟"),
        N_(
            "1 · 讀取 ab1：取出序列與品質值。\n"
            "2 · 修剪：cutadapt 剪掉 Primer（兩個方向、頭尾各一處）與兩端品質低於門檻的鹼基，並計算幾條找到 Primer。\n"
            "3 · BLAST：每個樣本比對 BLAST 資料庫，只取一筆。\n"
            "4 · 整理：輸出 Excel；沒有結果的樣本列在最前面，只有編號。"
        ),
        (CUTADAPT_GUIDE, BLAST_PAPER),
    ),
    "results-sanger-table": HelpEntry(
        N_("結果表怎麼看"),
        N_(
            "表格只列出沒有結果的樣本：修剪後沒有序列，或 BLAST 沒有比對，表上不區分。"
            "有結果的樣本在結果檔裡；全部都有結果時，這裡不列樣本。"
        ),
    ),
    "results-sanger-file": HelpEntry(
        N_("結果檔的欄位"),
        N_(
            "檔名是「月.日_N=樣本數」，另有含中文名的 _zh 版本；同一天同樣本數再跑會加上時間。"
            "每個樣本一筆比對，欄位：No、Identity、Coverage、Scientific_name、Accession_number、bp（修剪後的長度）。"
        ),
    ),
    # --- 資料庫頁 ---
    "db-sequences": HelpEntry(
        N_("序列與物種對照"),
        N_(
            "每條序列都要對得到 taxid：FASTA 標頭以 accession 開頭，程式用 accession2taxid 查出 taxid；"
            "查不到的全部列出，不建庫。"
            "「範例檔」開啟範例資料夾，可對照格式。"
            "自己定序的序列見「有自己定序的序列（沒有 accession）」。"
        ),
    ),
    "db-fasta": HelpEntry(
        N_("序列 FASTA"),
        N_(
            "要建庫的目標序列。到 NCBI Nucleotide 用查詢式找出目標基因與類群，例如 12S[Title] AND Actinopterygii[Organism]，"
            "再 Send to → Complete Record → File → FASTA 下載。"
            "標頭要以 accession 開頭，格式可對照「範例檔」。"
        ),
        (NUCCORE, FASTA_FORMAT),
    ),
    "db-accession2taxid": HelpEntry(
        N_("accession2taxid"),
        N_(
            "依 FASTA 的 accession 查出 taxid。要下載 nucl_gb.accession2taxid.gz（非 WGS、TSA 的核酸序列紀錄），"
            "不用解壓縮，直接選這個 .gz。檔案有數 GB，NCBI 每週更新。"
        ),
        (ACCESSION2TAXID_FILE, ACCESSION2TAXID_README),
    ),
    "db-own-sequences": HelpEntry(
        N_("自己定序的序列"),
        N_(
            "這類序列沒有 accession，查不到 taxid，要用序列對照表指定。"
            "表有兩欄：序列編號（FASTA 標頭 > 後、第一個空白前）與 taxid；taxid 到 NCBI Taxonomy 用學名查。"
            "填好後學名列在「確認學名」，請逐筆核對。"
        ),
        (NCBI_TAXONOMY,),
    ),
    "db-taxdb": HelpEntry(
        N_("taxdb"),
        N_(
            "NCBI 的物種名稱表，BLAST 用它把 taxid 轉成學名；沒有它，結果的學名是 N/A。"
            "要下載 taxdb.tar.gz，不用解壓縮，直接選這個檔；建庫時會一起放進輸出資料夾。"
        ),
        (TAXDB_FILE, BLASTDB_FTP),
    ),
    "db-output": HelpEntry(
        N_("名稱與輸出資料夾"),
        N_(
            "名稱只能用英文字母、數字、底線與連字號，開頭須是字母或數字，最長 60 字，會顯示在分析頁的「使用的 BLAST 資料庫」。"
            "輸出資料夾放 BLAST 資料庫與紀錄檔；路徑不可有中文等非英文字元（Windows 上的 BLAST 讀不到），選好就會檢查。"
            "已有同名資料庫時，開始前會問是否覆蓋。"
        ),
    ),
    "db-merge-sources": HelpEntry(
        N_("合併 BLAST 資料庫的方式"),
        N_(
            "合併不重建資料庫，只在輸出資料夾寫一個 .nal 別名檔把來源串起來，之後在 NGS 或 Sanger 頁選這個資料夾。"
            "別名檔靠檔名找來源，所以不在輸出資料夾裡的來源會整個複製進來，來源檔案不變。"
            "輸出資料夾沒有 taxdb 時從來源複製，都沒有就不能合併。來源至少兩個、最多六個。"
        ),
        (BLASTDB_README,),
    ),
    "db-plan": HelpEntry(
        N_("將要做什麼"),
        N_(
            "檢查通過後先列出會做的事：建庫列序列數、各來源的 taxid 數與磁碟空間，合併列要複製的檔案與容量。"
            "確認後再按開始；取消或失敗時，建到一半的 BLAST 資料庫會清掉。"
        ),
    ),
    "db-build-flow": HelpEntry(
        N_("建庫的四個步驟"),
        N_(
            "1 · 對應 taxid：從 accession2taxid 取出 FASTA 用到的 accession，寫成 makeblastdb 的 taxid 對照表。\n"
            "2 · 整理標頭：標頭有多個 accession（以分號連接）時，改用其中一個當 ID。\n"
            "3 · 建庫：makeblastdb 建立 BLAST 資料庫。\n"
            "4 · 安裝：把資料庫與 taxdb 放進輸出資料夾。"
        ),
        (BLAST_PAPER, BLASTDB_README),
    ),
    "db-merge-flow": HelpEntry(
        N_("合併的兩個步驟"),
        N_(
            "1 · 複製：不在輸出資料夾的來源 BLAST 資料庫整個複製進來，必要時補上 taxdb。\n"
            "2 · 別名檔：blastdb_aliastool 產生 .nal，把來源串成一個資料庫。"
        ),
        (BLASTDB_README,),
    ),
}

# 內文可以超過一般長度上限的卡片 (逐步驟列出的流程說明)
LONG_CARDS = frozenset({"ngs-flow", "sanger-flow", "db-build-flow", "db-merge-flow"})

# 其他頁面用編號取用時的對照 (唯一決定點): 結果頁依類型取兩則
RESULTS_TABLE = {"ngs": "results-ngs-table", "sanger": "results-sanger-table"}
RESULTS_FILE = {"ngs": "results-ngs-file", "sanger": "results-sanger-file"}
