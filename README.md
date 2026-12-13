# Trim2Sort

把魚類 eDNA 定序資料整理成每個樣本的物種清單（Excel），列出物種、讀數與比對品質。
支援 NGS（配對端 FASTQ）與 Sanger（ab1）。支援 Windows、macOS 與 Linux。

各版本的變化見[更新日誌](app/docs/CHANGELOG.md)。

## 快速開始

### 安裝與啟動

1. 取得程式，兩種方式擇一。拿到的資料夾相同，之後每次啟動都會自動更新到最新版：
   - **下載 ZIP（Windows）**：從實驗室雲端的 `data\04-Softwares` 下載 `Trim2Sort-版本.zip`（示範影片也在那裡），解壓縮到想放的位置。資料夾裡的 `.git` 是更新用的，不要刪。
   - **git clone**：`git clone https://github.com/Andy880828/Trim2Sort.git`。macOS 與 Linux 請用這個方式（ZIP 不保存執行權限，解壓縮後啟動檔不能直接執行）。
2. 執行資料夾裡的啟動檔。之後每次都從這裡開啟。

| 系統 | 啟動檔 | 開啟方式 |
| --- | --- | --- |
| Windows | `execute(開啟請按我).bat` | 連按兩下 |
| macOS | `execute.command` | 在 Finder 連按兩下（第一次若被擋，按右鍵選「打開」） |
| Linux | `execute.sh` | 在終端機執行 `./execute.sh` |

啟動檔會更新程式、安裝 Python 套件、下載並驗證 VSEARCH 與 BLAST+，最後開啟程式。
第一次要下載 BLAST+（約 200 到 300 MB，依系統而定），需要幾分鐘，斷線會自動續傳；之後啟動只要幾秒。
電腦沒有 Git 時程式不會啟動：Windows 的黑色視窗會自動安裝 Git 或開啟下載頁面，macOS 與 Linux 會說明安裝指令；裝好後重新執行啟動檔。
沒有 uv 時啟動檔會自動安裝（需要 `curl`）。

資料夾裡會用到的只有啟動檔、`ref/`（中文名對照表與補充表）與自備的資料庫資料夾；`app/` 是程式本體，不需要打開。
從 5.0 以前的版本更新時，Windows 第一次啟動會自動搬移舊檔，細節見更新日誌。

**Linux 要先裝的系統套件**：`git` 與 `curl`；Qt 視窗需要 `libegl1`、`libgl1`、`libxkbcommon0`、`libfontconfig1`、`libdbus-1-3`、`libglib2.0-0`；BLAST+ 需要 `libgomp1`（少了它 blastn 會報 `libgomp.so.1` 找不到）。
Debian／Ubuntu：`sudo apt install git curl libegl1 libgl1 libxkbcommon0 libfontconfig1 libdbus-1-3 libglib2.0-0 libgomp1`。
有桌面環境的系統通常已經裝好大部分；要開啟檔案與資料夾（「開啟輸出資料夾」等按鈕）需要 `xdg-open`（套件 `xdg-utils`）。

**macOS 的工具**：BLAST+ 與 VSEARCH 的下載包（Apple 晶片與 Intel 各一份）已列入清單，但尚未在真機實測。若工具檢查失敗，可自行安裝後用環境變數 `TRIM2SORT_VSEARCH`、`TRIM2SORT_BLASTN`、`TRIM2SORT_MAKEBLASTDB` 指定。

**沒有下載包的 CPU**（例如 Linux 的 RISC-V）：程式會說明要自行安裝，並用上面的環境變數或 `PATH` 指定。

### 跑第一次分析

1. 側邊欄確認是「NGS 分析」；要跑 Sanger 就按「切換到 Sanger」。
2. 依序填好三個欄位：BLAST 資料庫、樣本資料夾、輸出資料夾（沒有 BLAST 資料庫時見「建立 BLAST 資料庫」）。
3. 底部出現「可以開始」後，按「開始分析」。

結束後會自動切到「結果」分頁。欄位有問題時，原因寫在該欄位下方。
側邊欄的蝦虎會說明目前在做什麼：點牠會換一句話；分析中只會動一下，不換句。
各區塊標題旁的「?」可以點開說明卡片，寫這一步在做什麼、結果怎麼看，並附官方文件或論文的連結；點卡片外或按 `Esc` 關閉。

## NGS 分析

### 準備樣本檔

- 每個樣本兩個檔案，檔名只差在 `R1`／`R2`，或結尾的 `_1`／`_2`。
- 樣本名稱是 `R1` 之前的部分：`SXT-3aL-1_R1.fastq` 的樣本名稱是 `SXT-3aL-1`。
- 支援 `.fastq`、`.fq` 與它們的 `.gz` 壓縮檔。資料夾裡只要有一個檔案配不上對，就不能開始，欄位下方會寫出檔名。

### 操作步驟

1. 側邊欄按「切換到 NGS」（`Ctrl+1`）。
2. 「BLAST 資料庫資料夾」：選含 `.nal` 或 `.ndb` 檔的資料夾。可以按「選擇」、拖放資料夾或貼上路徑。
3. 「使用的 BLAST 資料庫」：從下拉選單選一個。
4. 「樣本資料夾」：選完會顯示找到幾個樣本；按「查看清單」看每個樣本的檔案。
5. 「輸出資料夾」：用新的空資料夾，不可與樣本資料夾相同。
6. 按「開始分析」（`Ctrl+Enter`）。「取消」要等目前這一步跑完才會停；取消後輸出資料夾裡是未完成的中間檔，不能使用，「結果」分頁也維持停用。

> BLAST 資料庫資料夾的路徑不可以有中文（選好就會檢查）。輸出資料夾裡上一次的步驟資料夾（A 到 I）與彙整檔（`summary.xlsx`、`summary_long.csv`、`report.html`）會在開始時清除，其他檔案不動；有舊結果時欄位下方會先警告。

- 按下「開始分析」時會再檢查一次資料夾與工具。資料夾的問題寫在對應欄位下方，「開始分析」停用，改好欄位後恢復；
  工具或其他問題寫在底部列，按鈕仍可再按。
- 資料夾缺 taxdb 檔時欄位下方會警告，但不擋開始；結果的學名會是 `N/A`。
- 執行中，表單換成進度面板：A–I 九個步驟（對應輸出資料夾的子資料夾，內容見「參考」）、每個樣本的進度與已執行時間。
  視窗標題顯示進度百分比，視窗最小化時從工作列也看得到。
- 分析中不能切換 NGS／Sanger 或語言；關視窗前會先確認。

### 調整參數

Primer、品質門檻、長度門檻與工具路徑在「分析設定」的「參數」（`Ctrl+,`）。
預設是 Primer 組合 MiFish-U、品質門檻 20、長度門檻 150 bp。
程式會記住上次選的 Primer 組合；門檻與工具路徑不記，關閉程式或切換語言後回到預設。「還原預設」把 Primer 組合、門檻與工具改回預設，並捨棄這次還沒按「確定」的組合變更；已儲存的組合不受影響。

### 自訂 Primer

「Primer 組合」下拉有內建的 MiFish-U、COI F1/R1，已儲存的自訂組合，最後一項是「新增自訂…」。

- **填法**：正向與反向都照訂購單或文獻上的 5'→3' 序列填，反向互補由程式處理；可含簡併鹼基（R、Y、N 等）。
  **5.0 以前自訂 Primer 的反向要填反向互補，現在不用**：照舊填法時，樣本會在「修剪 Primers」這一步失敗，原因寫「反向 Primer 在 R2 開頭幾乎找不到…可能填成了反向互補」。
- **按「確定」才寫入**：設定視窗開著時的新增、修改、改名、刪除都還沒寫進檔案，按「確定」才一次寫入並套用；按「取消」或關閉視窗，檔案與目前設定都不變。
- **新增**：選「新增自訂…」，填名稱與兩條序列，按「確定」。名稱最多 40 字，不可與內建組合同名；
  與既有的自訂組合同名時（不分大小寫），名稱下方會先顯示「會取代既有的…」，按「確定」才取代。
- **不填名稱**：只用在這一次，不儲存（參數列顯示「自訂（未儲存）」，下次開啟回到 MiFish-U）。
- **修改與刪除**：選已儲存的組合，改完按「確定」就會更新。按「刪除」後它從清單消失，旁邊有「復原」；按「確定」才真的刪。
- 自訂組合存在 `ref/custom_primers.json`（不進 git，程式更新不會蓋掉）。要搬到另一台電腦，把這個檔案複製到那台的 `ref/` 即可。
- 檔案內容有問題（不是 JSON、序列有非 IUPAC 字元、名稱重複或與內建同名）時，能用的組合照常載入，
  有問題的逐筆顯示在設定視窗裡，檔案保留原狀；之後按「確定」要寫入時，會先備份成 `custom_primers.json.bak`。
- 上次用的組合找不到時（檔案被改或刪），改用 MiFish-U，參數列與設定視窗都會說明。
- 每次分析的 `versions.txt` 都記下組合名稱與兩條 5'→3' 序列。

### 樣本資訊表（選填）

每個樣本一列的採樣資訊，例如採樣點、日期、經緯度、過濾水量。這些欄位原樣跟著樣本帶進 `summary.xlsx`、`summary_long.csv` 與報告；程式不依任何欄位做計算（不扣除陰性對照、不畫地圖、不做統計）。不用這張表，分析與其他輸出都不變。

- **檔案**：`.xlsx`（讀第一張工作表）或 `.csv`（UTF-8）。第一列是欄名，不分大小寫；整列空白的列會略過。
- **欄位**：`sample` 必填，其餘選填。

| 欄位 | 內容 |
| --- | --- |
| `sample` | 樣本名，與彙整表的樣本名完全相同 |
| `station` | 採樣點的名稱或代號 |
| `date` | 採樣日期，可寫 `2024-05-03` 或 `2024/5/3`，也可用 Excel 的日期格；輸出一律寫成 `YYYY-MM-DD` |
| `latitude` | 緯度，介於 -90 到 90 的十進位度 |
| `longitude` | 經度，介於 -180 到 180 的十進位度 |
| `volume_ml` | 過濾或採集的水量，單位 mL，大於 0 |
| `replicate` | 重複編號（例如 R1、R2） |
| `sample_type` | 樣本類型，不限定值 |
| `notes` | 備註 |

- **其他欄**：可以再加自己的欄，內容原樣帶過；欄名不可與 `summary_long.csv` 的欄名相同（不分大小寫）。
- **樣本名**：`sample` 要寫完整的樣本名（`R1` 之前的部分），不是結果頁上只顯示前段的簡寫（見「長樣本名稱」）。
- **怎麼開始**：選好樣本資料夾後，在「分析設定」的「樣本資訊表」列按「範本」，選存放位置。範本已依目前的樣本列好 `sample`，其餘欄空白；第二張工作表「說明」寫各欄的格式。存好後這張表就被選用。填好存檔再回到程式時會重新檢查。已有自己的表就按「選擇」；選用後這一列有「更換」「移除」，「詳細」展開問題清單。
- **錯誤會擋，提醒不擋**：
  - 錯誤：表本身不能用，「開始分析」停用，直到改好或按「移除」。包括讀不到、CSV 不是 UTF-8、沒有 `sample` 欄、樣本名或欄名重複、欄名與 `summary_long.csv` 衝突、日期或數字的格式與範圍不對。每一筆寫出列號、欄名、填了什麼與需要什麼。日期的月日順序有歧義的寫法（例如 `03/05/2024`）也算錯誤，請改成年在最前面。
  - 提醒：表可以用，但與樣本資料夾對不上。表裡有、資料夾沒有的樣本，以及資料夾有、表裡沒有的樣本，逐一列出。表裡沒有的樣本，在彙整表的這幾欄是空白。
- 沒填的格子是空白，不會當成 0。

### 看結果

結束後自動切到「結果」分頁，工作列會閃爍。每個樣本會是以下三種狀態之一：

| 狀態 | 意思 | 接下來 |
| --- | --- | --- |
| 完成 | 產生了結果檔 | 按「開啟」看 Excel |
| 沒有結果 | 流程正常，但這個樣本沒有留下序列 | 檢查樣本或 Primer 設定 |
| 失敗 | 這個樣本處理時出錯 | 按「看 Log」看原因 |

- 每列的欄位：狀態、樣本、讀數、OTU、物種、讀數最多的物種、NO HIT 與開啟鈕，算法見「參考」的「結果頁的數字」。
- 表格排序是失敗 → 沒有結果 → 完成，方便先處理有問題的樣本。
- 開始新的分析時，上一輪的結果會先清空。
- 結果檔在輸出資料夾的 `I_sorted_blasts`，「開啟結果資料夾」（`Ctrl+O`）直接開啟。
- 每個樣本兩個檔案：`[樣本名稱].xlsx`，以及加上中文名等欄位的 `[樣本名稱]_zh_added.xlsx`。
- 輸出資料夾裡的其他檔案（彙整表、報告、`run.json`、`versions.txt`）見下一節。

整個流程中斷時（不是單一樣本失敗），結果頁改顯示錯誤原文。
可以「開啟 Log」「複製錯誤訊息」或「回報問題」。

### 輸出資料夾裡的檔案

步驟資料夾照舊（A 到 I，內容見「參考」）。NGS 跑完後，輸出資料夾根目錄另有：

| 檔案 | 內容 | 給誰用 |
| --- | --- | --- |
| `summary.xlsx` | 全部樣本的彙整表：物種×樣本、各步讀數、長表、同分物種、方法、說明 | 人看，或把表貼進文件 |
| `summary_long.csv` | 長表，內容與 `summary.xlsx` 的「長表」相同（UTF-8） | R、試算表的樞紐分析 |
| `report.html` | 一份報告：各樣本摘要、各步讀數、三張圖、方法、說明 | 列印，或把表與圖貼進文件 |
| `run.json` | 這次分析用的設定 | 重跑：把設定填回頁面 |
| `versions.txt` | 程式與工具版本、Primer、門檻與 BLAST 資料庫 | 查證、寫進論文的方法 |

- `summary.xlsx`、`summary_long.csv`、`report.html` 在全部樣本跑完後產生，各工作表與圖怎麼讀見「參考」的「彙整表與報告」。結果頁底部的「報告」用預設的瀏覽器開啟 `report.html`；沒有產生時不顯示，原因寫在結果頁摘要下方的注意事項，各樣本的結果檔不受影響。
- 開始新的分析時，步驟資料夾與上一次的 `summary.xlsx`、`summary_long.csv`、`report.html` 會先清除，要留著就先複製出去；輸出資料夾裡只剩這幾個彙整檔時，欄位下方也會先警告。`run.json` 由新的一輪覆蓋，其他檔案不動。
- **`run.json`**：按「開始分析」、開始前的檢查都通過後寫入，分析失敗或取消時仍留著；檢查沒通過時不動上一次的檔案。記的是設定，不是結果：資料庫資料夾與選項、樣本資料夾與輸出資料夾（絕對路徑）、Primer 組合、品質與長度門檻、手動指定的工具路徑、中文名對照表與樣本資訊表，以及樣本的檔名清單（只用來核對是不是同一批）。只有 NGS 會寫，Sanger 沒有。
- **載入**：輸出資料夾選到含 `run.json` 的資料夾時，那一列出現「載入」，按下去把當時的設定填回頁面，不會開始分析；確認後再按「開始分析」。路徑是絕對路徑，換一台電腦時多半對不上。
  - 對不上的項目不套用，也不會換成預設值，逐項寫在輸出資料夾列的「詳細」：資料夾不存在、找不到資料庫、Primer 組合不在清單或同名但序列不同、樣本與當時不同、工具或中文名對照表不存在。
  - Primer 組合對不上時，用檔案裡的序列當成「自訂（未儲存）」的組合，不會寫進 `ref/custom_primers.json`。
  - 版本比程式新、不是合法的 JSON、缺必要欄位或不是 NGS 的 `run.json`，整份不載入，並說明原因。

## Sanger 分析

### 準備 BLAST 資料庫

Sanger 與 NGS 用的是同一種 BLAST 資料庫（一般的核酸資料庫加 taxdb），可以直接選 NGS 用的同一個資料夾，
條件是資料庫的基因片段與這次定序的片段相同：12S 的資料庫配 12S 的 Primer（如 MiFish-U），COI 的資料庫配 COI 的 Primer。
程式無法從資料判斷片段對不對，所以不會擋；選錯時多半沒有比對結果。
沒有現成的資料庫時，可以在「資料庫」頁自己建（見下方「資料庫」）。

- 資料庫可以放在任何地方，路徑不可有中文（Windows 上的 BLAST 讀不到，欄位下方會說明，不能開始）；路徑有空白沒關係。
- Sanger 與 NGS 各自記住自己選的資料夾，第一次使用要自己選一次。5.0 以前 Sanger 的資料庫固定放在
  Trim2Sort 資料夾底下的 `db-12S`、`db-CO1`；升級後要繼續用它們，就在「BLAST 資料庫資料夾」選那個資料夾。

### 操作步驟

1. 側邊欄按「切換到 Sanger」（`Ctrl+2`）。
2. 「BLAST 資料庫資料夾」：選含 `.nal` 或 `.ndb` 檔的資料夾。可以按「選擇」、拖放資料夾或貼上路徑。
3. 「使用的 BLAST 資料庫」：從下拉選單選一個。
4. 「樣本資料夾」：放 `.ab1` 檔的資料夾。沒有 ab1 或樣本編號重複時不能開始。
5. 「輸出資料夾」：欄位下方會顯示這次的結果檔名。
6. 按「開始分析」。步驟之間可以取消。

### 調整參數

「分析設定」的「參數」（`Ctrl+,`）可改 Primer 組合、品質修剪門檻與工具路徑（cutadapt、blastn），操作與 NGS 相同。

- 預設是 Primer 組合 MiFish-U、品質修剪門檻 30。Primer 組合要自己選，不再由資料庫決定。
- Primer 組合的清單與 NGS 共用（內建 MiFish-U、COI F1/R1 與自訂組合，見「自訂 Primer」）；兩頁各自記住上次選的組合。
- 門檻與工具路徑不記，關閉程式後回到預設。
- 結果的提醒會寫「12 條序列中 11 條找到 Primer」；一條都沒找到時，會請你確認 Primer 組合與定序的片段相符。

### 結果檔

- 檔名是「月.日_N=樣本數」：`12.12_N=24.xlsx` 與含中文名的 `12.12_N=24_zh.xlsx`。
- 同一天、同樣本數再跑一次，檔名會加上時間，不會蓋掉前一次。版本與參數（Primer 組合與兩條序列、品質修剪門檻、BLAST 資料庫名稱與資料夾）記在同名的 `12.12_N=24_versions.txt`。
- 樣本編號取自 ab1 檔名，去掉 `_Primer-Added`；每個樣本取最佳的一筆比對。
- 修剪後沒有序列，或 BLAST 沒有比對結果的樣本，列在表格最前面，只有編號。

## BLAST 資料庫

NGS 與 Sanger 都要用 BLAST 資料庫。序列因研究而異，程式不下載也不挑選，只檢查準備好的檔案，再建庫或合併。
側邊欄按「BLAST 資料庫」（`Ctrl+3`），頁面上方切換「建立 BLAST 資料庫」與「合併 BLAST 資料庫」。每一格下面有一行說明，建庫與合併開始前都會先列出「將要做什麼」。

### 建立 BLAST 資料庫

需要準備的東西：

| 項目 | 是什麼 | 去哪裡拿 |
| --- | --- | --- |
| 序列 FASTA | 要建庫的序列；標頭以 accession 開頭 | 可至 [NCBI Nucleotide](https://www.ncbi.nlm.nih.gov/nuccore) 搜尋後下載 FASTA（見「序列 FASTA 怎麼取得」）；有自己定序的序列也可以放進去（見「自己定序的序列」） |
| `accession2taxid` | accession 對應 taxid 的表，用來查每條序列的物種 | 可至 NCBI Taxonomy FTP [`pub/taxonomy/accession2taxid/`](https://ftp.ncbi.nlm.nih.gov/pub/taxonomy/accession2taxid/) 下載 `nucl_gb.accession2taxid.gz`（數 GB，不用解壓縮） |
| `taxdb` | taxid 轉成學名 | 可至 NCBI BLAST FTP [`blast/db/`](https://ftp.ncbi.nlm.nih.gov/blast/db/) 下載 `taxdb.tar.gz`（不用解壓縮） |

步驟：

1. 選好 FASTA、`accession2taxid`、`taxdb`，填 BLAST 資料庫名稱（英文字母、數字、底線、連字號，開頭要是英文字母或數字，最長 60 字）與輸出資料夾。輸出資料夾的路徑不可以有中文，選好就會檢查；路徑有空白沒關係。
2. 欄位下方會顯示檢查結果；有錯的欄位會標紅並寫出原因，不能開始。
3. 檢查通過後，下方的「將要做什麼」列出序列數、各來源的 taxid 數、要讀的檔案與磁碟空間。確認後按「開始建庫」。
4. 輸出資料夾已有同名資料庫時，開始前會問是否覆蓋。
5. 完成後結果頁列出序列數、taxid 數與紀錄檔，可以直接開啟輸出資料夾。取消或失敗不會留下半成品。

每條序列都必須對得到 taxid。對不到的會全部列出並拒絕建庫，不會略過。

### 序列 FASTA 怎麼取得

程式不挑序列。常見的做法是到 NCBI Nucleotide 用進階查詢，依目標基因與類群找出要的序列再下載。例如要建「硬骨魚的 12S」，可以在搜尋框輸入：

```text
12S[Title] AND Actinopterygii[Organism]
```

這只是範例，基因與類群請依自己的研究調整。
`Actinopterygii` 是 NCBI Taxonomy 的「ray-finned fishes」（taxid 7898）；改用 `Osteichthyes[Organism]` 也查得到，但會多含肺魚與腔棘魚。

下載：搜尋結果頁按右上角的 Send to，選 Complete Record、File，格式選 FASTA，再按 Create File。存下來的檔案就是「序列 FASTA」；標頭以 accession 開頭，不用改。

### 自己定序的序列

FASTA 裡可以放自己定序的序列，標頭用自己取的編號，例如 `>MyLab1`。這類序列沒有 accession，程式查不到物種，要另給「序列對照表」指定 taxid。
這一格預設收起來，在「序列與物種對照」按「有自己定序的序列（沒有 accession）」展開；序列對照表欄位有值、有錯誤、或建庫時發現有序列對不到 taxid，會自動展開。

- 兩欄，依序是序列編號（FASTA 標頭 `>` 後、第一個空白前的部分）與 taxid，格式 CSV、TSV 或 xlsx。第一列如果是標題會被略過，畫面上會說明。
- 序列對照表只收 taxid，不收學名。到 [NCBI Taxonomy](https://www.ncbi.nlm.nih.gov/taxonomy) 用學名查物種的 taxid；程式會用 `taxdb` 反查學名，列在欄位下方的「確認學名」，供核對。
- 序列對照表裡 taxdb 查不到的 taxid、重複的編號、FASTA 裡沒有的編號，都會被擋下並列出。
- 序列全是自己定序的，`accession2taxid` 可以不填；其餘情況（FASTA 裡有 accession 開頭的序列）一定要選。

### 範例檔

「序列與物種對照」下方的「範例檔」連結會開啟範例資料夾（`app/static/examples/database/`），裡面三個檔案對應畫面上的三個欄位：

| 檔案 | 對應的欄位 | 內容 |
| --- | --- | --- |
| `example.fasta` | 序列 FASTA | 8 條魚類 12S 序列：6 條標頭是 NCBI 的原樣（`AY081069.1` 等），2 條標頭是 `MyLab1`、`MyLab2`，模擬自己定序的序列 |
| `example.accession2taxid` | accession2taxid | 從 NCBI 的 `nucl_gb.accession2taxid` 節錄出那 6 個 accession，格式相同（四欄、含標題列） |
| `example_seq_table.tsv` | 序列對照表 | `MyLab1`、`MyLab2` 的 taxid |

序列全部取自 NCBI 的公開紀錄（GenBank `AY081063.1`、`AY081069.1`、`AY081070.1`、`AY081071.1`、`AY081074.1`、`AY081075.1`、`AY081076.1`、`AY081079.1`）。`MyLab1` 是 `AY081063.1`（Sparisoma viride，taxid 59666）、`MyLab2` 是 `AY081076.1`（Leptoscarus vaigiensis，taxid 2913886），只是借來示範，不是真的自己定序的序列。

用範例檔試建一次：

1. 到 NCBI FTP `blast/db/` 下載 `taxdb.tar.gz`（範例沒有附，不用解壓縮）。
2. 序列 FASTA 選 `example.fasta`；`accession2taxid` 選 `example.accession2taxid`；`taxdb` 選剛下載的檔案。
3. 按「有自己定序的序列（沒有 accession）」，序列對照表選 `example_seq_table.tsv`。欄位下方會列出 `MyLab1`、`MyLab2` 與反查的學名。
4. 填 BLAST 資料庫名稱與輸出資料夾（路徑不可有中文），確認「將要做什麼」是 8 條序列，再按「開始建庫」。

不選序列對照表直接建，程式會列出 `MyLab1`、`MyLab2` 對不到 taxid 並拒絕建庫。

### 合併 BLAST 資料庫

臨時要加幾條序列時，先把它們做成一個小資料庫，再和主資料庫合併，不必重建大庫。

1. 切到「合併 BLAST 資料庫」，選來源：每一列選一個資料庫的 `.nal` 或 `.ndb` 檔，或只放一個資料庫的資料夾。至少兩個，最多六個。
2. 填合併後的名稱（不可與來源同名）與輸出資料夾。輸出資料夾要先存在，合併的結果（一個 `.nal` 別名檔與紀錄檔）會寫在這裡，之後在 NGS 或 Sanger 頁選的就是這個資料夾。
3. 別名檔只用檔名指到來源，所以不在輸出資料夾裡的來源會整個複製進來（來源檔案不變）；輸出資料夾沒有 `taxdb.btd`、`taxdb.bti` 時，從來源的資料夾複製，都沒有就不能合併。「將要做什麼」會寫出要複製多少檔案與容量。按「開始合併」。

合併完成後，到 NGS 或 Sanger 頁把「BLAST 資料庫資料夾」選成這個輸出資料夾，「使用的 BLAST 資料庫」選單會出現「(Combined) 合併後的名稱」。

## 常見問題

### 第一次 BLAST 比對為什麼特別久？

資料庫要先從硬碟讀進記憶體。選好資料庫後，程式會在背景預讀，讓這段時間發生在你填欄位時。

- 預讀沒完成也可以開始，只是 BLAST 那一步會久一點。
- 資料庫大於電腦記憶體的一半時不預讀，第一次比對仍會較慢。
- 換資料庫會取消前一個預讀。同一個資料庫第二次以後通常已在快取裡。預讀只讀不寫，不影響結果。

### 為什麼有些物種沒有中文名？

中文名來自中文名對照表，以臺灣的魚為主。結果會是以下三種之一：

| 情形 | 原因 |
| --- | --- |
| 中文名與科都有 | 物種在對照表裡 |
| 只有科，物種中文名空白 | 對照表沒有這個物種，由屬名查到科；臺灣以外的魚多半如此 |
| 全部空白 | 連屬都查不到，通常是寫法特殊的名稱 |

要自己補中文名，見「想改某個物種的中文名」。

### 結果的學名是 `N/A`

BLAST 資料庫沒有這條序列的物種資訊：資料庫資料夾缺 taxdb 檔，或建庫時查不到物種（見「建立 BLAST 資料庫」）。

### 視窗上方出現「程式不是最新版本」或「工具檢查失敗」

按橫幅上的「詳細」看原因，確認網路後重新執行啟動檔。

- 程式不是最新版本：自動更新沒有成功，目前執行的是舊版。通常是沒有網路，或資料夾裡的程式檔被修改過。
- 工具檢查失敗：外部工具沒有下載成功，「詳細」會寫是哪一個。這不會擋住填欄位，按下「開始分析」時會再檢查一次。

### 樣本顯示「沒有結果」

流程沒有出錯，但這個樣本在某一步之後沒有剩下序列，原因寫在該列，例如：

- 修剪後沒有 read：找不到 Primer，丟棄數量記在 log 檔。到「參數」確認 Primer 組合。
- 沒有任何序列的長度達到門檻，或沒有任何 read 對合併成功。
- 沒有任何 ZOTU：沒有序列重複出現達 8 次（讀數太少）。

### 樣本配不上對

欄位下方會寫出第一個配不上的檔案。確認每個樣本都有 R1 與 R2，且兩個檔名只差在 `R1`／`R2`。
資料夾裡每個 `.fastq`／`.fq`（含 `.gz`）都必須配成對；合併過的或單端的檔案會讓整批被拒絕，請先移出資料夾。

### 「開始分析」按不下去

底部會寫「還缺：…」，列出還沒填的欄位。
編號變紅的步驟有問題，原因寫在該欄位下方；改好後按鈕就會恢復。
按下去之後才發現的問題（例如輸出資料夾裡的舊檔刪不掉），底部會寫「無法開始：…」，欄位問題要改好欄位才能再按。

### 想改某個物種的中文名

寫在補充表 `ref/custom_ref.xlsx`：按「分析設定」中對照表那一列的「補充表」開啟它（不存在時會先建立空表），寫法見「參考」的「補充表」。

### 怎麼回報問題？

點側邊欄左下角的版本號，選「回報問題」，會複製版本、環境與工具狀態。
貼給維護者，附上錯誤畫面的截圖與輸出資料夾的 `versions.txt`。更完整的紀錄在 `app/logs/trim2sort.log`，也可以按「Log」查看。

視窗標題與側邊欄左下角都有版本號，點開後選單最上面是完整標示，例如 `v5.0.0（61fa259、本機有修改）`。
括號裡第一項是程式碼的確切版本；「本機有修改」代表資料夾裡的程式被改過，「落後 N 個更新」代表自動更新沒有成功。
選單裡也有「更新日誌」。

### 介面可以換成英文嗎？

可以。點側邊欄右下角的地球圖示，選「English」。選擇會被記住，已填的欄位會保留。
視窗、對話框、`versions.txt`、黑色視窗與 log 檔都會換成英文；本說明不翻譯，啟動檔自己印的狀態訊息固定是英文。

## 參考

### 快捷鍵與介面行為

| 按鍵 | 作用 |
| --- | --- |
| `Ctrl+Enter` | 開始分析（欄位齊全時） |
| `Ctrl+O` | 在「結果」分頁開啟結果資料夾 |
| `Ctrl+1`／`Ctrl+2`／`Ctrl+3` | 切到 NGS／Sanger／資料庫 |
| `Ctrl+,` | 目前分析頁（NGS 或 Sanger）的設定 |
| `Ctrl+L` | 開關 Log |
| `F1` | 使用說明 |

- 取消只能按「取消」，沒有綁 `Esc`。
- 上次選的類型與兩頁各自的資料夾會被記住；切換類型不會清掉另一頁。
- Log 面板顯示最近 5000 行，完整紀錄在 `app/logs/trim2sort.log`。
- 錯誤與提醒寫在欄位下方或視窗上方，不跳對話框；例外是分析中關視窗的確認與開不了檔案這類系統錯誤。

### NGS 流程的九個步驟

| 步驟 | 內容 | 工具 | 輸出資料夾 |
| --- | --- | --- | --- |
| A · Primer | 移除 Primer；找不到 Primer 或修剪後沒有序列的 read 丟棄（數量記在 log 檔） | cutadapt | `A_primer_trimming` |
| B · 合併 | 合併配對的正向與反向 read | VSEARCH | `B_merged` |
| C · 品質 | 從第一個品質等於或低於門檻（預設 20）的位置截斷 | VSEARCH | `C_quality` |
| D · 長度 | 保留長度達門檻（預設 150 bp）的序列 | VSEARCH | `D_length` |
| E · 去重 | 合併完全相同的序列 | VSEARCH | `E_uniques` |
| F · ZOTU | 去除雜訊與嵌合體，得到 ZOTU（同一序列至少出現 8 次） | VSEARCH | `F_OTUs` |
| G · OTU 表 | 計算每條 ZOTU 的讀數 | VSEARCH | `G_OTUtable` |
| H · BLAST | 每條 ZOTU 與資料庫比對，取前三筆 | blastn | `H_blasts` |
| I · 整理 | 整理成 Excel | — | `I_sorted_blasts` |

Sanger 只有四步：讀取 ab1 → 修剪 → BLAST → 整理成 Excel。
修剪用 cutadapt 移除 Primer（與 Primer 之外的序列），並修剪兩端品質低於 30 的鹼基。

### 結果檔的欄位

| 欄位 | 意義 |
| --- | --- |
| OTU | ZOTU 編號 |
| Identity／Coverage | 與資料庫序列的相似度／涵蓋率（%） |
| Scientific_name | 資料庫中的學名；`N/A` 代表資料庫沒有這條序列的物種資訊 |
| Stat | 這一列的類別，見下表 |
| Reads／Ratio | 讀數，以及佔該樣本總讀數的比例（各列加總為 1） |
| Accession_number | 比對到的資料庫序列編號 |

| Stat | 底色 | 意義 |
| --- | --- | --- |
| （空白） | 無 | 代表列：Identity 達 97% 的最佳比對，讀數算在這一列 |
| `*DUPE*` | 藍 | 同一條 ZOTU 也達 97% 的其他物種，這段序列無法區分 |
| `*FILTERED*` | 綠 | Identity 未達 97% |
| `*NO HIT*` | 灰 | 有讀數，但資料庫裡沒有任何相近的序列 |

### 結果頁的數字

| 欄位 | 怎麼算 |
| --- | --- |
| 讀數 | 結果檔 Reads 欄的總和 |
| OTU | 不重複的 ZOTU 數（一條 ZOTU 在結果檔可佔好幾列，只算一條；`*FILTERED*`、`*NO HIT*` 的 ZOTU 也算） |
| 物種 | 代表列中不同學名的數目，不含 `N/A` |
| 讀數最多的物種 | 只算代表列，同一學名跨 ZOTU 相加，不含 `N/A`；最多列 3 個，放不下以「+n」收尾 |
| NO HIT | `*NO HIT*` 列的讀數 ÷ 該樣本的總讀數 |

- 物種的百分比也是除以該樣本的總讀數，與結果檔的 Ratio 一致。
- 物種名用對照表的正式中文名，沒有時用學名；英文介面一律用學名。
- 「—」代表沒有算，不是 0。失敗與沒有結果的樣本改寫原因。

### 彙整表與報告

兩者用同一份數字：報告的表與圖直接取自 `summary.xlsx`，沒有另外計算。

**`summary.xlsx` 的工作表**

| 工作表 | 內容 |
| --- | --- |
| 物種×樣本 | 寬表。一列一個學名、一欄一個樣本，依全部樣本的總讀數由大到小排列 |
| 各步讀數 | 一列一個樣本，各步驟的數量 |
| 樣本資訊 | 只有使用樣本資訊表時才有；一列一個樣本（含沒有結果的），欄位原樣帶入 |
| 長表 | 各樣本結果檔直接串接，加上 `Sample` 欄，值不改；與 `summary_long.csv` 相同 |
| DUPE 同分物種 | 一列一條有 `*DUPE*` 的 ZOTU |
| 方法 | 這次分析的方法段落（中英文），數值與工具版本取自這次實際用的設定 |
| 說明 | 各欄的定義、沒有結果的樣本與無法計數的檔案 |

容易誤讀的地方：

- **寬表的值**是該學名在該樣本代表列（Stat 空白）的 Reads 加總，不是比例。有中文名對照表時，另有 `Family`、`Family_cn`、`Scientific_name_cn` 三欄，與 `_zh_added` 結果檔相同。
- **空白與 0**：空白是該樣本沒有結果；0 是有結果但沒有這個物種。
- **合計列**接在物種列之後：`N/A` 是學名查不到的代表列；`*FILTERED*` 是沒有比對達 97% 的 ZOTU；`*NO HIT*` 是 BLAST 沒有任何比對的 ZOTU。每一欄全部列的加總等於該樣本的總讀數（結果檔 Reads 欄總和，也就是結果頁的讀數）。
- **`*DUPE*` 沒有讀數**：同一條 ZOTU 的讀數已算在代表列，所以寬表沒有 `*DUPE*` 合計列；同分的物種看「DUPE 同分物種」。共同分類欄：全部學名同屬時寫屬名；不同屬但對照表的科相同時寫科名；否則空白。
- **各步讀數的單位不同**，各欄不可直接相減：

| 欄 | 單位與來源 |
| --- | --- |
| 輸入（read 對） | cutadapt 讀進的 read 對數 |
| A 修剪後（read 對） | `A_primer_trimming` 的 R1 紀錄數 |
| B 合併後（序列） | `B_merged` 的紀錄數；一條序列來自一個 read 對 |
| C 品質截斷後（序列） | `C_quality` 的紀錄數 |
| D 長度過濾後（序列） | `D_length` 的紀錄數 |
| E 獨特序列（條） | `E_uniques` 的紀錄數，是不重複的序列條數，不是讀數 |
| F ZOTU（條） | `F_OTUs` 的紀錄數，是 ZOTU 條數，不是讀數 |
| G 對回 ZOTU 的讀數 | `G_OTUtable` 的 OTU 表讀數總和 |
| I 結果表讀數 | `I_sorted_blasts` 的結果檔 Reads 欄總和，即結果頁的讀數 |
| I 其中 NO HIT 讀數 | 結果檔中 Stat 為 `*NO HIT*` 的 Reads 總和；已包含在前一欄 |

- **G 可能大於 C、D**：G 是把 B 合併後的序列對回 ZOTU 計數，用的是 C、D 過濾之前的序列；C、D 丟掉的序列只要與某條 ZOTU 相似度達 97%，仍會算進 G。
- **「—」是沒有算到**（失敗或沒有跑到的步驟、檔案數不到），不是 0。

**`report.html`**

- 單一檔案，樣式與圖都在檔案裡，沒有 JavaScript、不用連網，可以直接寄給別人。列印用 A4 直式；圖與說明會盡量放在同一頁。滑鼠停在圖的色塊或線上，會顯示原始數值。
- 內容依序是：基本資訊（分析時間、樣本數、資料庫、Primer 與門檻、版本）、各樣本摘要（欄位與結果頁相同）、樣本資訊（有用才有）、各步讀數、三張圖、DUPE 同分物種、方法、這份報告怎麼讀、輸出資料夾裡的檔案。
- 沒有結果的樣本在圖上是虛線框或交叉線，不畫成 0。
- **圖一：各樣本的物種組成**。每條是一個樣本，依讀數比例（%）堆疊。有顏色的物種是各樣本比例加總最高的前幾個，其餘併成「其他物種」；`N/A`、`*FILTERED*`、`*NO HIT*` 用灰階或斜線。有顏色的物種數與併入「其他物種」的物種數寫在圖下。樣本很多時，圖改成橫向長條。
- **圖二：物種×樣本的有無**。列是物種（依出現的樣本數、再依總讀數排序），欄是樣本。深色是代表列讀數大於 0，白色是讀數 0，交叉線是樣本沒有結果（沒有資料）。格子只表示有沒有，不表示讀數多寡。物種太多時只畫出現在最多樣本的前幾個，圖下寫明畫了幾個、省略幾個；完整的在 `summary.xlsx`。
- **圖三：物種累積曲線**。橫軸是完成的樣本數，縱軸是累積的不同物種數（寬表值大於 0 的學名）。實線依流程的樣本順序累積；虛線是把樣本隨機排列多次後的平均，排列次數與亂數種子寫在圖下，同一份資料每次畫出的曲線相同。只計完成的樣本，少於兩個時不畫。
- **DUPE 同分物種**表列數太多時只列前面若干列，其餘寫明數量，完整的在 `summary.xlsx`。

### 長樣本名稱（結果頁的樣本名少了一段）

同一批樣本常有相同的定序批號與 lane，例如 `SXT-3aL-1_BXA66618-1231_L1`。
表格只顯示有差異的前段（`SXT-3aL-1`），共同後綴在摘要列右側顯示一次。

- 只在底線 `_` 處切開；至少 2 個樣本，後綴（含底線）至少 6 個字元；去掉後綴後每個名稱都不是空的、也不重複。
  不符合時（例如兩批混在一起、只有 lane 相同）顯示完整名稱。
- 太長的名稱中段省略，滑鼠停在上面看完整名稱。「開啟」、複製與 Log 一律用完整名稱。

### 中文名對照表

`ref/` 裡檔名以 `ref_` 開頭的 xlsx，程式自動使用最新的一份。要改用別份，按「分析設定」中對照表那一列的「更換」。

| 工作表 | 內容 |
| --- | --- |
| `ref` | 學名 → 中文名、科、科中文名、現行有效名、棲地、分布 |
| `genus` | 屬 → 科、科中文名；物種不在 `ref` 時用來補上科 |
| `about` | 產生日期（`generated_at`）、各欄的來源順序、來源版本與各來源決定的列數 |

每一欄依下表的順序取第一個有結果的來源。來源與順序由實驗室指定（2026-12-13）。

| 欄位 | 來源順序 | 都沒有時 |
| --- | --- | --- |
| 現行有效名 | ECoF → FishBase → WoRMS | 沿用原值，列入 `review.csv`。空白代表學名本身就是有效名 |
| 科 | ECoF → FishBase → 屬表 | 沿用原值，列入 `review.csv` |
| 屬表的科 | `ref` 裡同屬有效名的多數 → FishBase → NCBI | — |
| 科中文名 | 臺灣魚類資料庫魚類名錄 → 舊表 → TaiCOL | 留空，不自行翻譯 |
| 物種中文名 | 魚類名錄 → 異名取有效名在名錄的中文名 → 舊表 → TaiCOL | 留空 |
| 棲地、分布 | 舊表 → ECoF | 留空 |

- **ECoF 是科與有效名的第一順位**：2026-12-13 查完全表的二名法學名。ECoF 的科分得比臺灣的來源新，有些科在魚類名錄與 TaiCOL 還沒有中文名（例如 Harpadontidae、Trachinotidae），這些列的科中文名是空白。
  ECoF 沒有全表的快取時（例如新增了很多學名而沒有加 `--fetch-ecof`），科一律改依 FishBase，避免同一群魚在同一張表分到兩個科；摘要會寫明。
  實際覆蓋數寫在 `about` 工作表的 `ecof` 一列。
- 所有中文都經過用字更正：「鳚」統一為魚類名錄的「䲁」，簡體與日文字形換成繁體，另有逐筆指定的錯字。
- 同一個科在兩張工作表只有一個中文名；屬表的科與 `ref` 裡同屬有效名的科一致（例外列在 `review.csv`）。
- 學名：實驗室原表的學名全部保留，再加上 TaiCOL 的有效名與同模異名、魚類名錄的物種、NCBI 的異名（BLAST 回傳的是 NCBI 的名稱）。

| 來源 | 用在哪裡 | 授權 |
| --- | --- | --- |
| [Eschmeyer's Catalog of Fishes](https://researcharchive.calacademy.org/research/ichthyology/catalog/fishcatmain.asp)（ECoF，加州科學院） | 有效名、科、棲地與分布 | 依網站規定 |
| [FishBase](https://www.fishbase.se)（Source Cooperative 的整包資料，版本寫在 `about`） | 有效名、科、屬表 | CC BY-NC |
| [臺灣魚類資料庫](https://fishdb.sinica.edu.tw)魚類名錄（中研院） | 物種中文名、科中文名 | 依網站規定 |
| [WoRMS](https://www.marinespecies.org) | 有效名 | CC BY 4.0 |
| [臺灣物種名錄 TaiCOL](https://taicol.tw) | 新增的學名、中文名的最後順位 | CC BY 4.0 |
| [NCBI Taxonomy](https://www.ncbi.nlm.nih.gov/taxonomy) | 屬表的範圍、NCBI 的異名 | 公開資料 |

學名與中文名會隨分類修訂改變，BLAST 資料庫用的是 NCBI 當下的學名，對照表越舊，對不上的物種越多。
超過一年沒有重新產生時，分析總結會提醒「中文名對照表產生於 …，已 N 天未更新」，更新方式見下方「更新對照表」。

### 補充表

`ref/custom_ref.xlsx` 放自己要改的中文名與要加的物種。

- 第一列是欄名，至少要有 `Scientific_name`；其餘欄名與 `ref` 工作表相同，只放需要的欄位。
- 有填的格子優先採用，留空的沿用對照表；對照表沒有的學名整列加入。
- 程式更新與對照表更新都不會動到這個檔案。分析總結會顯示「補充表套用 N 筆」。

例：補上臺灣沒有分布、對照表沒有的物種。

| Scientific_name | Scientific_name_cn | Family | Family_cn |
| --- | --- | --- | --- |
| Gadus morhua | 大西洋鱈 | Gadidae | 鱈科 |

### 更新對照表

新版對照表會隨程式更新一起下載，平常不必處理。要自己更新時，在 `app/` 資料夾執行：

```bash
uv run --group ref python scripts/update_ref.py --old 實驗室原表.xlsx
```

- `--group ref` 會另外安裝讀 FishBase 用的 pyarrow（約 28 MB）。一般啟動用不到，所以不在預設相依裡；沒裝時腳本會說明怎麼裝。
- 以 `--old` 指定的舊表為基礎（預設是 `ref/` 裡最新的一份），另存 `ref/ref_<今天日期>.xlsx`，下次分析就會使用。結束時印出摘要。
- 資料留在 `app/logs/ref_update/`，重跑只補缺的。加 `--offline` 只用已下載的資料；離線時快取沒有的學名或科不查詢，摘要寫出筆數。

| 來源 | 取得方式 | 第一次約需 |
| --- | --- | --- |
| 魚類名錄 | 約 142 頁，每頁間隔 11 秒（網站的 robots.txt 規定至少 10 秒）；90 天內不重抓 | 26 分鐘 |
| ECoF | 先按屬查（一個屬一個請求），判定不了的學名才按種查；間隔 5 秒（網站規定每 2 秒最多 1 個）。全表約 6,600 個學名，2026-12-13 實際用了約 4,000 個請求。**預設不查**，要加 `--fetch-ecof`；被網站擋下時腳本會停，不要繞過（同一天曾在約 1,000 個請求後被擋數小時） | 約 6 小時 |
| FishBase | 四個 parquet 檔，約 11 MB | 1 分鐘 |
| WoRMS | 只查 ECoF 與 FishBase 都沒有判定的學名，一次 50 個，間隔 1.2 秒 | 數分鐘 |
| TaiCOL、NCBI | 約 95 MB；科中文名每個科一個請求，間隔 1.2 秒 | 數分鐘 |

- 來源網站拒絕連線（403／429）時腳本停下，不重試也不繞過。ECoF 例外：只停止 ECoF，其餘照常完成，摘要寫明。
- 輸出前會檢查屬表與物種表的科一致、一科一個中文名、沒有「鳚」與簡體字。沒過就不寫出對照表，原因寫在 `summary.txt`。
- 紀錄在 `app/logs/ref_update/`：
  - `summary.txt`：各欄由哪個來源決定的列數、ECoF 的覆蓋數、`review.csv` 各分類的筆數。
  - `changes.csv`：每一格的改動、原因與來源。
  - `review.csv`：要人確認的列，依分類排序。例如科與 ECoF 不同、三個來源都查不到有效名、沒有中文名的科、屬表的科依 NCBI。
  - `skipped.csv`：沒有採用的來源資料與原因。

### 用腳本建立 BLAST 資料庫

在 `app/` 資料夾執行，依提示輸入參數：

```bash
uv run python scripts/make_blastndb_helper.py
```

介面的「BLAST 資料庫」頁做同樣的事（見「BLAST 資料庫」）；腳本適合批次或沒有介面的環境。
需要序列 FASTA、NCBI 的 `nucl_gb.accession2taxid.gz`、`taxdb.tar.gz`、資料庫名稱與輸出資料夾，輸出資料夾的路徑不可以有中文。
也可以用 `--fasta`、`--accession2taxid`、`--taxdb`、`--title`、`--output` 直接指定。不需要修改腳本內容。

- 標頭含多個 accession（以 `;` 連接，例如 MitoFish 把相同序列合併成一筆）時，自動改以其中一個為 ID。
- 同一條序列對應多個物種的清單在 `[資料庫名稱]_multi_taxid.tsv`；這些序列 BLAST 只會報出其中一個物種。
- 查不到物種資訊的序列列在 `[資料庫名稱]_no_taxid.txt`，結果中的學名會是 `N/A`。

## 引用

發表使用本程式得到的結果時，請引用本程式與實際用到的工具。各工具的版本與這次的參數記在輸出資料夾的 `versions.txt`。

**本程式**（版本請改成 `versions.txt` 記錄的那一版）

Lin, C.-H., & Chang, C.-C. (2026). *Trim2Sort* (version 5.0.0) [Computer software]. https://github.com/Andy880828/Trim2Sort

**NGS 流程**（預設值；改過設定時以 `versions.txt` 為準）

| 步驟 | 工具與做法 | 引用 |
| --- | --- | --- |
| 修剪 Primer | cutadapt，成對的 linked adapter，找不到 Primer 的 read 捨棄；預設 Primer 為 MiFish-U | Martin 2011；Miya et al. 2015 |
| 合併配對 | VSEARCH `--fastq_mergepairs`（最多 5 個錯配、錯配率 ≤ 10%、重疊 ≥ 16 bp、允許交錯） | Rognes et al. 2016 |
| 品質與長度 | VSEARCH `--fastq_filter`：在第一個品質 ≤ 20 的位置截斷，捨棄短於 150 bp 的序列 | Rognes et al. 2016 |
| 去重複 | VSEARCH `--fastx_uniques` | Rognes et al. 2016 |
| 去雜訊 | VSEARCH `--cluster_unoise`（UNOISE3，minsize 8、alpha 2.0），得到 ZOTU | Edgar 2016a |
| 去嵌合體 | VSEARCH `--uchime3_denovo` | Edgar 2016b |
| ZOTU 表 | VSEARCH `--usearch_global`，相似度 97% | Rognes et al. 2016 |
| 物種比對 | BLAST+ `blastn`，每條 ZOTU 取前 3 筆；Identity 低於 97% 標為 `*FILTERED*` | Camacho et al. 2009 |

**Sanger 流程**

| 步驟 | 工具與做法 | 引用 |
| --- | --- | --- |
| 讀取 ab1 | Biopython `SeqIO` | Cock et al. 2009 |
| 修剪 | cutadapt：移除兩端的 Primer（`-g`／`-a`，最多兩個），兩端品質修剪（預設 Q30，可在「參數」調整） | Martin 2011 |
| 物種比對 | BLAST+ `blastn` | Camacho et al. 2009 |

**資料來源**

- 參考序列資料庫：依實際使用的來源引用（例如 MitoFish：Zhu et al. 2023；NCBI GenBank）。
- 中文名對照表：Eschmeyer's Catalog of Fishes、FishBase（Froese & Pauly）、臺灣魚類資料庫、WoRMS、TaiCOL、NCBI Taxonomy（Schoch et al. 2020）。

**文獻**

- Camacho, C., Coulouris, G., Avagyan, V., Ma, N., Papadopoulos, J., Bealer, K., & Madden, T. L. (2009). BLAST+: architecture and applications. *BMC Bioinformatics*, 10, 421. https://doi.org/10.1186/1471-2105-10-421
- Cock, P. J. A., Antao, T., Chang, J. T., Chapman, B. A., Cox, C. J., Dalke, A., et al. (2009). Biopython: freely available Python tools for computational molecular biology and bioinformatics. *Bioinformatics*, 25(11), 1422–1423. https://doi.org/10.1093/bioinformatics/btp163
- Edgar, R. C. (2016a). UNOISE2: improved error-correction for Illumina 16S and ITS amplicon sequencing. *bioRxiv*, 081257. https://doi.org/10.1101/081257
- Edgar, R. C. (2016b). UCHIME2: improved chimera prediction for amplicon sequencing. *bioRxiv*, 074252. https://doi.org/10.1101/074252
- Martin, M. (2011). Cutadapt removes adapter sequences from high-throughput sequencing reads. *EMBnet.journal*, 17(1), 10–12. https://doi.org/10.14806/ej.17.1.200
- Miya, M., Sato, Y., Fukunaga, T., Sado, T., Poulsen, J. Y., Sato, K., et al. (2015). MiFish, a set of universal PCR primers for metabarcoding environmental DNA from fishes: detection of more than 230 subtropical marine species. *Royal Society Open Science*, 2(7), 150088. https://doi.org/10.1098/rsos.150088
- Rognes, T., Flouri, T., Nichols, B., Quince, C., & Mahé, F. (2016). VSEARCH: a versatile open source tool for metagenomics. *PeerJ*, 4, e2584. https://doi.org/10.7717/peerj.2584
- Schoch, C. L., Ciufo, S., Domrachev, M., Hotton, C. L., Kannan, S., Khovanskaya, R., et al. (2020). NCBI Taxonomy: a comprehensive update on curation, resources and tools. *Database*, 2020, baaa062. https://doi.org/10.1093/database/baaa062
- Zhu, T., Sato, Y., Sado, T., Miya, M., & Iwasaki, W. (2023). MitoFish, MitoAnnotator, and MiFish Pipeline: Updates in 10 years. *Molecular Biology and Evolution*, 40(3), msad035. https://doi.org/10.1093/molbev/msad035

---

**Produced by 高屏溪男子偶像團體**

維護與開發程式的說明見 [app/docs/ARCHITECTURE.md](app/docs/ARCHITECTURE.md)。
