# Trim2Sort

把定序資料整理成「物種清單」的桌面程式：選好資料夾，按一個按鈕，得到每個樣本的物種、讀數與比對品質（Excel）。
支援 NGS（eDNA metabarcoding，配對端 FASTQ）與 Sanger（ab1）兩種資料。僅支援 Windows。

各版本的變化見 [app/docs/CHANGELOG.md](app/docs/CHANGELOG.md)。

## 安裝與啟動

1. 取得程式：`git clone https://github.com/Andy880828/Trim2Sort.git`
2. 之後每次都執行資料夾裡的 **`execute(開啟請按我).bat`**。它會依序：
   - 更新程式到最新版；
   - 安裝需要的 Python 套件；
   - 下載分析用的外部工具（VSEARCH、BLAST+）並驗證檔案正確；
   - 開啟程式。

第一次啟動要下載 BLAST+（約 140 MB），需要等幾分鐘；中途斷線會自動續傳。之後啟動只需要幾秒。

資料夾裡一般只會用到 `execute(開啟請按我).bat`、`README.md`、`ref/`（中文名對照表）與自備的資料庫資料夾；`app/` 是程式本體，不需要打開。從 5.0 以前的版本更新時，第一次啟動會自動把已下載的工具、設定與 log 搬進 `app/`，不必重新下載；搬移的內容會印在黑色視窗裡。

**可能遇到的狀況**

- **電腦沒有 Git**：程式不會啟動，黑色視窗會說明原因並自動安裝（或開啟下載頁面）。裝好後重新執行 `.bat`。
- **視窗上方出現「程式不是最新版本」**：自動更新沒有成功，目前執行的是舊版。按「詳細」看原因，通常是沒有網路，或資料夾裡的程式檔被修改過。
- **視窗上方出現「工具檢查失敗」**：外部工具沒有下載成功，「詳細」會寫出是哪一個、為什麼。確認網路後重新執行 `.bat`。這不會擋住操作，開始分析時會再檢查一次。

## 介面

單一深色視窗：左邊是側邊欄，右邊是工作區（最小 900×540，高度不足時自動縮小間距）。

- **側邊欄**：標誌；目前類型（NGS 或 Sanger）的「分析」「結果」兩個項目（結果旁是樣本數；沒有結果或分析中停用）；「切換到 Sanger／NGS」；蝦虎；頁尾的版本（點開有工具狀態、更新日誌、回報問題、顯示 Log）、使用說明、語言。
  上次選的類型與兩頁各自的欄位會被記住，切換類型不會清掉另一頁；分析中不能切換。
- **蝦虎**：側邊欄下方的小魚，用一兩句話說明現在在做什麼：還缺哪個欄位、這一步在處理什麼、結果怎麼看。只是提示，不影響分析；點牠會換一句話（分析進行中不換，只有表情與小動作）。
- **工作區**：上方是標頭（類型 › 頁面，右側一項摘要：參數、已執行時間或用時）；中間是內容；下方是動作列，沒填完寫「還缺: …」，齊了寫「可以開始: N 個樣本 → 輸出資料夾」。
  - **分析**：「樣本與資料庫」的三個步驟（編號圓：目前要填的是黃色，填好打勾，有問題變紅，欄位下方即時說明），以及「分析設定」的「參數」（NGS 點開設定對話框；Sanger 顯示 Primer 與修剪門檻）與「中文名對照表」（目前檔案、產生日期、「補充表」「更換」）。
  - **執行中**：表單換成進度面板：里程碑（NGS 是 A–I 九步，Sanger 是 1–4）、「樣本 k／n」（每樣本一格，超過 24 個改成進度條）、唯讀的「這次的設定」。已執行時間在標頭，動作列上緣的黃線是總進度，視窗標題顯示百分比。
  - **結果**：結束後自動切到「結果」分頁並閃爍工作列。流程中斷（不是單一樣本失敗）時整頁改顯示錯誤，附「開啟 Log」「複製錯誤訊息」「回報問題」。
- 「Log」展開即時 log（最近 5000 行，完整紀錄在 `app/logs/trim2sort.log`）。錯誤與提醒顯示在欄位下方或視窗上方的橫幅，不跳對話框；例外：分析中關視窗會確認，系統錯誤（例如開不了檔案）會跳錯誤框。
- **快捷鍵**：`Ctrl+Enter` 開始分析（欄位齊全時）、`Ctrl+O` 在「結果」分頁開啟結果資料夾、`Ctrl+1`／`Ctrl+2` 切到 NGS／Sanger、`Ctrl+,` NGS 設定、`Ctrl+L` 開關 Log、`F1` 使用說明。Tab 鍵先走工作區再走側邊欄；分析中沒有綁 `Esc` 取消，取消只能按按鈕。

## NGS 分析

1. 側邊欄按「切換到 NGS」（或 `Ctrl+1`）。
2. **步驟 1 資料庫**：選擇 BLAST 資料庫所在的資料夾（按「選擇」、拖放資料夾或直接貼上路徑），再從「使用的資料庫」下拉選資料庫。路徑不可以有中文。缺 taxdb 檔時欄位下方會警告，不擋開始。
3. **步驟 2 樣本資料夾**：選完立刻顯示找到幾個樣本，或是第一個有問題的檔案；可展開看完整清單。有檔案配不上對時不能開始。
4. **步驟 3 輸出資料夾**：**這個資料夾裡上一次的結果會被清掉**，有舊結果時欄位下方會先警告。不可以與樣本資料夾相同。
5. 按「開始分析」。「取消」要等目前這一步跑完才會停；取消後輸出資料夾裡是未完成的中間檔，不要使用（「結果」分頁也會維持停用）。
   開始分析時會清空上一輪的結果；結束後在「結果」分頁看每個樣本是「完成」「沒有結果」還是「失敗」與原因。

上次選的資料夾會被記住。Primer、品質門檻、長度門檻與三個外部工具的路徑在「分析設定」的「參數」調整（只對這次執行有效，可「還原預設」）。中文名對照表在同一區的「更換」。

**BLAST 資料庫預讀**：資料庫資料夾與資料庫都選好後，程式在背景把資料庫檔案從頭讀過一遍，讓作業系統先放進檔案快取（只讀不寫，不啟動外部程式，不影響分析）。
第一次 BLAST 比對慢，是因為資料庫要先從硬碟讀進記憶體；預讀把這段時間移到填欄位的時候。換資料庫會取消前一個預讀；預讀沒完成就開始分析也可以，只是 BLAST 那一步會久一點（蝦虎會說明）。記憶體不足以容納資料庫時（資料庫超過實體記憶體的一半）不預讀，因為快取放不下，預讀只會讓硬碟白忙。同一個資料庫第二次以後通常已在快取裡。

**樣本檔案怎麼命名**

- 每個樣本要有成對的兩個檔案，檔名除了 `R1`／`R2`（或結尾的 `_1`／`_2`）以外完全相同，
  例如 `site1_R1.fastq` 與 `site1_R2.fastq`。樣本名稱是 `R1` 之前的部分（`site1`）。
- 支援 `.fastq`、`.fq`，以及它們的 `.gz` 壓縮檔。
- 資料夾裡只要有一個序列檔配不上對，就會拒絕分析並列出檔名。

**分析做了什麼**

| 步驟 | 內容 | 輸出資料夾 |
| --- | --- | --- |
| 1 | 移除 Primer；找不到 Primer、或修剪後沒有剩下序列的讀序會被丟棄（數量記在 log） | `A_primer_trimming` |
| 2 | 合併配對的正向與反向讀序 | `B_merged` |
| 3 | 品質控制：在第一個品質低於門檻（預設 20）的位置截斷 | `C_quality` |
| 4 | 保留長度達到門檻（預設 150 bp）的序列 | `D_length` |
| 5 | 合併完全相同的序列 | `E_uniques` |
| 6 | 去除雜訊與嵌合體，得到 ZOTU（同一序列至少要出現 8 次） | `F_OTUs` |
| 7 | 計算每條 ZOTU 的讀數 | `G_OTUtable` |
| 8 | 每條 ZOTU 與資料庫做 BLAST 比對（取前三筆） | `H_blasts` |
| 9 | 整理成 Excel | `I_sorted_blasts` |

步驟 1 使用 cutadapt，步驟 2–7 使用 VSEARCH，步驟 8 使用 blastn。

**結果頁**：每列一個樣本：狀態、樣本、讀數、OTU（ZOTU 的條數）、物種數、讀數最多的物種、NO HIT、開啟結果檔。失敗與沒有結果的列改顯示原因；排序是失敗 → 沒有結果 → 完成。

- **讀數最多的物種**：最多列 3 個，放不下以「+n」收尾；用對照表的正式中文名，沒有時顯示學名，英文介面一律是學名。百分比＝該物種讀數 ÷ 該樣本的總讀數；只算代表列（Stat 空白），學名 `N/A` 的不算。
- **NO HIT**：`*NO HIT*` 列的讀數 ÷ 該樣本的總讀數，分母與上面相同。「—」代表沒有算，不是 0。
- **共同後綴**：同一批樣本常有相同的定序批號與 lane（例如 `_BXA66618-1231_L1`），表格只顯示有差異的前段，共同後綴在摘要列右側顯示一次。
  只在底線 `_` 的邊界切；至少 2 個樣本、後綴（含底線）至少 6 個字元、去掉後名稱不為空也不重複，才會省略；兩批混在一起或只有 lane 相同時顯示完整名稱。
  「開啟」、複製與 Log 一律用完整名稱；太長的名稱中段省略，完整名稱在 tooltip。

**怎麼看結果檔**

`I_sorted_blasts` 裡每個樣本有兩個檔案：`[樣本名稱].xlsx`，以及多了中文名等資訊的 `[樣本名稱]_zh_added.xlsx`。

| 欄位 | 意義 |
| --- | --- |
| OTU | ZOTU 編號 |
| Identity／Coverage | 與資料庫序列的相似度／涵蓋率（%） |
| Scientific_name | 資料庫中的物種學名；`N/A` 代表資料庫沒有這條序列的物種資訊 |
| Stat | 見下表；空白代表這是該 ZOTU 的代表結果 |
| Reads／Ratio | 讀數，以及佔該樣本全部讀數的比例（各列加總為 1） |
| Accession_number | 比對到的資料庫序列編號 |

| Stat | 底色 | 意義 |
| --- | --- | --- |
| （空白） | 無 | Identity 達 97% 的最佳比對，讀數算在這一列 |
| `*DUPE*` | 藍 | 同一條 ZOTU 也達 97% 的其他物種（無法靠這段序列區分） |
| `*FILTERED*` | 綠 | Identity 未達 97% |
| `*NO HIT*` | 灰 | 有讀數，但資料庫裡沒有任何相近的序列 |

輸出資料夾另有 `versions.txt`，記錄這次分析的程式版本、工具版本、Primer、門檻與資料庫。

## Sanger 分析

1. 側邊欄按「切換到 Sanger」（或 `Ctrl+2`）。
2. **步驟 1 資料庫**：`Teleostei-12S`（MiFish Primer）或 `Teleostei-COI`。
3. **步驟 2 樣本資料夾**：放 `.ab1` 檔的資料夾。顯示找到幾個檔案；沒有 ab1 或樣本編號重複時不能開始。
4. **步驟 3 輸出資料夾**：欄位下方顯示結果檔名。按「開始分析」；步驟之間可以取消。

- **準備工作**：Sanger 用的資料庫要放在程式資料夾底下——`db-12S\12S_Osteichthyes_db` 與 `db-CO1\CO1_Osteichthyes_db`。找不到時會在開始前說明。
- **流程**：讀取 ab1 → 用 cutadapt 移除 Primer（與 Primer 之外的序列）並修剪兩端品質低於 30 的鹼基 → BLAST（每個樣本取最佳的一筆）→ Excel。
- **輸出**：檔名以「月.日_N=樣本數」開頭，例如 `12.12_N=24.xlsx` 與含中文名的 `12.12_N=24_zh.xlsx`；同一天同樣本數再跑一次會自動加上時間，不會蓋掉前一次。
  樣本編號取自 ab1 的檔名（去掉 `_Primer-Added`）。修剪後沒有剩下序列、或沒有任何比對結果的樣本，會列在表格最前面（只有編號）。

## 中文名對照表

`ref/` 裡檔名以 `ref_` 開頭的 xlsx，程式自動使用最新的一份。三張工作表：

| 工作表 | 內容 |
| --- | --- |
| `ref` | 學名 → 中文名、科、科中文名、現行有效名、棲地、分布 |
| `genus` | 屬 → 科、科中文名；物種不在 `ref` 時用來補上科 |
| `about` | 產生日期、來源版本、各欄的來源 |

**結果會有三種情形**

- 中文名與科都有：物種在 `ref` 裡（以臺灣的魚為主）。
- 只有科、物種中文名空白：`ref` 沒有這個物種，由屬名得知科。資料庫裡臺灣以外的魚多半如此。
- 全部空白：連屬都查不到，通常是寫法特殊的名稱。

以實驗室的 12S 資料庫（14,334 個學名）計算：19% 有物種中文名，47% 只有科中文名，33% 只有科的學名，不到 1% 全部空白。

### 各欄的來源

| 欄位 | 來源 |
| --- | --- |
| 物種中文名、科、科中文名 | [臺灣物種名錄 TaiCOL](https://taicol.tw)（CC BY 4.0） |
| 現行有效名 | [WoRMS](https://www.marinespecies.org)；查不到時用 [GBIF](https://www.gbif.org) |
| NCBI 的舊學名、屬與科的對應 | [NCBI Taxonomy](https://www.ncbi.nlm.nih.gov/taxonomy) |
| 棲地、分布 | 沿用 2024 年的舊表，不會更新；新增的物種這兩欄空白 |

### 補充表

自己要改的中文名、要加的物種，寫在 `ref/custom_ref.xlsx`。「分析設定」中對照表那一列的「補充表」會開啟它，檔案不存在時先建立只有欄名的空表：

- 第一列是欄名，至少要有 `Scientific_name`，其餘欄名與 `ref` 工作表相同，只放需要的欄位即可。
- 有填的格子優先採用，留空的格子沿用對照表；對照表沒有的學名會整列加入。
- 這個檔案不會被程式更新或對照表更新動到。分析總結會顯示「補充表套用 N 筆」。

例：對照表沒有的物種（臺灣沒有分布），補上中文名與科。

| Scientific_name | Scientific_name_cn | Family | Family_cn |
| --- | --- | --- | --- |
| Gadus morhua | 大西洋鱈 | Gadidae | 鱈科 |

### 對照表會過期

學名、科與中文名會隨分類修訂而改變，BLAST 資料庫用的是 NCBI 當下的名稱，對照表越舊，對不上的物種越多。
超過一年沒有重新產生時，分析總結會提醒；產生日期在 `about` 工作表的 `generated_at`。

### 更新方式

新版對照表會隨程式更新一起下載，平常不必處理。要自己更新時，在 `app/` 資料夾執行：

```bash
uv run python scripts/update_ref.py
```

它以目前的對照表為基礎，另存 `ref/ref_<今天日期>.xlsx`，下次分析就會使用。結束時印出摘要，例如：

```text
舊表列數：5641
中文名採用 TaiCOL（與舊值不同）：145
有效名依 WoRMS 判定的列：6372
有效名依 GBIF 判定的列：56
新增列 - NCBI 異名：1062
新表物種列數：6703
輸出：ref\ref_20261212.xlsx
```

- 第一次執行要下載約 90 MB 的分類資料並查詢三個名錄，約 30 分鐘；資料留在 `app/logs/ref_update/`，30 天內重跑不必重新下載。
- 每一筆改動記在 `app/logs/ref_update/changes.csv`，名錄查不到而沿用舊值的、科與 NCBI 不同的列在 `review.csv`（只列出，不自動改），沒有採用的來源紀錄與原因在 `skipped.csv`。
- 加 `--offline` 只用先前下載的資料。來源網站拒絕連線時腳本會停下，不會重試。

## 語言

側邊欄頁尾的地球圖示可以切換「中文／English」。切換後所有視窗、對話框、`versions.txt`，以及黑色視窗與 log 裡的訊息都會使用該語言；
選擇會被記住，欄位內容會保留，分析中不能切換。說明視窗顯示的是本文件，不翻譯。只有 `.bat` 自己印的那幾行狀態訊息固定是英文。

## 建立 BLAST 資料庫

```bash
uv run python scripts/make_blastndb_helper.py
```

在 `app/` 資料夾執行，依提示輸入：序列 FASTA、NCBI 的 `nucl_gb.accession2taxid.gz`、`taxdb.tar.gz`、資料庫名稱、輸出資料夾（路徑都不可以有中文）。
也可以用 `--fasta`、`--accession2taxid`、`--taxdb`、`--title`、`--output` 直接指定。不需要也不要修改腳本內容。

- 標頭含多個 accession（以 `;` 連接，例如 MitoFish 把相同序列合併成一筆）時，會自動改以其中一個 accession 為 ID。
  同一條序列對應多個物種的清單寫在 `[資料庫名稱]_multi_taxid.tsv`——這些序列 BLAST 只會報出其中一個物種。
- 查不到物種資訊的序列列在 `[資料庫名稱]_no_taxid.txt`，它們在結果中的學名會是 `N/A`。

## 版本與回報問題

- 視窗標題與側邊欄頁尾顯示版本號；點頁尾的版本，選單最上面是完整標示，例如 `v5.0.0 (61fa259, 本機有修改)`。括號裡是程式碼的確切版本，
  「本機有修改」代表資料夾裡的程式被改過，「落後 N 個更新」代表自動更新沒有成功。
- 回報問題時：點頁尾的版本，選「回報問題」（複製版本、環境與工具狀態），把內容貼給維護者，並附上錯誤畫面的截圖與輸出資料夾的 `versions.txt`。
  更詳細的紀錄在 `app/logs/trim2sort.log`，也可以按「Log」看。

## 引用

發表使用本程式得到的結果時，請引用本程式與實際用到的工具。各工具的版本與這次分析的參數記在輸出資料夾的 `versions.txt`。

**本程式**

> Lin, C.-H., & Chang, C.-C. (2026). *Trim2Sort* (version 5.0.0) [Computer software]. https://github.com/Andy880828/Trim2Sort

版本請改成 `versions.txt` 記錄的那一版。

**NGS 流程的處理**（預設值；改過設定時以 `versions.txt` 為準）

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

**Sanger 流程的處理**

| 步驟 | 工具與做法 | 引用 |
| --- | --- | --- |
| 讀取 ab1 | Biopython `SeqIO` | Cock et al. 2009 |
| 修剪 | cutadapt：移除兩端的 Primer（`-g`／`-a`，最多兩個），兩端品質修剪 Q30 | Martin 2011 |
| 物種比對 | BLAST+ `blastn` | Camacho et al. 2009 |

**資料來源**：參考序列資料庫請依實際使用的來源引用（例如 MitoFish：Zhu et al. 2023；NCBI GenBank）。
中文名對照表的來源見上方「中文名對照表」：TaiCOL、WoRMS、GBIF、NCBI Taxonomy（Schoch et al. 2020）。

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

## 給開發者

**外部工具**：版本、下載網址、sha256 與查找方式都在 `app/dependencies/tools.toml`，執行檔不進 git。
查找順序是 GUI 欄位 → 環境變數（`TRIM2SORT_CUTADAPT`、`TRIM2SORT_VSEARCH`、`TRIM2SORT_BLASTN`、`TRIM2SORT_MAKEBLASTDB`）→ `app/dependencies/`（cutadapt 為 `app/.venv`）→ `PATH`。
`dependencies/` 內與清單雜湊不符的檔案會被備份成 `.bak` 後換回清單版本；要用自備的執行檔請用環境變數或 GUI 指定。
升級工具時修改 `tools.toml` 的 `url`、`version` 與各個 `sha256`；cutadapt 則改 `pyproject.toml` 後執行 `uv lock`。

```bash
# 以下指令都在 app/ 資料夾執行
uv run python -m src.utils.tools           # 下載缺少的工具並列出狀態
uv run python -m src.utils.tools --check   # 只檢查，不下載
uv run ruff check . && uv run ruff format --check . && uv run ty check && uv run pytest
```

**介面**用 PySide6（`src/ui/`），在背景執行緒呼叫分析流程並把進度轉回主執行緒。介面的測試是 `tests/test_ui_*.py`（offscreen 平台，不需要人操作，不會開始真的分析）；外殼測試用 `tests/placeholder_page.py` 的頁面替身。

**截圖**：`scripts/ui_preview.py` 把主視窗擺到指定狀態（空白、可開始、執行中、各種錯誤、結果分頁、設定對話框、說明視窗等）並存成 PNG，不會開始分析，也不會動到 `app/logs/ui_state.json`。狀態寫在檔內的 `STATES`，新增畫面時加一列；英文模式的執行期稽核（`tests/test_i18n.py`）也逐一擺出這些狀態，新狀態會自動被掃描。用法：`uv run python scripts/ui_preview.py --help` 列出全部狀態，`--state results-ngs-partial --lang en --out shots` 指定一個。

**文字與翻譯**：給使用者看的文字一律寫中文並經過 `tr()`，英文翻譯在 `src/utils/translations/`（同一個中文鍵只放一處）；漏了 `tr()`、漏翻譯或留下沒人用的翻譯時 `tests/test_i18n.py` 會失敗。

**啟動批次檔**必須是純 ASCII、CRLF 換行（原因寫在檔案開頭）；從檔案開頭到 `git pull` 那一行的長度也不能變（舊版的批次檔更新後會從同一個位置繼續讀新檔），`tests/test_launcher.py` 會檢查。`app/scripts/migrate_layout.ps1` 把 5.0 以前的資料夾結構轉成新的（可重複執行、支援 `-WhatIf`）。

**發布新版本**

1. 修改 `app/pyproject.toml` 的 `version`，執行 `uv lock`。
2. 在 `app/docs/CHANGELOG.md` 最上面加一段 `## vX.Y.Z - YYYY-MM-DD`。
3. 跑上面那行檢查（會確認版本號、更新日誌與 `uv.lock` 一致）→ commit → `git tag vX.Y.Z` → `git push --tags`。
   版本號規則：結果可能改變、或使用者需要重新安裝東西時進位第一碼，新增功能進位第二碼，只修問題進位第三碼。

**資料夾**：`app/` 是程式本體（`src/` 介面與分析流程、`scripts/`、`tests/`、`dependencies/`、`docs/`、`logs/`；`logs/` 不進 git），`ref/` 是中文名對照表與補充表（`custom_ref.xlsx` 不進 git），`db-12S/`、`db-CO1/` 是自備的 Sanger 資料庫（不進 git）。

## 未來規劃

- 修正中文名對照表中有誤的 valid name
- 改進 Sanger 結果的排序方式
- 在 NGS 分析中加入 DADA2 去噪方法

**Produced by 高屏溪男子偶像團體**
