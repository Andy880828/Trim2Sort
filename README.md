# Trim2Sort

把定序資料整理成「物種清單」的桌面程式：選好資料夾，按一個按鈕，得到每個樣本的物種、讀數與比對品質（Excel）。
支援 NGS（eDNA metabarcoding，配對端 FASTQ）與 Sanger（ab1）兩種資料。僅支援 Windows。

各版本的變化見 [docs/CHANGELOG.md](docs/CHANGELOG.md)。

## 安裝與啟動

1. 取得程式：`git clone https://github.com/Andy880828/Trim2Sort.git`
2. 之後每次都執行資料夾裡的 **`execute(開啟請按我).bat`**。它會依序：
   - 更新程式到最新版；
   - 安裝需要的 Python 套件；
   - 下載分析用的外部工具（VSEARCH、BLAST+）並驗證檔案正確；
   - 開啟程式。

第一次啟動要下載 BLAST+（約 140 MB），需要等幾分鐘；中途斷線會自動續傳。之後啟動只需要幾秒。

**可能遇到的狀況**

- **電腦沒有 Git**：程式不會啟動，黑色視窗會說明原因並自動安裝（或開啟下載頁面）。裝好後重新執行 `.bat`。
- **出現「程式不是最新版本」**：自動更新沒有成功，目前執行的是舊版。對話框會列出原因，通常是沒有網路，或資料夾裡的程式檔被修改過。
- **出現「工具檢查失敗」**：外部工具沒有下載成功，對話框會寫出是哪一個、為什麼。確認網路後重新執行 `.bat` 即可。

## NGS 分析

1. 主畫面按「NGS」。
2. 步驟 1–3（Cutadapt、Vsearch、Blastn）會自動填好，一般不用動。
3. **步驟 4**：選擇 BLAST 資料庫所在的資料夾，再從下拉選單選資料庫。資料庫的路徑不可以有中文。
4. **步驟 5**：選擇樣本資料夾。選完會立刻顯示找到幾個樣本，或是哪個檔案有問題。
5. **步驟 6**：選擇輸出資料夾。**這個資料夾裡上一次的結果會被清掉。**
6. 按「開始分析」。視窗會顯示進度，可以按「取消」（目前這一步跑完才會停）。
7. 結束時會列出每個樣本是「完成」「沒有結果」還是「失敗」與原因，並詢問是否開啟結果資料夾。

上次選的資料夾會被記住。需要改引子、品質門檻、長度門檻或中文名對照表時，按「設定」。

**樣本檔案怎麼命名**

- 每個樣本要有成對的兩個檔案，檔名除了 `R1`／`R2`（或結尾的 `_1`／`_2`）以外完全相同，
  例如 `site1_R1.fastq` 與 `site1_R2.fastq`。樣本名稱是 `R1` 之前的部分（`site1`）。
- 支援 `.fastq`、`.fq`，以及它們的 `.gz` 壓縮檔。
- 資料夾裡只要有一個序列檔配不上對，就會拒絕分析並列出檔名。

**分析做了什麼**

| 步驟 | 內容 | 輸出資料夾 |
| --- | --- | --- |
| 1 | 移除引子；找不到引子、或修剪後沒有剩下序列的讀序會被丟棄（數量記在 log） | `A_primer_trimming` |
| 2 | 合併配對的正向與反向讀序 | `B_merged` |
| 3 | 品質控制：在第一個品質低於門檻（預設 20）的位置截斷 | `C_quality` |
| 4 | 保留長度達到門檻（預設 150 bp）的序列 | `D_length` |
| 5 | 合併完全相同的序列 | `E_uniques` |
| 6 | 去除雜訊與嵌合體，得到 ZOTU（同一序列至少要出現 8 次） | `F_OTUs` |
| 7 | 計算每條 ZOTU 的讀數 | `G_OTUtable` |
| 8 | 每條 ZOTU 與資料庫做 BLAST 比對（取前三筆） | `H_blasts` |
| 9 | 整理成 Excel | `I_sorted_blasts` |

步驟 1 使用 cutadapt，步驟 2–7 使用 VSEARCH，步驟 8 使用 blastn。

**怎麼看結果**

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

輸出資料夾另有 `versions.txt`，記錄這次分析的程式版本、工具版本、引子、門檻與資料庫。

## Sanger 分析

1. 主畫面按「Sanger」。
2. **步驟 1**：選擇資料庫——`Teleostei-12S`（MiFish 引子）或 `Teleostei-COI`。
3. **步驟 2**：選擇放 `.ab1` 檔的資料夾。選完會顯示找到幾個檔案。
4. **步驟 3**：選擇輸出資料夾，按「開始分析」。

**準備工作**：Sanger 用的資料庫要放在程式資料夾底下——`db-12S\12S_Osteichthyes_db` 與 `db-CO1\CO1_Osteichthyes_db`。找不到時會在分析前說明。

**流程**：讀取 ab1 → 用 cutadapt 移除引子（與引子之外的序列）並修剪兩端品質低於 30 的鹼基 → BLAST（每個樣本取最佳的一筆）→ Excel。

**輸出**：檔名以「月.日_N=樣本數」開頭，例如 `12.12_N=24.xlsx` 與含中文名的 `12.12_N=24_zh.xlsx`；同一天同樣本數再跑一次會自動加上時間，不會蓋掉前一次。
樣本編號取自 ab1 的檔名（去掉 `_Primer-Added`）。修剪後沒有剩下序列、或沒有任何比對結果的樣本，會列在表格最前面（只有編號）。

## 中文名對照表

`docs/` 裡檔名以 `ref_` 開頭的 xlsx 是對照表，程式會自動使用最新的一份（NGS 可在「設定」裡改用別的檔案）。
裡面有三張工作表：

| 工作表 | 內容 |
| --- | --- |
| `ref` | 學名 → 中文名、科、科中文名、現行有效名、棲地、分布 |
| `genus` | 屬 → 科、科中文名；物種不在 `ref` 裡時用它補上科 |
| `about` | 這份表是什麼時候、用哪一版來源產生的 |

**結果裡會看到三種情形**

- 中文名與科都有：物種在 `ref` 裡（以臺灣的魚為主）。
- 只有科（有些連科中文名也沒有）、物種中文名空白：`ref` 沒有這個物種，只能由屬名知道它是哪一科。資料庫裡臺灣以外的魚多半是這種。
- 全部空白：連屬都查不到，通常是資料庫裡寫法特殊的名稱。

以實驗室的 12S 資料庫（14,334 個學名）來算：約 18% 有物種中文名，48% 只有科中文名，33% 只有科的學名，不到 1% 全部空白。

### 對照表會過期

魚的學名、歸在哪一科、中文名都會隨分類研究修訂；BLAST 資料庫用的是 NCBI 當下的名稱，對照表放越久，對不上的物種越多。
對照表超過一年沒有重新產生時，分析結束的總結會多一行提醒；產生日期也寫在 `about` 工作表的 `generated_at`。

### 更新方式

平常不用做任何事：新版對照表會跟著程式更新一起下載。想自己更新時，在專案資料夾執行：

```bash
uv run python scripts/update_ref.py
```

它會以目前的對照表為基礎，另存一份 `docs/ref_<今天日期>.xlsx`，程式下次分析就會用新的這份。執行結束時會印出摘要，例如：

```text
舊表列數: 3721
中文名與 TaiCOL 相同 (不動): 3119
中文名不一致, 保留舊值並列入待確認 (review.csv): 145
填入有效名 (舊表空白): 15
更新科 (Family): 41
新增列 - TaiCOL 有效名: 129
新增列 - TaiCOL 異名: 1793
新表物種列數: 5641
輸出: docs\ref_20261212.xlsx
```

- 第一次執行要下載約 90 MB 的分類資料並查詢約 300 個科，需要 15–20 分鐘；資料會留在 `logs/ref_update/`，30 天內重跑不必重新下載。
- **不會改掉你原有的中文名**：來源的中文名和表裡的不一樣時保留原本的，並列在 `logs/ref_update/review.csv` 讓人決定；
  要採用哪一個，直接打開對照表修改那一格即可。所有改動逐筆記在 `changes.csv`，沒有採用的來源紀錄與原因在 `skipped.csv`。
- 來源查不到的物種原樣保留，所以自己加進 `ref` 工作表的列不會被更新洗掉。新增時欄位名稱與順序不要動。
- 沒有網路時可以加 `--offline` 只用先前下載的資料；來源網站拒絕連線時腳本會直接停下，不會重試。

### 資料來源

- 物種的學名、有效名與中文名、科的中文名：[臺灣物種名錄 TaiCOL](https://taicol.tw)（CC BY 4.0）。
- 屬與科的對應：[NCBI Taxonomy](https://www.ncbi.nlm.nih.gov/taxonomy)。
- 棲地與分布兩欄沿用舊表，新增的物種這兩欄是空白。

## 語言

主畫面可以切換「中文／English」。切換後所有視窗、對話框、`versions.txt`，以及黑色視窗與 log 裡的訊息都會使用該語言；
選擇會被記住。只有 `.bat` 自己印的那幾行狀態訊息固定是英文。

## 建立 BLAST 資料庫

```bash
uv run python scripts/make_blastndb_helper.py
```

依提示輸入：序列 FASTA、NCBI 的 `nucl_gb.accession2taxid.gz`、`taxdb.tar.gz`、資料庫名稱、輸出資料夾（路徑都不可以有中文）。
也可以用 `--fasta`、`--accession2taxid`、`--taxdb`、`--title`、`--output` 直接指定。不需要也不要修改腳本內容。

- 標頭含多個 accession（以 `;` 連接，例如 MitoFish 把相同序列合併成一筆）時，會自動改以其中一個 accession 為 ID。
  同一條序列對應多個物種的清單寫在 `[資料庫名稱]_multi_taxid.tsv`——這些序列 BLAST 只會報出其中一個物種。
- 查不到物種資訊的序列列在 `[資料庫名稱]_no_taxid.txt`，它們在結果中的學名會是 `N/A`。

## 版本與回報問題

- 視窗標題顯示版本號；主畫面底部是完整標示，例如 `v4.3.0 (61fa259, 本機有修改)`。括號裡是程式碼的確切版本，
  「本機有修改」代表資料夾裡的程式被改過，「落後 N 個更新」代表自動更新沒有成功。
- 回報問題時：在分析視窗上方按「回報問題」，把複製的內容貼給維護者，並附上錯誤對話框的截圖與輸出資料夾的 `versions.txt`。
  更詳細的紀錄在 `logs/trim2sort.log`。

## 給開發者

**外部工具**：版本、下載網址、sha256 與查找方式都在 `dependencies/tools.toml`，執行檔不進 git。
查找順序是 GUI 欄位 → 環境變數（`TRIM2SORT_CUTADAPT`、`TRIM2SORT_VSEARCH`、`TRIM2SORT_BLASTN`、`TRIM2SORT_MAKEBLASTDB`）→ `dependencies/`（cutadapt 為 `.venv`）→ `PATH`。
`dependencies/` 內與清單雜湊不符的檔案會被備份成 `.bak` 後換回清單版本；要用自備的執行檔請用環境變數或 GUI 指定。
升級工具時修改 `tools.toml` 的 `url`、`version` 與各個 `sha256`；cutadapt 則改 `pyproject.toml` 後執行 `uv lock`。

```bash
uv run python -m src.utils.tools           # 下載缺少的工具並列出狀態
uv run python -m src.utils.tools --check   # 只檢查，不下載
uv run ruff check . && uv run ruff format --check . && uv run ty check && uv run pytest
uv run python scripts/draw_logo.py         # 重新產生標誌 (static/)
```

**文字與翻譯**：原始碼裡給使用者看的文字一律寫中文並經過 `tr()`，英文翻譯在 `src/utils/translations/`。
漏了 `tr()` 或漏翻譯時 `tests/test_i18n.py` 會失敗。

**啟動批次檔**必須是純 ASCII、CRLF 換行（原因寫在檔案開頭），`tests/test_launcher.py` 會檢查。

**發布新版本**

1. 修改 `pyproject.toml` 的 `version`，執行 `uv lock`。
2. 在 `docs/CHANGELOG.md` 最上面加一段 `## vX.Y.Z - YYYY-MM-DD`。
3. 跑上面那行檢查（會確認版本號、更新日誌與 `uv.lock` 一致）→ commit → `git tag vX.Y.Z` → `git push --tags`。

版本號規則：結果可能改變、或使用者需要重新安裝東西時進位第一碼，新增功能進位第二碼，只修問題進位第三碼。

```
Trim2Sort/
├── execute(開啟請按我).bat   # 更新、安裝、下載工具、啟動
├── src/
│   ├── main.py              # 主畫面
│   ├── ngs.py               # NGS 視窗與流程
│   ├── sanger.py            # Sanger 視窗與流程
│   └── utils/               # 工具管理、語言、背景執行、介面共用元件等
├── scripts/                 # 建庫腳本、Git 安裝引導、標誌產生
├── tests/
├── dependencies/tools.toml  # 外部工具清單
├── static/                  # 標誌、Sanger 用的引子
├── docs/                    # 更新日誌、中文名對照表、進度追蹤
└── logs/                    # 執行紀錄、上次的選擇
```

## 未來規劃

- 修正中文名對照表中有誤的 valid name
- 改進 Sanger 結果的排序方式
- 在 NGS 分析中加入 DADA2 去噪方法

**Produced by 高屏溪男子偶像團體**
