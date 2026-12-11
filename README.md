# Trim2Sort

一個用於 DNA 序列分析的圖形化使用者介面（GUI）應用程式，支援 Sanger 定序與次世代定序（NGS）資料處理與分析。

## 功能特色

- **雙模式支援**：同時支援 Sanger 定序與 NGS 資料分析
- **自動化流程**：整合多個生物資訊工具，提供一鍵式分析流程
- **圖形化介面**：使用 CustomTkinter 建立現代化的使用者介面
- **結果視覺化**：自動標記重複序列與過濾序列，並以 Excel 格式輸出結果

## 系統需求

- **作業系統**：限 Windows
- **Python 版本**：>= 3.12, < 3.14
- **外部工具**（都不需要手動安裝，清單見 `dependencies/tools.toml`）：
  - `cutadapt`：Python 套件，由 `uv sync` 安裝，版本鎖定於 `uv.lock`
  - `vsearch`、BLAST+（`blastn`、`makeblastdb`）：不放在 git 裡，缺少或版本不符時自動下載到 `dependencies/` 並驗證 sha256

## 安裝步驟

1. **複製專案**

   ```bash
   git clone https://github.com/Andy880828/Trim2Sort.git
   cd Trim2Sort
   ```

2. **執行 `execute(開啟請按我).bat`**

   它會依序：更新程式（`git pull`）→ 安裝 Python 套件（`uv sync`）→ 下載缺少的外部工具 → 啟動程式。
   BLAST+ 的下載檔約 140 MB，第一次執行需要等待；中途斷線會自動續傳，下次執行也會接續。
   電腦沒有 Git 時會停下來以中文說明並引導安裝（有 winget 會自動安裝，否則開啟下載頁面），裝好後重新執行即可。

## 外部工具管理

工具的版本、下載網址、sha256 與查找方式都記在 `dependencies/tools.toml`，程式其他地方不寫死路徑。

- **查找順序**：GUI 欄位指定 → 環境變數 → `dependencies/`（cutadapt 為 `.venv`）→ 系統 `PATH`
- **環境變數**：`TRIM2SORT_CUTADAPT`、`TRIM2SORT_VSEARCH`、`TRIM2SORT_BLASTN`、`TRIM2SORT_MAKEBLASTDB`。
  想用自備的執行檔（例如另一版 vsearch）請用環境變數或 GUI 指定，不要直接放進 `dependencies/`——
  那裡的檔案若與清單雜湊不符，會被備份成 `.bak` 後換回清單版本。
- **升級工具**：修改 `tools.toml` 的 `url`、`version` 與各個 `sha256`；cutadapt 則改 `pyproject.toml` 後執行 `uv lock`、`uv sync`。
- **手動下載 / 檢查**：

  ```bash
  uv run python -m src.utils.tools           # 下載缺少的工具並列出狀態
  uv run python -m src.utils.tools --check   # 只檢查，不下載
  ```

程式啟動時與每次按下分析前都會檢查需要的工具是否存在且能執行，有問題會直接跳出說明，不會等到跑一半才失敗。
每次分析使用的程式版本（git commit）與工具版本會寫進輸出資料夾的 `versions.txt`（Sanger 為 `[輸出檔名]_versions.txt`）。

若啟動時出現「程式不是最新版本」，代表 `git pull` 沒有成功、目前跑的是舊版；對話框會列出擋住更新的本機修改檔案。

## 使用方法

### 啟動程式

執行 `execute(開啟請按我).bat` 或直接執行：

```bash
uv run python -m src.main
```

### 使用建庫腳本 (make_blastndb_helper)

```bash
uv run python scripts/make_blastndb_helper.py
```

執行後依提示輸入序列 FASTA、`nucl_gb.accession2taxid.gz`、`taxdb.tar.gz` 的路徑、資料庫名稱與輸出資料夾；
也可以直接用參數指定（`--fasta`、`--accession2taxid`、`--taxdb`、`--title`、`--output`）。
**不需要也不要修改腳本內容**——修改受 git 追蹤的檔案會讓 `.bat` 的自動更新被擋下。

建庫前會先檢查 FASTA 標頭：

- 標頭含多個 accession（以 `;` 連接，例如 MitoFish 把相同序列合併成一筆）時，會自動改以其中一個 accession 為 ID
  （第一個查得到 taxid 的）。同一條序列若對應多個物種，清單會寫在輸出資料夾的 `[資料庫名稱]_multi_taxid.tsv`——
  這些序列 BLAST 只會報出其中一個物種。
- 單一 ID 超過 50 字元時 `makeblastdb -parse_seqids` 會拒絕建庫，腳本會先擋下並說明。

### 開發用指令

```bash
uv run ruff check .          # lint
uv run ruff format .         # 格式化
uv run ty check              # 型別檢查
uv run pytest                # 測試
```

### NGS 分析流程

1. 在主畫面選擇「NGS」。
2. 依序確認各個步驟：
   - **步驟 1–3**：`cutadapt`、`vsearch`、`blastn` 會自動偵測，一般不需修改
   - **步驟 4**：選擇資料庫所在的資料夾，再從下拉選單選資料庫
   - **步驟 5**：選擇樣本資料夾（包含配對端 FASTQ 檔案）；選完會顯示找到幾個樣本，或哪個檔案有問題
   - **步驟 6**：選擇輸出資料夾
3. 按「開始分析」。分析中會顯示進度，可以按「取消」（目前這一步跑完後停止）；結束後會顯示每個樣本的結果，並詢問是否開啟結果資料夾。

上次選的資料庫、樣本與輸出資料夾會被記住，下次開啟時自動填入。需要調整引子或門檻時按「設定」。
視窗上方的「使用說明」「更新日誌」可直接查看文件，「回報問題」會複製診斷資訊。

### NGS 分析流程說明

程式會自動執行以下步驟（步驟 2–7 使用 VSEARCH，合併與去噪的門檻沿用原本 USEARCH 的預設值）：

1. **引子修剪**（A_primer_trimming）：使用 cutadapt 移除引子序列；找不到引子或修剪後長度為 0 的讀序會被丟棄，數量記錄於 log
2. **配對端合併**（B_merged）：合併正向與反向讀序
3. **品質控制**（C_quality）：過濾低品質序列（品質分數 < 20）
4. **長度過濾**（D_length）：保留長度 ≥ 150 bp 的序列
5. **序列去重**（E_uniques）：識別並合併重複序列
6. **OTU 生成**（F_OTUs）：建立操作分類單元（OTU）
7. **OTU 表格**（G_OTUtable）：生成 OTU 豐度表格
8. **BLAST 比對**（H_blasts）：與資料庫進行序列比對
9. **結果整理**（I_sorted_blasts）：合併比對結果與 OTU 表格，輸出 Excel 檔案

### 輸出結果

分析完成後，會在輸出資料夾的 `I_sorted_blasts` 目錄中生成以下檔案：

- `[樣本名稱].xlsx`：包含比對結果、讀序數與比例
- `[樣本名稱]_zh_added.xlsx`：額外包含中文物種名稱

**結果標記說明**：

- `*DUPE*`：標記為重複序列（藍色背景）
- `*FILTERED*`：標記為過濾序列（綠色背景，Identity < 97%）
- `*NO HIT*`：有讀數但 BLAST 沒有任何比對結果的 ZOTU（灰色背景）；列出來是為了讓各列 Ratio 加總為 1

## Sanger 分析流程說明

1. 將資料夾內所有 `.ab1` 轉成 FASTQ
2. 使用 cutadapt 移除 primer（`static/primers/` 內的序列與其反向互補）並修剪兩端品質低於 30 的鹼基；修剪後變成空的序列會被丟棄
3. 與所選資料庫進行 BLAST 比對，輸出 Excel（含中文物種名稱的版本檔名結尾為 `_zh`）

## 專案結構

```
Trim2Sort/
├── execute(開啟請按我).bat  # 更新、安裝、下載工具、啟動
├── src/
│   ├── main.py             # 主程式入口
│   ├── ngs.py              # NGS 分析模組
│   ├── sanger.py           # Sanger 分析模組
│   └── utils/tools.py      # 外部工具查找、下載、檢查、版本記錄
├── scripts/                # 建庫腳本
├── tests/                  # 測試
├── dependencies/
│   ├── tools.toml          # 外部工具清單（版本、下載網址、sha256）
│   ├── vsearch/            # 自動下載，不在 git 裡
│   └── blast+/bin/         # 自動下載，不在 git 裡（blastn.exe、makeblastdb.exe）
├── static/primers/         # Sanger 用 primer 檔（COIF1R1.fa、MiFish.fa）
├── docs/                   # 中文物種名稱參考表、更新日誌
└── logs/                   # 執行紀錄
```

## 依賴套件

- `customtkinter >= 5.2.2`：現代化 GUI 框架
- `pandas >= 2.3.3`：資料處理
- `numpy >= 2.3.4`：數值運算
- `openpyxl >= 3.1.5`：Excel 檔案處理
- `biopython >= 1.86`：生物資訊工具
- `cutadapt == 5.2`：NGS 引子修剪
- `natsort >= 8.4.0`：自然排序
- `pillow >= 12.0.0`：影像處理
- `jinja2 >= 3.1.6`：模板引擎

## 注意事項

1. **檔案格式**：NGS 分析需要配對端 FASTQ 檔案（R1 與 R2）
2. **檔案命名**：樣本檔案以檔名配對，R1 與 R2 的檔名除了 `R1`／`R2`（或結尾的 `_1`／`_2`）之外必須完全相同，
   例如 `sample1_R1.fastq` 與 `sample1_R2.fastq`。樣本名稱取 `R1` 之前的部分（`sample1`）。
   資料夾內有配不上的序列檔時會拒絕分析並列出檔名；支援 `.fastq`、`.fq` 與其 `.gz`。
3. **資料庫設定**：使用前請確認 BLAST 資料庫已正確建立
4. **路徑設定**：路徑不可含中文(尤其是 BLAST 資料庫的路徑，blastn 一遇到中文就會報錯)，並且建議使用絕對路徑以避免路徑相關問題。

## 語言

主視窗右上角可以切換「中文／English」。切換後所有視窗、對話框、`versions.txt`，以及黑色視窗（主控台）與 log 裡的訊息都會使用該語言；
選擇會被記住，下次啟動、執行建庫腳本或工具檢查時也沿用。啟動批次檔本身的幾行狀態訊息固定是英文
（批次檔必須是純 ASCII，原因見該檔開頭）。

給開發者：原始碼裡給使用者看的文字一律寫中文並經過 `tr()`，英文翻譯放在 `src/utils/translations/`；
漏掉 `tr()` 或漏翻譯時 `tests/test_i18n.py` 會失敗。

## 版本與回報問題

- 版本號顯示在視窗標題；完整標示（例如 `v4.0.0 (6ec4520, 本機有修改)`）在主視窗底部，
  也寫在每次分析輸出的 `versions.txt` 與 `logs/trim2sort.log`。括號裡是程式碼的確切版本，
  「本機有修改」代表資料夾裡的程式被改過，「落後 N 個更新」代表自動更新沒有成功。
- 回報問題時請附上：主視窗「複製診斷資訊」貼出來的內容、錯誤對話框的截圖、輸出資料夾的 `versions.txt`，
  必要時加上 `logs/trim2sort.log`。
- 各版本的變化見 [docs/CHANGELOG.md](docs/CHANGELOG.md)。

### 發布新版本（維護者）

1. 修改 `pyproject.toml` 的 `version`，執行 `uv lock`。
2. 在 `docs/CHANGELOG.md` 最上面加一段 `## vX.Y.Z - YYYY-MM-DD`。
3. `uv run pytest`（會檢查版本號與更新日誌一致）→ commit → `git tag vX.Y.Z` → `git push --tags`。

版本號規則：結果可能改變或需要使用者重新安裝東西時進位第一碼，新增功能進位第二碼，只修問題進位第三碼。

## 未來規劃

- [ ] 修正中文資料庫中的 valid name 錯誤
- [ ] 改進 Sanger 分析的排序方式
- [ ] 優化 Sanger 分析執行時間
- [ ] 在 NGS 分析中加入 DADA2 去噪方法

**Produced by 高屏溪男子偶像團體**
