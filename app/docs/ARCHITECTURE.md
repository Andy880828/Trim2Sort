# Trim2Sort 架構

給維護與修改程式的人。使用方式見根目錄的 `README.md`，進度與待辦見 `app/docs/PROGRESS.md`。

## §0 接手速覽

- **這是什麼**：PySide6 桌面程式，把 NGS（配對端 FASTQ）與 Sanger（ab1）資料跑成物種清單 Excel。
  分析靠外部工具：cutadapt、VSEARCH、BLAST+。支援 Windows、macOS、Linux。
- **怎麼跑起來**：使用者執行根目錄的啟動檔（Windows：`execute(開啟請按我).bat`、macOS：`execute.command`、Linux：`execute.sh`）；開發時在 `app/` 執行 `uv run python -m src.main`。
- **怎麼跑檢查**（在 `app/`）：

  ```bash
  uv run ruff check . && uv run ruff format --check . && uv run ty check && uv run pytest
  ```

- **動手前先讀**：本文件的「路徑與版本」「翻譯與文字」「啟動檔與舊版轉換」三節，
  以及 `PROGRESS.md` 的「動手前一定要知道的事」。

## 資料夾與責任

工作區（git 根目錄）只放使用者會碰的東西；程式本體全部在 `app/`。

| 位置 | 屬於誰 |
| --- | --- |
| 根目錄 | 使用者：啟動檔（`.bat`、`.command`、`.sh`）、`README.md`、`ref/`（對照表、補充表、自訂 Primer）；5.0 以前 Sanger 固定用的 `db-12S/`、`db-CO1/`（現在資料庫可放任何地方，由使用者在 Sanger 頁自己選） |
| `app/src/` | 分析流程（`ngs.py`、`sanger.py`）、NGS 跨樣本彙整（`summary.py`）、Primer 組合（`primers.py`）、建庫與合併資料庫（`blastdb.py`）、介面（`ui/`）、共用工具（`utils/`） |
| `app/scripts/` | 不在介面裡的工具：更新對照表、建庫、截圖、資料夾轉換 |
| `app/static/` | 圖示、標誌、蝦虎圖 |
| `app/dependencies/` | 外部工具清單 `tools.toml`；執行檔啟動時下載，不進 git |
| `app/logs/` | log、介面紀錄、對照表更新的快取；不進 git |
| `app/videos/` | 示範影片的原始檔（HyperFrames 的 HTML、共用樣板、文稿 `storyboards.md`）；截圖、MP4、`node_modules` 不進 git，製作方式寫在文稿開頭 |

不進 git 的還有 `ref/custom_ref.xlsx` 與 `db-12S/`、`db-CO1/`。

判斷新東西放哪裡，問「它屬於誰」：
分析規則屬於 `ngs.py`／`sanger.py`，不放進介面；只有介面用得到的顯示運算（例如共同後綴）放在介面的 model 層。

## 分析流程與介面的分工

流程模組完全不依賴介面，介面也不重做流程的判斷。

- **`prepare_ngs_run()`／`prepare_sanger_run()`**：開始前的所有檢查，通過才回傳可執行的物件。
  清空輸出資料夾放在所有檢查之後，任何一項沒過都不會刪到上一次的結果。
- **`PreflightError`**（`utils/background.py`）：檢查沒過時丟出，帶 `field`（`database`／`samples`／`outputs`／`tools`／`general`）。
  介面依 `field` 把原因寫在對應欄位下方，所以流程不必知道畫面長什麼樣。
- **背景執行**（`ui/worker.py`）：耗時的 `run()` 在背景執行緒跑，進度以 Qt 訊號回到主執行緒。
  取消只在兩個外部指令之間生效；視窗關閉後執行緒仍要被追蹤，避免下一輪與收尾中的分析同時寫同一個資料夾。
- **頁面與外殼**：`MainWindow` 是外殼（側邊欄、標頭、動作列、Log、橫幅）；NGS／Sanger 是頁面（`AnalysisPageBase` 的子類別）。
  兩頁共用 `ui/analysis.py` 的 `AnalysisPage`：BLAST 資料庫的選法（資料夾 + 下拉、`blast_can_read` 的即時檢查）、
  Primer 組合的記憶與設定對話框（`ui/settings_dialog.py`，兩種分析的差異只在 `SettingsProfile`）都只有這一份；
  頁面只寫自己才有的部分（樣本掃描、門檻、NGS 的預讀）。
  兩者只透過 `page_base.py` 的 `Shell` protocol 與頁面的訊號溝通，外殼測試因此能用 `tests/placeholder_page.py` 的替身頁面。
- **單一樣本與整個流程分開回報**：`SampleStatus` 分「完成／沒有結果／失敗」，分類軸是使用者接下來該做什麼；
  整個流程中斷才改顯示錯誤面板。
- **BLAST 預讀**：`warm_database` 只讀檔案、不啟動外部程式；資料庫大於實體記憶體的 `WARM_MEMORY_RATIO`（0.5）時略過，
  取不到記憶體大小時照常預讀。

## NGS 跨樣本彙整（`src/summary.py`）

彙整是全部樣本跑完後的後處理，不屬於任何一個樣本的步驟，所以不在 `ngs.py`，也不新增步驟資料夾（進度條仍是 A–I）。
`NGSRun.run()` 在 `run_analysis()` 之後呼叫一次 `write_ngs_summary()`，在輸出資料夾根目錄寫 `summary.xlsx` 與 `summary_long.csv`（檔名在 `ngs.SUMMARY_FILES`，`prepare_output_folders()` 開始時與步驟資料夾一起清掉）。
「算」與「寫」分開：`build_summary()` 讀檔算出 `Summary`（寬表、合計列、各步讀數、長表、DUPE、說明），`write_summary_files()` 只把它寫成 xlsx／csv；報告用同一份 `Summary`。

- **只讀已寫好的檔案**：結果表從 `I_sorted_blasts/樣本.xlsx` 讀回（openpyxl，保留 "N/A"）；各步讀數直接數各步的輸出檔（FASTQ／FASTA 紀錄數、OTU 表加總、cutadapt JSON 的 `read_counts.input`），不解析工具的文字輸出。不改每樣本結果檔。
- **寬表的定義**：值是代表列（Stat 空白）的 Reads；學名 N/A、`*FILTERED*`、`*NO HIT*` 各一列合計；`*DUPE*` 列沒有讀數（讀數在代表列），不另列。每欄加總＝該樣本結果檔 Reads 總和（＝結果頁的讀數）。其他帶讀數的 Stat 若出現也會自動多一列，不會讓讀數消失。
- **沒有算到 ≠ 0**：沒有結果的樣本在寬表是空白；各步讀數依 `SampleOutcome.stopped_at`（`run_analysis()` 記下停在哪一步）：失敗從那一步起寫「—」，沒有結果的那一步照數、之後寫「—」。單一檔案數不到也寫「—」，原因進「說明」表與總結的注意事項。
- **中文名與科**：`Reference.annotate()`，與 `_zh_added` 同一套查表。
- **方法段落**：固定樣板（`N_()`）加數值，數值取自 `ngs.py` 的常數（`VSEARCH_MERGE_OPTIONS`、`UNOISE_*`、`OTUTAB_IDENTITY`、`BLAST_MAX_TARGET_SEQS`、`IDENTITY_THRESHOLD`）與開始前的工具檢查結果（`NGSRun.tool_statuses`，寫 `versions.txt` 的同一份）。中英兩段同時寫進檔案，用 `tr_in()`；改流程或常數時要對照樣板的句子。
- **失敗不拖垮分析**：彙整丟例外時 log 記完整錯誤，`AnalysisReport.warnings` 加「彙整表沒有產生」與原因；成功時 `AnalysisReport.summary_xlsx`／`summary_csv` 帶路徑。

## NGS 分析報告（`src/report.py`）

彙整成功後，`NGSRun.run()` 以 `SummaryFiles.data`（同一份 `Summary`）呼叫 `write_ngs_report()`，在輸出資料夾根目錄寫 `report.html`（檔名 `ngs.REPORT_HTML`，也在 `SUMMARY_FILES` 裡，開始時一起清掉）。

- **不另算數字**：表格與圖的讀數全部取自 `Summary`；各樣本摘要表的 OTU 數、物種數、讀數最多的物種取自 `SampleOutcome`（結果頁的定義）。百分比的寫法 `percent_text()` 與 `NOT_COUNTED` 在 `summary.py`，結果頁與報告共用。報告只做畫法上的換算（比例、有無、累積），每個圖形元素以 `data-*` 與 `<title>` 留原始數值。
- **單一檔案、離線**：樣式內嵌、圖是程式直接組的 SVG，沒有 JavaScript、不引用外部資源、不加 Python 相依。
- **只呈現事實**：不做好壞判斷、不設門檻；省略的東西寫明數量（堆疊圖前 `STACK_TOP_SPECIES` 個物種之外併成「其他物種」、熱圖最多 `HEATMAP_MAX_SPECIES` 列、DUPE 表最多 `DUPE_MAX_ROWS` 列）；沒有結果的樣本是虛線框或交叉線，不畫成 0。
- **取捨的常數都在檔頭**：色盤（Paul Tol muted，排列順序讓相鄰色在色覺模擬與灰階下分得開，`tests/test_report.py` 會檢查）、改橫向長條的樣本數、累積曲線的排列次數與亂數種子。
- **失敗不拖垮分析**：寫報告丟例外時 log 記完整錯誤，`AnalysisReport.warnings` 加「報告沒有產生」與原因；成功時 `AnalysisReport.report_html` 帶路徑，NGS 結果頁底部列的「報告」入口才出現。

## 樣本資訊表（`src/sample_info.py`）

使用者自備的一張表（`.xlsx` 讀第一張工作表、`.csv` 讀 UTF-8），每個樣本一列，全部選填。欄位只是跟著樣本走：程式不依任何欄位的值做任何事（不扣除陰性對照、不畫地圖、不做統計）。

- **責任**：讀檔、檢查、對樣本名、產生範本。認得的欄與規則的唯一決定點是 `COLUMNS`（`station`、`date`、`latitude`、`longitude`、`volume_ml`、`replicate`、`sample_type`、`notes`）；範本與「說明」工作表也由它產生。其他欄名原樣帶過，但不可與長表既有的欄同名（不分大小寫；規則取自 `summary.LONG_COLUMNS` 與 `REFERENCE_COLUMNS`，由 `reserved_columns()` 算，不另列一份）。
- **錯誤與提醒的分界**：`SampleInfo.errors` 是表本身不能用（讀不到、CSV 不是 UTF-8、沒有 `sample` 欄、樣本名或欄名重複、欄名與長表衝突、日期或數字格式與範圍不對，每一筆都列出列號、欄名、填了什麼、需要什麼），擋開始直到修好或移除；`SampleInfo.warnings` 是表可以用但對不上樣本資料夾（表裡有、資料夾沒有；資料夾有、表裡沒有；逐一列出），不擋。缺值一律是空白，不是 0。樣本名比對的是彙整表用的完整樣本名（不是「查看清單」裡去掉共同後綴的顯示名）。
- **單一檢查**：`check_sample_info(rows, 樣本名)` 是純函式，`load_sample_info(路徑, 樣本名)` 加上讀檔；NGS 頁（選檔、換樣本資料夾、回到程式時重查）與 `prepare_ngs_run()`（開始前再查一次，有錯誤丟 `PreflightError("sample_info")`，在清空輸出資料夾之前）呼叫同一個。
- **與 `Summary` 的關係**：開始前讀好的 `SampleInfo` 放在 `NGSRun.sample_info`，由 `build_summary()` 存進 `Summary.sample_info`。有使用時：`summary.xlsx` 在「各步讀數」之後多「樣本資訊」工作表（流程的樣本順序，含沒有結果的）、長表與 `summary_long.csv` 最右邊接同樣的欄、「說明」寫用了哪個檔與兩種對不上的清單、報告在「各樣本摘要」之後多一節並在基本資訊多一項；沒有使用時以上都不出現（「說明」工作表多一句「沒有使用」，報告共用的說明列不加）。報告與工作表都不再讀檔。寬表不動。
- **介面**：只有 NGS 頁，`AnalysisPage.extra_settings_rows()` 在「分析設定」卡片的「中文名對照表」之後多一列 `SampleInfoRow`（沒有使用：「範本」「選擇」；使用中：「更換」「移除」與「詳細」清單）。錯誤經 `settings_problem()` 進動作列與 `is_ready()`。路徑記在 `ui_state` 的 NGS 區段（`sample_info_path`），重開時檔案不見了就回到未使用並在列上說明；`run.json` 的 `parameters.sample_info`（絕對路徑或 `null`，舊檔沒有此欄視為未使用，`FORMAT_VERSION` 不變）。

## 一次執行的設定紀錄（`src/run_config.py`）

`run.json` 記「這次用什麼設定跑」，讓使用者重開程式後不必手抄門檻與路徑；與 `versions.txt`（給人看的環境與參數紀錄）同在輸出資料夾根目錄。

- **單一資料來源**：`prepare_ngs_run()` 通過所有檢查、清完舊輸出後，只組一次 `RunSettings`，再由 `ngs.versions_parameters()` 產生 `versions.txt` 的參數、由 `write_run_file()` 產生 `run.json`。兩份檔案的參數不各自再組。
- **寫入時機**：開始新一輪時覆蓋舊檔；分析失敗或取消時留著（記的是設定，不是結果）。檢查沒過就不動（上一次的檔仍在）。`run.json` 不在 `SUMMARY_FILES`，不會被開始時的清除刪掉。
- **內容**：格式版本、程式版本與 commit、寫入時間（含時區）、分析類型（`ngs`）、輸入（資料庫資料夾與選項、樣本與輸出資料夾，絕對路徑）、參數（Primer 組合、門檻、手動指定的工具路徑、對照表）、樣本清單（名稱與 R1／R2 檔名，只供核對是不是同一批，不含內容或雜湊）。自動偵測到的工具路徑不寫；沒有對照表寫 `null`；未儲存的自訂 Primer 組合名稱寫 `null`。
- **格式版本（`FORMAT_VERSION`）**：只增欄位時不改版本號（舊程式讀新檔會忽略不認得的欄位）；改了既有欄位的意義或刪欄位時加一。檔案版本比程式認得的新、不是合法 JSON、缺必要欄位、型別不對或分析類型不是 `ngs` 時，`read_run_file()` 整份拒絕並指出原因與欄位，不載入一半。
- **載入**：只在輸出資料夾列的回饋行出現「載入」連結（資料夾含 `run.json` 時；`Feedback.action_text`），不佔版面也不開始分析。套用邏輯在 `ui/ngs_page.py`：欄位、Primer 組合、門檻、工具路徑、對照表（`Shell.use_ref()`）逐項套用，對不上的（資料夾不在、找不到資料庫、Primer 組合不在清單或同名不同序列、樣本與當時不同、工具或對照表不存在）逐項寫進「詳細」清單與動作列，不換成預設值；Primer 對不上時用檔案裡的序列當成未儲存的自訂組合，不寫入 `ref/custom_primers.json`。
- **Sanger 還沒有**：`analysis` 欄位為日後的 Sanger 設定預留；現在 Sanger 不寫也不載入，NGS 頁會拒絕分析類型不是 `ngs` 的檔案。

## 建庫與合併（`src/blastdb.py`）

建庫與合併屬於「資料庫製作」，是獨立於 NGS／Sanger 的功能領域，所以有自己的模組；`scripts/make_blastndb_helper.py` 只剩命令列參數與結束碼。
寫法與 NGS 相同：`prepare_build()`／`prepare_merge()` 檢查通過才回傳可執行的物件（`BuildRun`／`MergeRun`），`.summary` 是開始前要給使用者看的「將要做什麼」，`.run()` 才動檔案。

- **檢查逐欄位回報**：丟出 `DatabasePreflightError`（`PreflightError` 的子類別），`problems` 列出每個欄位的所有問題，各欄位獨立檢查、不會只報第一個。
  輸出資料夾已有同名資料庫是 `code="exists"`，由介面問使用者，同意後以 `allow_overwrite=True` 重新檢查；程式不會自己覆蓋。
- **每條序列都要有 taxid**：先查序列對照表、再查 accession2taxid；對不到的全部列出並拒絕建庫（`run()` 丟出 `code="unmapped"`），不默默丟掉。
  只有命令列腳本傳 `allow_unmapped=True` 維持舊行為（警告並建庫）。
- **失敗與取消不留半成品**：建庫先在輸出資料夾內的暫存資料夾完成，成功才換進輸出資料夾；合併失敗或取消會刪掉這次複製進來的檔案。
  取消能中斷 accession2taxid 的讀取、檔案複製與外部命令（`run_command(cancel=...)` 會終止子進程）。
- **taxdb**：檢查階段就解開並確認可讀（序列對照表的 taxid 要靠它反查學名），暫存在系統暫存資料夾；`BuildRun.discard()` 清掉。
- 工具：建庫用 `makeblastdb`、合併用 `blastdb_aliastool`，路徑一律經 `utils/tools.py`。

### 資料庫頁（`ui/database_page.py`）

`DatabasePage` 是第三個頁面（`mode_key="database"`），直接繼承 `AnalysisPageBase` 而不是 `AnalysisPage`：
後者的骨架是「樣本資料夾 → 分析 → 結果表」，資料庫頁沒有樣本與結果表，只重用它的元件（`StepRow`、`ActionBar`、`ProgressPanel`、`RunSummary`、`SectionHeader`、`Segment`）與外殼介面。

- **流程**：欄位變動 → 背景執行緒呼叫 `prepare_build()`／`prepare_merge()`（舊的檢查先取消，過期結果丟掉並 `discard()`）→ 通過就顯示 `summary`（「將要做什麼」）→ 按開始才呼叫 `run()`（`TaskRunner`）。
  欄位問題由 `FieldProblem.field` 對到 `StepRow`；輸出資料夾已有同名資料庫（`code="exists"`）是唯一會跳確認框的情形，同意才以 `allow_overwrite=True` 重新檢查。
  介面不傳 `allow_unmapped`（只給命令列）；`run()` 丟出 `unmapped` 時回到設定頁，完整清單寫在 FASTA 欄位下方。
- **自己定序的序列**：「序列與物種對照」預設只放 FASTA 與 accession2taxid 兩列；序列對照表那一列與說明收在 `own_toggle` 入口後面（`own_box`）。展開狀態由 `_sync_own_sequences()` 統一決定：使用者點開，或被迫展開（對照表欄有值、欄位有錯誤、後端回報 `unmapped`），被迫展開時入口隱藏。入口文字 `OWN_OPEN_TEXT` 同時被後端的 `unmapped` 訊息與蝦虎句引用（`test_blastdb.py`、`test_ui_database.py` 釘住）。右側的「範例檔」開啟 `static/examples/database/`（`path_utils.get_database_examples_dir()`），範例檔的自洽性由 `test_blastdb.py` 檢查。
- **每格一行說明**：`HINTS` 是唯一來源，欄位沒有檢查結果時顯示在回饋行；有結果就由結果取代。
- **就緒時**把「將要做什麼」捲進視野一次（輸入框還在編輯時延到 `editingFinished`）；取消後底欄持續顯示「已取消」直到使用者改欄位。
- **導覽**：側邊欄的「主要入口」（`page_base.PRIMARY_MODES`：NGS、資料庫）在分頁項目之後，Sanger 仍是「切換到 …」的次要入口。
- **蝦虎**：還沒給使用者審過的句子放 `fish_lines.UNREVIEWED_LINES`，審過後移進 `LINES`（2026-12-13 全部審完，目前是空的）。

## 說明卡片（`ui/help_cards.py`）

區塊標題旁的「?」（`widgets.HelpButton`）點開 `HelpPopup`：標題、內文、0–3 個外部連結。頁面只用編號取用（`SectionHeader(help_id=…)`），文字全部在 `help_cards.CARDS`。

- **內文照程式實際行為寫**：改了流程、參數或欄位，要一起改對應的卡片；卡片裡的數字（97%、至少 8 次、前三筆、品質 30）是抄常數的，沒有自動連動。
- **內文用「」引用的介面名稱**必須是介面上真的有的字串，英文卡片要逐字含它的英文（`test_ui_help.py` 會擋）。
- **位置**（`widgets.place_card`）：卡片放在它所解釋的區塊下方，放不下放上方，都放不下才貼著「?」並讓內文捲動；距視窗邊緣至少 `SIZE["help_edge"]`。
  「?」沒有懸停提示（懸停提示只留「設計決定」列的那幾種）。
- **連結**只放官方文件或論文的 DOI，常數在 `help_cards.py` 開頭；新增連結要實際請求確認存在。

## 唯一決定點

改這些值只改一處，其他地方一律引用。

| 什麼 | 在哪裡 |
| --- | --- |
| 路徑 | `utils/path_utils.py` 的 `get_app_root()`／`get_workspace_root()` 與其衍生函式 |
| 平台、啟動檔名、用預設程式開檔 | `utils/path_utils.py` 的 `get_platform_key()`、`get_launcher_name()`、`open_with_default_app()`（平台只在 `get_platform_key()` 判斷一次） |
| 程式版本 | `app/pyproject.toml` 的 `version` |
| 外部工具版本、網址、sha256 | `app/dependencies/tools.toml`（cutadapt 由 `pyproject.toml` 管） |
| NGS 步驟、輸出資料夾、字母 | `ngs.py` 的 `OUTPUT_FOLDERS` 與 `NGS_STEPS` |
| 樣本資訊表認得的欄與規則、可否當自訂欄名 | `sample_info.py` 的 `COLUMNS`、`reserved_columns()`（長表既有欄取自 `summary.py`） |
| 彙整檔與報告的檔名、各表的欄位與定義（各步讀數的欄見 `STEP_COLUMNS`） | 檔名：`ngs.py` 的 `SUMMARY_FILES`；欄位與定義：`summary.py`；報告的版面與圖：`report.py` |
| Primer 組合（內建清單、自訂檔的讀寫、方向） | `primers.py`：`BUILTIN_SETS`；正反向一律存 5'→3'，反向互補只在 `ngs_adapters()`／`sanger_adapter_args()` 產生 |
| 分析設定的預設值 | NGS：`ngs.py` 的 `NGSConfig`；Sanger：`sanger.py` 的 `SangerConfig`（Primer 組合與品質修剪門檻）；設定對話框的「還原預設」也取這裡 |
| 開始前檢查選到的 BLAST 資料庫（NGS 與 Sanger 共用） | `ngs.py` 的 `blast_database_problem()`；下拉的選項是 `scan_databases()` |
| 顏色、字型、間距、尺寸 | `ui/tokens.py`（每個值的用途與對比度寫在該檔） |
| 蝦虎的台詞 | `ui/fish_lines.py` |
| 說明卡片的內文與連結 | `ui/help_cards.py` |
| BLAST 讀不讀得到某個資料庫路徑 | `utils/path_utils.py` 的 `blast_can_read()`（Windows 上路徑含非 ASCII 字元就不行，實測）；前端欄位即時檢查與後端 `prepare_*` 都呼叫同一個 `blast_path_problem()`，只有 BLAST 要開資料庫的資料夾要查（NGS 的資料庫資料夾、建庫與合併的輸出資料夾），FASTA 與合併的來源資料夾不用 |
| 輸出檔怎麼寫才不會留下半個檔 | `utils/path_utils.py` 的 `atomic_target()`：先寫同資料夾的暫存檔，成功才換成正式檔名。`summary.xlsx` 與 `summary_long.csv`（兩個一起成功才出現）、`report.html`、`run.json` 都經過它 |
| 表單到動作列的 Tab 順序 | 各頁的 `setup_tab_order()`，由 `widgets.chain_tab_order()` 串；外殼把頁面與動作列掛好後再呼叫一次 |

**外部工具的查找順序**：GUI 欄位 → 環境變數（`TRIM2SORT_CUTADAPT`、`TRIM2SORT_VSEARCH`、`TRIM2SORT_BLASTN`、`TRIM2SORT_MAKEBLASTDB`）
→ `app/dependencies/`（cutadapt 為 `app/.venv`）→ `PATH`。
`dependencies/` 內與清單雜湊不符的檔案會備份成 `.bak` 再換回清單版本；要用自備的執行檔，請用環境變數或 GUI 指定。

**下載包依平台選**：`tools.toml` 的 `[packages.<名稱>.platforms.<平台>]` 各放一組網址與雜湊，平台代號是 `win-x64`、`linux-x64`、`linux-arm64`、`macos-arm64`、`macos-x64`；
檔案的 `tool = "<工具名>"` 標出該工具的執行檔（Unix 會補上執行權限）。官方沒有提供下載包的平台不列，程式會明說「要自行安裝，並用環境變數或 PATH 指定」。
解析時所有平台都會檢查，在任一平台上改壞別的平台的設定也會被擋下。

**升級工具**：改 `tools.toml` 每個平台的 `url`、`version` 與各個 `sha256`；cutadapt 改 `pyproject.toml` 後執行 `uv lock`。

**`ref/` 只能追蹤一份 `ref_*.xlsx`**：程式挑修改時間最新的一份，剛 clone 時修改時間沒有意義。

## 翻譯與文字

- 給使用者看的文字一律寫中文並經過 `tr()`；模組層級的常數用 `N_()` 標記，顯示時再 `tr()`。
- 不可用 f-string 組訊息：查表需要固定的原文，變動部分用 `{名稱}` 佔位。
- 英文翻譯在 `src/utils/translations/`，依介面區塊分檔；同一個中文鍵只放一處。
- 介面標點用全形；中文介面用「Primer」不用「引子」。
- 示意與測試資料用正式中文名與測站代碼樣本名（如長鰭鰤、`SXT-3aL-1`），不用俗名。
- `README.md` 與 `CHANGELOG.md` 只有中文，說明視窗直接顯示原文，不翻譯。
- 說明視窗（`ui/doc_viewer.py`）由 `ui/doc_markdown.py` 把 Markdown 轉成 HTML，只支援文件實際用到的語法
  （標題、清單、表格、`>` 引言、圍欄程式碼、行內程式碼、粗體、斜體、連結）；要用新語法先加進轉換器。
  目錄由 `##`／`###` 標題產生（更新日誌只列 `##`），所以改標題就是改目錄。`>` 引言一律畫成警告樣式。
  連結：外部網址用瀏覽器；`#錨點` 捲到同名標題；相對路徑指向說明文件就切換，其他檔案用預設程式開啟。

## 測試與稽核

所有測試不需要人操作，也不會開始真的分析（`test_pipeline.py` 例外，會實際執行 cutadapt）。

| 檔案 | 守什麼 |
| --- | --- |
| `test_ngs_flow.py`、`test_sanger_flow.py` | 配對、輸出檔名、逐樣本結果、結果表：會讓結果悄悄出錯的地方 |
| `test_pipeline.py` | 實際發生過的流程錯誤的回歸測試；MiFish-U 送給 cutadapt 的整條指令（重構前寫死比對） |
| `test_primers.py` | 自訂 Primer 檔：壞檔逐筆說明、不覆蓋、改寫前備份；名稱規則；方向轉換 |
| `test_tools.py` | 工具下載、雜湊、斷線續傳、查找順序、版本標示 |
| `test_blastdb.py` | 建庫與合併：序列對照表、對不到 taxid 全部列出、已存在由呼叫端決定、取消與失敗不留半成品、來源檢查 |
| `test_update_ref.py` | 對照表更新的每一條合併規則 |
| `test_release.py` | 版本號、更新日誌最上面一筆、`uv.lock` 一致；只追蹤一份對照表 |
| `test_launcher.py` | `.bat` 的格式與 `git pull` 位移、`.sh`／`.command` 的換行與執行位元、舊版資料夾轉換 |
| `test_i18n.py` | 靜態：中文字串都經過 `tr()`／`N_()` 且有翻譯、沒有死翻譯；執行期：英文模式逐一擺出畫面掃描 |
| `test_ui_docs.py` | 說明視窗：Markdown 轉換、目錄、連結、搜尋、鍵盤、窄視窗；README 沒有失效連結 |
| `test_ui_help.py` | 說明卡片：每則都有人用、連結格式、翻譯齊全、引用的介面名稱屬實、卡片不出視窗也不蓋住所解釋的區塊 |
| `test_ui_*.py` | 外殼、分析頁、資料庫頁、結果頁、共用元件；offscreen 平台 |

依字寬的版面斷言（英文 900×540 不截字、對話框高度）在子行程用真實視窗平台量，offscreen 沒有系統字型。

**截圖**：`scripts/ui_preview.py` 把主視窗擺到指定狀態並存成 PNG，不開始分析，也不動 `app/logs/ui_state.json`。
狀態寫在檔內的 `STATES`；新增畫面時加一列，`test_i18n.py` 的執行期稽核會自動掃到它。

## 啟動檔與舊版轉換

- `.bat` 必須是純 ASCII、CRLF 換行：cmd 以主控台字碼頁讀檔，UTF-8 中文會吃掉換行，把指令切碎。
- 從檔案開頭到 `git pull` 那一行的位元組長度不可變：舊 `.bat` 在 pull 之後會從同一個位移讀新檔。
- 不要用 `sed -i` 改檔，它會把 CRLF 改成 LF。用編輯器或以 bytes 讀寫。
- 測試 `.bat` 時用副本，並把會安裝東西的行（uv 安裝、winget）換成 `echo`。
- `execute.sh`（Linux 與 macOS 共用的步驟）與 `execute.command`（Finder 雙擊，只負責呼叫 `execute.sh`）必須是 LF 換行且在 git 裡是可執行（`git update-index --chmod=+x`），`.gitattributes` 固定 `eol=lf`。
  步驟與 `.bat` 對等（更新失敗明講、沒有 git 時說明、自動安裝 uv、`uv sync`、工具檢查、啟動）；`test_launcher.py` 的對照表會擋掉漏步驟。舊結構轉換只有 Windows 需要。
- `scripts/migrate_layout.ps1` 把 5.0 以前的結構轉成新的；可重複執行、支援 `-WhatIf`、不覆蓋既有檔案。
  改規則前先看 `test_launcher.py` 的轉換測試。PowerShell 腳本要存成 UTF-8 with BOM。

## 發布新版本

使用者有兩種取得方式，拿到的是同一個 git 倉庫，之後都靠啟動檔的 `git pull` 更新：`git clone`，或下載含 `.git` 的 ZIP（給沒有用過 git 的 Windows 使用者；啟動檔會自動安裝 Git）。
所以**發布就是把 `main` push 上去**：已安裝的人下次啟動就會更新，ZIP 只是給新使用者的起點，不必每一版都重做（舊的 ZIP 解壓後第一次啟動也會更新到最新版）。

1. 改 `app/pyproject.toml` 的 `version`，執行 `uv lock`。
2. 在 `app/docs/CHANGELOG.md` 最上面加一段 `## vX.Y.Z - YYYY-MM-DD`（日期是發布那一天）。
3. 跑完整檢查 → commit → 合併到 `main` → `git tag vX.Y.Z` → `git push origin main --tags`。
4. 做 ZIP：`powershell -NoProfile -ExecutionPolicy Bypass -File app\scripts\make_release_zip.ps1`（在 Trim2Sort 資料夾底下執行，預設放到桌面）。
   它從 GitHub 淺層 clone `main` 再壓縮（不是壓縮開發用的資料夾），並解壓縮檢查：是乾淨的 git 倉庫、版本與追蹤的檔案數相符、更新來源是 GitHub；`main` 還沒 push 時會拒絕。
   不可用 `Compress-Archive` 或檔案總管壓縮開發資料夾：前者略過隱藏的 `.git`，後者會把下載的工具、虛擬環境與紀錄檔一起包進去。
5. 把 ZIP 與 `app/videos/out/` 的三支 MP4（不進 git）上傳到雲端資料夾。ZIP 只給 Windows：它不保存執行權限，macOS 與 Linux 用 `git clone`。

版本號：結果可能改變、或使用者要重新安裝東西時進第一碼；新增功能進第二碼；只修問題進第三碼。

## 常用指令

在 `app/` 執行：

```bash
uv run python -m src.main                       # 開啟程式
uv run python -m src.utils.tools                # 下載缺少的工具並列出狀態
uv run python -m src.utils.tools --check        # 只檢查，不下載
uv run python scripts/ui_preview.py --help      # 列出可截圖的畫面狀態
uv run python scripts/ui_preview.py --state results-ngs-partial --lang en --size 1040x660 --out shots
uv run --group ref python scripts/update_ref.py # 更新中文名對照表（pyarrow 在 ref 群組）
uv run python scripts/make_blastndb_helper.py   # 建立 BLAST 資料庫
```
