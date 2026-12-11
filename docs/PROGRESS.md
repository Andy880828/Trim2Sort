# Trim2Sort 改善追蹤

索引不是日誌：每列只留狀態、範圍、驗收指令與結果數字；過程與理由在 commit message。

## §0 接手速覽（交接於 2026-12-12）

**中斷點（2026-12-12 凌晨，用量上限，三個子 agent 被主線中途停止）**

分支 `feat/ref-layers`，最後一筆 commit 是「新增使用者補充表, 版本 4.5.0」。**工作樹裡有三包做到一半、未驗收、未提交的改動，接手時逐包判斷要續做還是 `git checkout` 還原：**

1. 對照表規則（`scripts/update_ref.py`、`tests/test_update_ref.py`、`translations/core.py`、可能含 `docs/ref_20261212.xlsx`）：
   使用者決定「中文名一律以 TaiCOL 為準；有效名以國際名錄為準（WoRMS，查不到用 GBIF）」，另加 NCBI 異名補列、`about` 寫各欄來源。
   停止時子 agent 正在等自己的背景工作（應是對 WoRMS／GBIF 的查詢），**結果沒有回報、沒有驗收**。快取在 `logs/ref_update/`。
   驗收方法照第五輪：舊學名 0 遺失、`Habitat`／`Distribution` 0 改動、重跑輸出相同、以資料庫學名算涵蓋率、抽查。
2. 流程與介面分離（`src/ngs.py`、`src/sanger.py`、`src/utils/background.py`、`excel_utils.py` 與三個測試檔）：剛開工就被停，可能只改了一部分。
   目標 API（`prepare_ngs_run`、`prepare_sanger_run`、`PreflightError`、`NGS_STEPS`、Sanger 可取消、`SampleOutcome` 的 otus／species／reads）寫在當時的派工內容裡，
   重點是 `NGSContentFrame.analyse()` 與 `SangerContentFrame.analysis()` 裡的檢查要搬成不依賴 GUI 的函式，分析結果不可改變（基準：3CH 樣本的 xlsx）。
3. 新介面地基（`src/ui/`、`src/main.py`、`ui_state.py`、`translations/app.py` 等、`pyproject.toml` 可能已加 `pyside6-essentials`）：剛開工就被停。

**新介面的設計規格已定案**：`docs/ui_design_spec.md`（設計總監以 Emil 與 Impeccable 兩個技能產出；單一主視窗、左側深色品牌欄、三步驟表單、A–I 步驟色塊、結果分頁）。
使用者要求：兼顧舊習慣、高 scent、流程順、用字精簡專業不要 AI 腔；過程中的決定照建議走，使用者驗收。介面完成並抽出理由後這份規格要 `git rm`。
施工順序：先完成 2 與 3（可平行，檔案不重疊）→ 分析頁（StepRow、ActionBar、PipelineStrip、NGS 頁、設定）與結果頁＋Sanger 頁（可平行）→
以 `scripts/ui_preview.py` 截圖交給設計審查 → 改寫 `tests/test_ui.py` 與 `test_i18n` 的執行期稽核、移除 customtkinter 與 `ui_helpers.py`／`ui_config.py`。

**現在的狀態**

- 版本 4.4.0（中文名對照表更新）。`main` 在本機領先 `origin/main`，標籤 `v4.3.0`、`v4.4.0` 都只在本機；**尚未 push**。
  push 之後實驗室電腦下次執行 `.bat` 就會更新、刪掉舊的執行檔並重新下載工具（BLAST+ 約 140 MB）。
- 驗證基準：`uv run pytest` 202 passed；`uv run ruff check .`、`uv run ruff format --check .`、`uv run ty check` 皆通過。
- 五輪工作（工具管理與 VSEARCH、分析正確性、效能與版本號、介面與語言、中文名對照表）都已完成，明細在下方「進度」。

**接下來要做的事（依序）**

1. **對照表的待確認清單**（等使用者）：`logs/ref_update/review.csv` 有 145 筆中文名與 TaiCOL 不一致、433 筆有效名判定不同，
   目前都保留舊值。使用者決定後直接改對照表那一格，或告訴我規則（例如「中文名一律採用 TaiCOL」）再批次處理。
2. **對照表的設計思路**（使用者說還沒想好）：可討論的方向寫在「中文名對照表」一節的結尾。
3. **前端框架改用 PySide6**（使用者已決定）：調查結論、授權注意事項與派工單見「前端框架轉移」，從 F1（實機試驗）開始。
4. **Sanger 以實驗室 ab1 驗證**：開發機沒有 ab1 與 `db-12S`／`db-CO1`。拿到資料後跑一次，重點看「沒有結果」的比例與修剪後長度。

**動手前一定要知道的事**

- **不要用 `sed -i`**：在這台機器的 Git Bash 會把 CRLF 改成 LF。曾因此弄壞 `.bat`，使 `where uv` 的檢查失效而重裝了使用者的 uv。修改檔案用 Edit 工具，或用 Python 讀 bytes、保留原本的換行。
- **`.bat` 必須純 ASCII 加 CRLF**（原因寫在該檔開頭；`tests/test_launcher.py` 會擋）。測試 `.bat` 時用副本，並把會安裝東西的那幾行（uv 安裝、winget）換成 echo。
- **新增給使用者看的文字**：寫中文並包 `tr()`（常數用 `N_()`），英文加到 `src/utils/translations/`；不可用 f-string 組訊息。`tests/test_i18n.py` 有靜態與執行期兩道稽核。
- **版本號**的唯一來源是 `pyproject.toml`；改了要 `uv lock` 並在 `docs/CHANGELOG.md` 最上面加一段（`tests/test_release.py` 會擋）。
- **真實測試資料**在 `D:\eDNA_Data\`：樣本 `input\`（3CH，小）、`晏綺\`（兩個大樣本）；資料庫 `mix\`（選單名稱 `(Combined) Mix_Osteichthyes_12S`）。
  輸出一律寫到暫存資料夾，不要寫進 `D:\eDNA_Data\` 既有的 output。
- **驗證介面的方法**：寫驅動腳本建立 `App()`、`NGS(app)`，把 `tkinter.messagebox` 的函式與 `os.startfile` 換成記錄用的函式，
  呼叫 `content_frame.analyse()` 後迴圈 `app.update()` 直到 `content_frame.task.running` 為 False。
  腳本裡先把 `src.utils.ui_state.STATE_FILE` 指到暫存檔，才不會改到使用者的 `logs/ui_state.json`。
- **子 agent** 可以實作邊界清楚的工作包，但回報不是事實：主線要重跑四項檢查、看截圖、跑端到端。同一時間只讓一個 agent 寫同一批檔案。
- `dependencies/` 只有 `tools.toml` 進 git；工具都是啟動時自動下載的。切到還追蹤著舊執行檔的 commit 再切回來，git 會把它們刪掉，要重新下載。
- **`docs/` 只能追蹤一份 `ref_*.xlsx`**：程式挑「修改時間最新」的那份，剛 clone 時修改時間沒有意義（`tests/test_release.py` 會擋）。
  更新對照表：`uv run python scripts/update_ref.py`，確認後 `git rm` 舊的那份。**不要爬 fishdb.sinica.edu.tw**（會擋爬蟲，使用者明講）。

## 進度

| 狀態 | 項目 | 範圍 | 驗收 |
| --- | --- | --- | --- |
| ✅ 完成並驗證 | NGS 合併崩潰 | 零長度 read 讓 usearch `assert m_Qual != 0`；修正在 `d668480`，本機因 pull 被擋而沒生效 | 實際樣本 2 個跑完 9 步驟；`pytest -k zero_length` |
| ✅ 完成並驗證 | 更新被擋不再無聲 | `.bat` 明講更新失敗；啟動時落後遠端會跳中文對話框並列出擋住更新的檔案 | `pytest -k blocked_update`；`.bat` 測試副本實跑 |
| ✅ 完成並驗證 | 建庫腳本 | 參數改命令列／互動輸入；建庫前檢查 FASTA 標頭；錯誤原因進 log | mitofishdb.fa 0.7 秒內被擋下；add_on_species_1127.fasta 完整建庫成功；`pytest -k makeblastdb` |
| ✅ 完成並驗證 | 1 工具清單與自動下載 | `dependencies/tools.toml` + `src/utils/tools.py`；查找順序 GUI → 環境變數 → dependencies/ → PATH；斷線續傳 | `pytest tests/test_tools.py` |
| ✅ 完成並驗證 | 2 執行檔移出 git | usearch、Trimmomatic 刪除；blast+ 取消追蹤並加入 .gitignore | 全新 clone → `uv sync` → `python -m src.utils.tools`：9 分鐘內下載並驗證完成（BLAST+ 136 MB），4 個工具通過檢查，pytest 44 passed，3CH 樣本跑完整流程；舊版資料夾切到新版後 `dependencies/` 只剩 tools.toml |
| ✅ 完成並驗證 | 3 啟動前檢查與版本記錄 | 啟動與分析前檢查工具；輸出資料夾寫 `versions.txt`；工具有問題時不清空上一次輸出 | 經 GUI 類別實跑：壞路徑跳中文錯誤且舊輸出保留、正常路徑產出 versions.txt |
| 🔄 進行中 | 4 Sanger 改用 cutadapt | Trimmomatic 與 Java 相依已移除；修剪為 `-g` primer、`-a` 反向互補、`--times 2`、`-q 30,30` | 以真實魚類 12S 序列模擬 read 實跑：修剪後長度等於目標片段（169／171／170 bp）、物種 100%。**未以實驗室 ab1 驗證**（見「已知未覆蓋」） |
| ✅ 完成並驗證 | 6 採用 VSEARCH | NGS 步驟 2–7 改用 vsearch 2.32.0，usearch 移除；合併與去噪門檻沿用 usearch 預設 | 採用前以 3 個真實樣本比對（下表）；採用後同 3 個樣本經 GUI 路徑重跑，ZOTU 69／311／193、物種 39／45／46，與比對時相同 |
| ✅ 完成並驗證 | 7 ruff | `src/__init__.py` 格式；排除 `dependencies/` | 改動前 23 errors / 2 files would reformat → 0 / 0 |

項目 5（.bat 補 Java 檢查）因 Trimmomatic 移除而不需要。

### 第二輪（2026-12-12，盤點後的 8 項與 MitoFish）

| 狀態 | 項目 | 範圍 | 驗收 |
| --- | --- | --- | --- |
| ✅ 完成並驗證 | 失敗不再顯示成功 | NGS 逐樣本回報「完成／沒有結果／失敗」；缺 ref 照常輸出並明講沒有中文名版本 | `pytest -k "bad_sample or missing_ref"`；3 個真實樣本經 GUI 路徑實跑 |
| ✅ 完成並驗證 | 樣本以檔名配對 | R1／R2 依檔名配對，各步驟檔案由樣本推導；配不上就拒絕分析 | `pytest -k pairing`；多一個落單檔案經 GUI 路徑實跑跳出說明 |
| ✅ 完成並驗證 | 樣本名不互相覆蓋 | 樣本名取 R1／R2 標記之前；xlsx 檔名不再帶 `_R1` | `pytest -k "dots or duplicate_sample"` |
| ✅ 完成並驗證 | 清不掉舊輸出會停下來 | 列出刪不掉的檔案 | `pytest -k cannot_remove`；鎖住舊 xlsx 經 GUI 路徑實跑 |
| ✅ 完成並驗證 | 分析在背景執行 | `src/utils/background.py`；NGS 可取消（目前步驟結束後停止），Sanger 只顯示進度 | `pytest -k background`；NGS 取消經 GUI 路徑實跑 |
| ✅ 完成並驗證 | 結果表列出無比對的 ZOTU | `*NO HIT*` 列；`N/A` 原樣保留；同一 ZOTU 內列順序固定 | 3 個真實樣本與改寫前輸出比對：扣掉 NO HIT 列後內容相同，Ratio 加總由 0.99／0.78／0.17 變為 1 |
| ✅ 完成並驗證 | Sanger 輸出與提示 | 檔名不覆蓋、成功有總結、分析前檢查資料庫與樣本編號 | `pytest tests/test_sanger_flow.py`；公開 ab1 範例經 GUI 路徑實跑兩次 |
| ✅ 完成並驗證 | 雜項 | versions.txt 記參數、LOG 輪替、刪除 `zh_adder.py` 與空操作步驟、簡併鹼基反向互補、設定值驗證、`.gz` 輸入 | `pytest -k "degenerate or config_values or rotated or gzipped"` |
| ✅ 完成並驗證 | MitoFish 建庫 | 多重 accession 標頭改以第一個查得到 taxid 的為 ID；跨物種清單輸出 `_multi_taxid.tsv` | `pytest -k makeblastdb` 3 passed；mitofishdb.fa 完整建庫成功（22 分鐘）：556,636 條序列全部入庫，改寫 85,503 條標頭（4 條改用非第一個、50 條查不到 taxid），清單 8,287 筆；抽查 KF929850→*Epinephelus guttatus*、KM360366→*Petrochromis famula* |

### 第三輪（2026-12-12，體驗、型別檢查、效能、版本）

| 狀態 | 項目 | 範圍 | 驗收 |
| --- | --- | --- | --- |
| ✅ 完成並驗證 | ty 型別檢查 | 加入 dev 相依；`self.config`／`self.frame` 蓋掉 tkinter 方法等問題 | 診斷 47 → 0；注入型別錯誤確認會擋 |
| ✅ 完成並驗證 | 分析流程效能 | cutadapt、blastn 使用全部核心；log 記錄各步驟耗時 | 兩個大樣本 71 → 15 秒，中間檔逐位元組相同、xlsx 逐格相同 |
| ✅ 完成並驗證 | 建庫腳本效能 | 串流讀 accession2taxid，只保留 FASTA 用得到的對照表 | mitofishdb 22 分鐘 → 191 秒；小型資料庫與舊腳本建的逐筆相同 |
| ✅ 完成並驗證 | 版本號 | `pyproject.toml` 為唯一來源（4.0.0）；視窗標題、對話框、versions.txt、log 都帶版本標示 | `pytest tests/test_release.py`；改版本號不改日誌會紅 |
| ✅ 完成並驗證 | 沒有 Git 時停下來 | `.bat` 呼叫 `scripts/require_git.ps1`：winget 自動安裝或開啟下載頁 | `.bat` 測試副本在沒有 git 的 PATH 下實跑（`-WhatIf`，沒有真的安裝） |
| ✅ 完成並驗證 | 批次檔防呆 | 純 ASCII、CRLF、`.gitattributes` | `pytest tests/test_launcher.py`；LF 與中文各以探針確認會紅 |
| ✅ 完成並驗證 | 使用者體驗 | 中文介面、記住上次選擇、進度條、選資料夾即時回饋、結束後開啟結果、診斷資訊、標題列連結 | `pytest tests/test_ui.py`；兩個大樣本經 GUI 路徑實跑，結果與改動前逐格相同；截圖人工檢視 |
| ✅ 完成並驗證 | 更新日誌 | `docs/CHANGELOG.md`（由舊 txt 轉成） | 版本號、日誌、uv.lock 一致性由測試檢查 |

### 第四輪（2026-12-12，語言切換與介面調整）

| 狀態 | 項目 | 範圍 | 驗收 |
| --- | --- | --- | --- |
| ✅ 完成並驗證 | 中英切換 | `tr()`／`N_()` 與 `translations/`（325 筆）；主畫面切換鈕；主控台、log、versions.txt、Git 引導都跟著語言 | 靜態稽核（AST）與執行期稽核（英文模式建立所有視窗）各以探針確認會紅；英文模式跑完整 NGS，主控台 30 行無中文 |
| ✅ 完成並驗證 | 主畫面與視窗層級 | 移除診斷按鈕、縮小留白；分析視窗顯示在最上層 | 實際開視窗檢查視窗堆疊順序；截圖人工檢視 |
| ✅ 完成並驗證 | 高解析度標誌 | `scripts/draw_logo.py` 產生 1600x900 PNG 與多尺寸 ICO；用作視窗圖示 | 新舊並排截圖人工檢視 |
| ✅ 完成並驗證 | 使用說明與更新日誌 | README 改寫為使用者導向；更新日誌依版本整理（v3.0.0 至 v4.3.0） | `pytest tests/test_release.py` |
| ⬜ 未開始 | 前端框架轉移 | 見下方派工單；先討論、未動工 | 等使用者決定方向 |

### 第五輪（2026-12-12，中文名對照表，v4.4.0）

| 狀態 | 項目 | 範圍 | 驗收 |
| --- | --- | --- | --- |
| ✅ 完成並驗證 | 更新腳本 | `scripts/update_ref.py`：TaiCOL 名錄＋API（科中文名）＋NCBI taxdump（屬→科）；舊值優先、不一致列入待確認；快取 30 天 | `pytest tests/test_update_ref.py` 36 passed；規則逐條探針；以新表為基礎重跑，改動 0 筆、輸出逐格相同 |
| ✅ 完成並驗證 | 新版對照表 | `docs/ref_20261212.xlsx`（`ref` 5,641 列、`genus` 5,426 列、`about`）；舊檔已移除 | 舊表學名 0 筆遺失；`Habitat` 0 筆改動；無私用區字元；無重複學名 |
| ✅ 完成並驗證 | 屬名後備與過期提醒 | `excel_utils.Reference`：物種查不到時以屬補科；超過 365 天或沒有日期時在總結提醒（不算警告） | `pytest tests/test_ngs_flow.py`；探針 3 項；3CH 樣本以新舊表各跑一次完整流程：不含中文名的結果檔相同；73 個物種中有中文名 53→54、只有科 0→11、全空白 20→8（剩下的是人、牛、鴨等非魚類）；舊表原有的中文名 0 筆被改 |
| ✅ 完成並驗證 | 使用說明 | README「中文名對照表」：三種結果、會過期、更新指令與範例、來源 | `pytest tests/test_release.py`（只追蹤一份、須為新格式；探針 2 項） |

## 中文名對照表（2026-12-12 更新完成）

**結果**（以實際使用的資料庫 `Mix_Osteichthyes_12S` 的 14,334 個學名計算，走程式實際的對照路徑）

| | 舊表 | 新表 |
| --- | --- | --- |
| 有物種中文名 | 2,575（18.0%） | 2,627（18.3%） |
| 只有科中文名 | 8（0.1%） | 6,882（48.0%） |
| 只有科的學名 | 0 | 4,734（33.0%） |
| 全部空白 | 11,751（82.0%） | 91（0.6%） |

- 物種中文名只多 52 個：涵蓋率低的主因是資料庫是全球的魚、臺灣的來源只收臺灣的魚（上限約 3,400 種，舊表已涵蓋約 96%）。
  非臺灣物種沒有找到授權明確、品質夠好的繁體中文名來源（Wikidata 抽樣只有約 15–19% 有明確的繁體標籤）。真正的改善來自屬→科。
- 舊列的改動：科 41、科中文名 175（多為「鳚」→「䲁」這類同字不同碼位）、有效名 18、亂碼中文名 4、正規化後重複而合併 2 列；新增 1,922 列（有效名 129、同模異名 1,793）。
- 屬表的科中文名只有 67%：只查了 TaiCOL 名錄裡有魚類的 303 個科，NCBI 獨有的科（臺灣沒有的魚）留空。

**判斷的理由**（規則本身寫在 `scripts/update_ref.py` 的常數與 docstring）

- 來源選 TaiCOL 名錄檔而不是臺灣魚類資料庫：可整包下載、CC BY 4.0；後者只能逐頁抓、會擋爬蟲、文字授權不明。
- TaiCOL 的 `invalid` 名稱不採用：裡面混有「誤用名」。第一版照單全收，把 *Thalassoma purpureum*（隆頭魚）對到 *Chlorurus sordidus*（鸚哥魚），
  主線抽查時發現後改為只採用同模異名；因此少了 2,075 個新增列與 10 個物種中文名，換來不會套錯名字。
- 名錄檔是 v1.13（2024-07-31 發布，IPT 上目前最新的一版），所以「今天產生」不等於「來源是今天的」；兩個日期都寫在 `about` 工作表。

**還沒決定的事**

- `review.csv` 的 145 筆中文名不一致：部分字相同 112（例：舊「透明磨塘鱧」、TaiCOL「透明磨鰕虎」）、僅差一字 16、異體字或簡繁 14、完全不同 3。
- 433 筆「舊表有 `Valid_name`、TaiCOL 卻把該學名當有效名」：保留舊值。這一欄程式比對時用不到，只是顯示。
- 設計思路可討論的方向：① 把 `Habitat`／`Distribution`／`Valid_name` 這些來源不明或無法更新的欄位拿掉或另外標示來源；
  ② 改成「程式內建的表（自動更新）＋使用者自己的補充表（永遠優先）」兩層，使用者的修改就不會和更新混在一起；
  ③ 對照不到時再用 NCBI 的異名表轉成現行學名再查一次。

## 中文名對照表探查（更新前的舊表，2026-12-12）

舊表 `ref_ver6_0918.xlsx`（已移除，在 git 歷史裡）：3,721 列；唯一的分頁名為 `ref_ver4_0711`，檔案最後修改於 2024-04-02。

- **涵蓋率低**：實際使用的資料庫 `Mix_Osteichthyes_12S` 有 14,334 個不同學名，對照表只對得上 2,583 個（18.0%；以序列數加權 27.4%）。
  對不上的 11,751 個當中，8,973 個是正常的二名法學名，其中 2,645 個的同屬在表中已有其他種。
- **用不到的條目**：對照表有 1,137 個學名（30.6%）不在這個資料庫裡。
- **過時的名稱**：548 個學名在 NCBI 找不到完全相同的名稱；抽 40 個查 WoRMS，16 個已改名（例如 *Apogon cyanosoma* → *Ostorhinchus cyanosoma*）。
- **Valid_name 欄**：86.9% 是空的；有值的 489 筆中 488 筆與 Scientific_name 不同，但程式比對時沒有用到這一欄。
- **格式**：學名沒有重複；尾端空白 1 筆、不斷行空白 1 筆；55 組「同一個中文名對到多個學名」（多為異名或拼字變體）。
- 沒有逐筆檢查中文名本身是否正確；WoRMS 只抽樣 40 筆。

## 前端框架轉移（討論中，未動工）

現況：customtkinter。分析流程已與介面分離（`NGSProcessor.run_analysis`、`run_sanger_analysis`、進度回報、取消、逐樣本結果、語言），換介面不需要動分析邏輯。

**調查結論**（2026-12-12 由子 agent 上網查證各框架的現況；版本與日期來自它查到的 PyPI／GitHub 資料，主線沒有逐項複查）。
評估標準是實驗室使用者的需要，不是開發者的習慣：非工程師、Windows 10/11 舊電腦、要能選本機資料夾並取得真實路徑、
長時間工作可取消、沿用「git pull + uv sync + .bat」而不在使用者電腦上建置任何東西。

| 排名 | 方案 | 為什麼 | 最大的風險 |
| --- | --- | --- | --- |
| 首選 | **PySide6（Qt Widgets）**，圖表用 pyqtgraph 或 matplotlib | 使用者電腦不需要任何額外元件（不需 WebView2、Node、編譯器），`uv sync` 即可；原生的資料夾對話框、可排序篩選的表格、背景工作與取消都有成熟做法；單一語言；LGPL | 外觀要自己調（QSS），不如網頁元件現成好看；執行緒與 signal 寫錯會卡住 |
| 備案 | **NiceGUI**（桌面視窗模式，缺 WebView2 時退回瀏覽器分頁） | 只寫 Python；內建表格（AG Grid）、圖表（ECharts）、即時 log，最容易做得好看；可用瀏覽器開發工具除錯 | Windows 上要 WebView2、.NET Framework、pythonnet、pywebview 都正常才能開成視窗；近年大版本更替快 |
| 第三 | pywebview + 預先建好並放進 repo 的 Vue 前端 | 呈現最自由 | 兩條建置鏈；pywebview 由單人維護；同樣需要 WebView2 |

排除：
- Tauri／PyTauri／Electron／Wails／Neutralino：需要建置鏈或發布二進位檔，與目前「無 CI、無簽章、無安裝程式」的發布方式不相容。
- Streamlit／Gradio／Panel／Shiny／Reflex／「本機 FastAPI + 瀏覽器分頁」：瀏覽器拿不到真實的本機資料夾路徑；關掉分頁不會結束後端。
- Flet：1.0 是重寫且桌面元件要在使用者電腦首次執行時另外下載，暫列觀察。Textual、Dear PyGui、Toga、wxPython 各有不合適之處。

結論會改變的前提：
- 最舊的實驗室電腦都有 WebView2、NiceGUI 的視窗模式能穩定啟動，而且「好看、表格圖表豐富」比「零額外相依」重要 → NiceGUI 升為首選。
- PySide6 在最舊的電腦上啟動太慢，或學校網路擋下 120 MB 以上的套件下載 → 改 NiceGUI。

沒查到的事：沒有任何候選在舊 Windows 10 電腦上的啟動時間與記憶體實測數字；Qt 各子模組的授權細節只看到論壇說法，沒有讀官方授權頁；
防毒與防火牆是否會對 NiceGUI 的本機連接埠跳提示，沒有證據。

**PySide6 的授權**（2026-12-12 查 PyPI 的套件資料與 Qt 官方文件）

- PySide6（含 Essentials、Addons）是開源的，授權為 `LGPL-3.0-only OR GPL-2.0-only OR GPL-3.0-only`，另有付費的商業版；免費使用即可。
  以 LGPL 使用時，自己的程式不必開源，條件是使用者要能自行替換 Qt／PySide6（用 `uv sync` 安裝套件的方式本來就符合）並保留授權聲明。
- 容易混淆的是 **PyQt6**：它只有 GPL-3.0 與付費授權，用了就得把自己的程式以 GPL 公開或付費。本專案用 PySide6，不用 PyQt6。
- Qt 的少數模組不是 LGPL：**Qt Charts 只有 GPLv3 與商業授權**。圖表改用 pyqtgraph（MIT）或 matplotlib，不要 import `PySide6.QtCharts`。

派工單（每張都要能獨立驗收）：

| 編號 | 狀態 | 範圍 | 驗收 |
| --- | --- | --- | --- |
| F0 | ✅ 完成並驗證 | 決策：**採用 PySide6**（使用者於 2026-12-12 決定） | 授權已查證，見下方「PySide6 的授權」 |
| F1 | ⬜ 未開始 | 實機試驗：用 PySide6 做一個「選資料夾 → 假工作跑 30 秒並可取消」的最小視窗，在最舊的實驗室電腦量冷啟動時間與記憶體；確認那邊的網路裝得起 PySide6（約 120 MB） | 數字與截圖；太慢或裝不起來就回頭重評 NiceGUI |
| F2 | ⬜ 未開始 | 外殼與資料夾選擇：主畫面、語言切換（沿用現有翻譯）、記住上次選擇、版本與回報問題 | 兩種語言切換；與現行介面功能對照表逐項打勾 |
| F3 | ⬜ 未開始 | 背景工作：開始、進度、取消、視窗關閉時回收子行程 | 小樣本跑完，結果與現行介面逐格相同；取消與中途關閉視窗實測 |
| F4 | ⬜ 未開始 | NGS 頁與 Sanger 頁：樣本配對預覽、設定、逐樣本結果 | 三個真實樣本與公開 ab1 範例 |
| F5 | ⬜ 未開始 | 結果檢視：可排序篩選的結果表、物種組成圖、`*NO HIT*` 比例、即時 log | 與 xlsx 內容一致 |
| F6 | ⬜ 未開始 | 移除 customtkinter；介面相關測試改寫；全新 clone 實測啟動流程 | 全部檢查通過 |

## 採用 VSEARCH 前的比對結果

usearch v12.0-beta1 vs vsearch v2.32.0，資料庫 Mix_Osteichthyes_12S，修剪與 BLAST 兩邊相同。比對腳本在 `13b2dd4`，採用後已刪除。

| 樣本 | 合併率 u / v | 長度過濾後 u / v | ZOTU u / v（相同序列） | 物種數 u / v | 讀數完全相同的物種 |
| --- | --- | --- | --- | --- | --- |
| 3CH | 98.41% / 98.41% | 13,487 / 13,487 | 69 / 69（69） | 39 / 39 | 39 / 39 |
| SXT-3aL-1 | 81.60% / 84.36% | 168,940 / 168,940 | 310 / 311（310） | 45 / 45 | 39 / 45 |
| ZB-3aU-1 | 97.06% / 97.10% | 142,246 / 142,246 | 176 / 193（173） | 46 / 46 | 40 / 46 |

- 讀數不同的物種差距多在 7 條 read 以內；例外是 SXT 的 *Siganus fuscescens* / *S. sutor* 之間移動 709 條 read（兩條 ZOTU 相似度超過 97%，同一條 read 兩邊都對得上）。
- ZB 樣本嵌合體很多，兩個工具判定不同（usearch 397 條、vsearch 370 條），vsearch 多出的 ZOTU 多為 *FILTERED* 或無 BLAST 比對，物種清單不變。

## 待決定

- 是否 push（`git push origin main --tags`）。
- 對照表的待確認清單與設計思路，見「中文名對照表」。

## 已知未覆蓋

- **Sanger 真實資料**：開發機上沒有 ab1 檔，也沒有 `db-12S`／`db-CO1`。合成資料只能證明指令可執行、尾端 primer 與低品質端會被切掉，**不能證明**對實驗室樣本的 BLAST 結果合理。
- **GUI 外觀**：對話框內容是以程式呼叫 GUI 類別並攔截 messagebox 驗證的，沒有人工看過視窗實際顯示。
- **實驗室網路**：下載只在開發機測過（NCBI 的 BLAST+ 143 MB，實測 75–300 KB/s，同時多條連線會被拒絕）。
- **Sanger 的資料庫位置**仍固定在專案資料夾下的 `db-12S`／`db-CO1`（分析前會檢查並說明），沒有做成可選。
- **取消**只在兩個外部指令之間生效，正在執行的那一步（例如 BLAST）要等它跑完。
- **英文翻譯**由程式產生後人工抽看, 沒有請英文母語者或領域專家校對；在程式內顯示的使用說明與更新日誌只有中文。
- **沒有 Git 的引導**只驗證到 `-WhatIf`：真的用 winget 安裝 Git、以及在沒有 winget 的電腦上開啟瀏覽器，沒有實際執行過。
- **Sanger 視窗**的進度條與成功後的流程只用公開範例與合成資料驗證。
- **對照表的內容**：只驗證了「舊資料沒有被弄丟或改錯」與規則有照著執行；新增的 1,922 列與科的更新沒有逐筆人工核對，正確性取決於 TaiCOL。
  屬→科只抽查 10 筆。Sanger 的中文名版本只有單元測試，沒有用真實樣本跑過。
- **更新腳本的連網路徑**：下載與查詢各實際跑過一次（304 個請求，沒有被擋）；「快取過期後重新下載」只有單元測試，沒有真的等 30 天。

## 重評觸發

- 實驗室電腦第一次更新後若工具下載失敗（啟動時跳「工具檢查失敗」）：改用環境變數指定執行檔，或評估把 BLAST+ 放到下載較快的位置。
- 拿到實驗室的 ab1 後：跑一次 Sanger 分析，若「沒有結果」的樣本比例明顯高於以往，重看 `-q 30,30` 的修剪強度。
- 對照表的 `about.generated_at` 超過一年（程式會在總結提醒）或 TaiCOL 發布新版名錄時：重跑 `scripts/update_ref.py`。
- 使用者反映結果裡「只有科、沒有中文名」的物種太多時：重新評估非臺灣物種的中文名來源。
- 單一 NGS 樣本的 `*NO HIT*` 讀數比例很高時（ZB 樣本 83%）：確認是非目標擴增還是資料庫缺漏。
