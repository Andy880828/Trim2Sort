# Trim2Sort 改善追蹤

索引不是日誌：每列只留狀態、範圍、驗收指令與結果數字；過程與理由在 commit message。

## §0 接手速覽

- **分支**：`feat/tool-management`（由 `main@d668480` 分出，未 push、未合併回 main）。
- **驗證基準**：`uv run pytest` 114 passed；`uv run ruff check .`、`uv run ruff format --check .`、`uv run ty check` 皆通過。
- **現況**：外部工具只剩 cutadapt（uv）、vsearch、BLAST+（自動下載）；git 裡只追蹤 `dependencies/tools.toml`。
- **動手前只要讀**：本檔的進度表與「已知未覆蓋」；工具相關改動先讀 `dependencies/tools.toml` 開頭的註解。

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

目前沒有等待決定的事項。分支尚未合併回 `main`、未 push。

## 已知未覆蓋

- **Sanger 真實資料**：開發機上沒有 ab1 檔，也沒有 `db-12S`／`db-CO1`。合成資料只能證明指令可執行、尾端 primer 與低品質端會被切掉，**不能證明**對實驗室樣本的 BLAST 結果合理。
- **GUI 外觀**：對話框內容是以程式呼叫 GUI 類別並攔截 messagebox 驗證的，沒有人工看過視窗實際顯示。
- **實驗室網路**：下載只在開發機測過（NCBI 的 BLAST+ 143 MB，實測 75–300 KB/s，同時多條連線會被拒絕）。
- **Sanger 的資料庫位置**仍固定在專案資料夾下的 `db-12S`／`db-CO1`（分析前會檢查並說明），沒有做成可選。
- **取消**只在兩個外部指令之間生效，正在執行的那一步（例如 BLAST）要等它跑完。
- **沒有 Git 的引導**只驗證到 `-WhatIf`：真的用 winget 安裝 Git、以及在沒有 winget 的電腦上開啟瀏覽器，沒有實際執行過。
- **Sanger 視窗**的進度條與成功後的流程只用公開範例與合成資料驗證。

## 重評觸發

- 實驗室電腦第一次更新後若工具下載失敗（啟動時跳「工具檢查失敗」）：改用環境變數指定執行檔，或評估把 BLAST+ 放到下載較快的位置。
- 拿到實驗室的 ab1 後：跑一次 Sanger 分析，若「沒有結果」的樣本比例明顯高於以往，重看 `-q 30,30` 的修剪強度。
- 單一 NGS 樣本的 `*NO HIT*` 讀數比例很高時（ZB 樣本 83%）：確認是非目標擴增還是資料庫缺漏。
