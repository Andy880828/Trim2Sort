# Trim2Sort 改善追蹤

索引不是日誌：每列只留狀態、範圍、驗收指令與結果數字；過程與理由在 commit message。

## §0 接手速覽

- **分支**：`feat/tool-management`（由 `main@d668480` 分出，未 push）；VSEARCH 評估在 `eval/vsearch`。
- **驗證基準**：`uv run pytest` 39 passed；`uv run ruff check .` 與 `uv run ruff format --check .` 皆通過。
- **等使用者決定的事**（見下方「待決定」）：Sanger 是否移除 Trimmomatic、是否把執行檔移出 git、是否採用 VSEARCH、MitoFish 標頭怎麼處理。
- **動手前只要讀**：本檔的進度表與「待決定」；工具相關改動先讀 `dependencies/tools.toml` 開頭的註解。

## 進度

| 狀態 | 項目 | 範圍 | 驗收 |
| --- | --- | --- | --- |
| ✅ 完成並驗證 | NGS 合併崩潰 | 零長度 read 讓 usearch `assert m_Qual != 0`；修正已在 `d668480`，本機因 pull 被擋而沒生效 | 實際樣本 2 個（晏綺）跑完 9 步驟並產出 xlsx；`pytest -k zero_length` |
| ✅ 完成並驗證 | 更新被擋不再無聲 | `.bat` 明講更新失敗；啟動時落後遠端會跳中文對話框並列出擋住更新的檔案 | `pytest -k blocked_update`；`.bat` 測試副本實跑 |
| ✅ 完成並驗證 | 建庫腳本 | 參數改命令列／互動輸入（不再改受追蹤檔案）；建庫前檢查 FASTA 標頭；錯誤原因進 log | mitofishdb.fa 0.7 秒內被擋下（15,733 筆 ID 過長、85,503 筆多重 accession）；add_on_species_1127.fasta 完整建庫成功且 taxid 有對上；`pytest -k makeblastdb` |
| ✅ 完成並驗證 | 1 工具清單與自動下載 | `dependencies/tools.toml` + `src/utils/tools.py`；查找順序 GUI → 環境變數 → dependencies/ → PATH；斷線續傳 | usearch 由 GitHub 實際下載、BLAST+ 由 NCBI 實際續傳並解壓，雜湊與內附檔相同；`pytest tests/test_tools.py` |
| ✅ 完成並驗證 | 3 啟動前檢查與版本記錄 | 啟動與分析前檢查工具；輸出資料夾寫 `versions.txt`；工具有問題時不清空上一次輸出 | 經 GUI 類別實跑：壞路徑跳中文錯誤且舊輸出保留、正常路徑產出 versions.txt |
| 🔄 進行中 | 4 Sanger 改用 cutadapt | `SANGER_TRIMMER = "cutadapt"`；Trimmomatic 保留供比對；`scripts/compare_sanger_trimmers.py` | 合成資料 `pytest -k sanger` 3 passed；比對腳本以 4 個公開 ab1 範例實跑。**未以實驗室 ab1 驗證** |
| ⛔ 暫緩 | 2 執行檔移出 git | `git rm --cached` usearch／blast+ 並加入 .gitignore | 重評觸發：使用者確認實驗室電腦連得到下方兩個網址 |
| ⛔ 暫緩 | 5 .bat 補 Java 檢查 | 只在決定保留 Trimmomatic 時才需要 | 重評觸發：項目 4 的比對結果決定保留 Trimmomatic |
| 🔄 進行中 | 6 VSEARCH 評估 | 實作與比對在分支 `eval/vsearch`（未合併）；結果數字見該分支的本檔 | 等使用者決定是否採用 |
| ✅ 完成並驗證 | 7 ruff | `src/__init__.py` 格式；排除 `dependencies/`（BLAST+ 內附的第三方 .py） | 改動前 23 errors / 2 files would reformat → 0 / 0 |

## 待決定

1. **Sanger 修剪**：用實驗室的 ab1 跑 `scripts/compare_sanger_trimmers.py`，確認結果後才刪 Trimmomatic（jar、`trim_with_trimmomatic`、`SANGER_TRIMMER`、tools.toml 的 java）。
   已知差異：cutadapt `-q 30,30` 比 `LEADING/TRAILING:30` 切得多（4 個公開範例平均多切 75 bp）。
   已知限制：`-b` 每條 read 只切一個 primer（read 同時含兩端 primer 時會殘留一個），
   且 primer 前面若還有序列，會從 primer 切到尾端（與 Trimmomatic 相同）。實際 ab1 若是這種結構，要改用 `-g`／`-a` 或 `--times 2`。
2. **執行檔移出 git**：移除後，實驗室電腦下次 `git pull` 會刪掉本機的 usearch.exe 與 blast+，必須能從以下網址下載回來：
   - `https://github.com/rcedgar/usearch12/releases/download/v12.0-beta1/usearch_win_12.0-beta.exe`（usearch 12 的發行處是 GitHub，不是 drive5.com）
   - `https://ftp.ncbi.nlm.nih.gov/blast/executables/blast+/2.17.0/ncbi-blast-2.17.0+-x64-win64.tar.gz`（143 MB；開發機實測 75–300 KB/s，且同時多條連線會被拒絕）
3. **MitoFish 建庫**：多重 accession 標頭要怎麼處理（只取第一個、或每個 accession 展開成一筆）是分析上的選擇，腳本目前只擋下並說明。

## 已知未覆蓋

- **Sanger 真實資料**：開發機上沒有 ab1 檔，也沒有 `db-12S`／`db-CO1`。合成資料與公開範例只能證明指令可執行、primer 與低品質端會被切掉，**不能證明**對實驗室樣本的 BLAST 結果與舊方法一致。
- **GUI 外觀**：對話框內容是以程式呼叫 GUI 類別並攔截 messagebox 驗證的，沒有人工看過視窗實際顯示。
- **實驗室網路**：下載只在開發機測過。
- **usearch 偶發崩潰**：系統高負載時 `usearch -fastq_filter` 曾以 `0xC0000409` 結束 1 次，同一指令重跑 3 次皆成功，原因未查明。
