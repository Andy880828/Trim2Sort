# Trim2Sort 介面改寫規格（PySide6 Qt Widgets）

截圖：本資料夾 `current_main.png`、`current_ngs.png`、`current_ngs_config.png`、`current_sanger.png`（現行介面，PrintWindow 擷取）。
本文以「邏輯像素 px」（Qt 縮放前）為單位；125% 縮放由 Qt 自動處理，不另寫數值。

## 1. 假設與設計立場

- 使用者：實驗室人員，不是工程師；一週幾次，每次照固定順序做：選類型 → 資料庫 → 資料夾 → 開始 → 等 → 開結果。旁邊開著 Excel 與檔案總管，等待時會切走。
- 電腦：舊、1366×768、125% 縮放 → 可用工作區約 1093×545（扣標題列與工作列）。白天室內，周圍都是淺色的 Office 視窗。
- 方向：**一個主視窗，左邊深色的品牌欄（標誌的黑＋黃），右邊淺色工作區；三步填完、黃色鍵開始、分析步驟以 A–I 色塊即時顯示，結果直接列在程式裡。**
- 取捨 1：捨棄「啟動小視窗＋彈出視窗」，改左欄 NGS／Sanger 兩個大項；「先選類型」的習慣保留成左欄第一個動作，並記住上次的類型。
- 取捨 2：對話框只留給「需要保護的決定」（分析中關視窗、設定）。結果、錯誤、提醒全部改成就地顯示，結束時改用工作列閃爍＋標題列提示，不再跳 messagebox。
- 取捨 3：只做淺色主題。深色欄是品牌，不是深色模式；做半套深色主題（Qt 原生對話框、檔案對話框仍是淺色）比不做差。
- 不做：資料視覺化長條圖（見 §9 理由）、動畫轉場、陰影、自訂捲軸。
- 標點：程式內中文字串沿用 repo 現有寫法（半形 `, ` 與 `: `），確保與既有翻譯表一致。

## 2. 現行介面盤點

### 2.1 控制項、驗證、訊息（照程式碼）

**主視窗 `src/main.py` App（300×212，不可調整大小）**
- 標誌圖（128×72）、標題「步驟 0: 選擇定序資料的種類」、按鈕「Sanger」「NGS」（開對應視窗；已開則切回並提到最上層）。
- 語言切換 `中文｜English`（分段按鈕）：分析中切換 → 警告「分析進行中」並退回原值；切換後重建主視窗、關掉並重開分析視窗（欄位從 ui_state 填回）。
- 版本標示（如 `v4.4.0 (a9c329c, 本機有修改)`）；視窗標題帶版本。
- 啟動 200ms 後檢查：程式不是最新版本（警告）、工具檢查失敗（錯誤，附自動下載失敗原因）、工具自動下載失敗（警告）。
- 開視窗前：工具清單錯誤（錯誤對話框後結束程式）。

**NGS 視窗 `src/ngs.py` NGS／NGSHeaderFrame／NGSContentFrame（500×700）**
- 標題列：標誌、「使用說明」「更新日誌」（開文字視窗顯示 README／CHANGELOG）、「回報問題」（複製診斷資訊到剪貼簿＋提示「已複製」），以 ✦ 分隔。
- 步驟 1–3：Cutadapt／Vsearch／Blastn 路徑欄＋「選擇」（選檔），啟動時自動偵測；找不到則空白。
- 步驟 4：資料庫資料夾欄＋「選擇」；選完若缺 `taxdb.btd/.bti` → 警告「找不到物種名稱資料」。掃描 `.nal`（顯示為 `(Combined) 名稱`）與 `.ndb`（排除 `.NN.ndb`）填入下拉選單「選擇資料庫 (.nal / .ndb)」，自動選第一個。
- 步驟 5：樣本資料夾＋「選擇」；選完在提示文字顯示「找到 {count} 個樣本」或第一個配對問題「…, 另有 N 個問題 (按「開始分析」可看完整清單)」或「無法讀取樣本資料夾」。
- 步驟 6：輸出資料夾＋「選擇」。
- 提示文字（預設「全部選好之後, 按「開始分析」」）、進度條、「設定」、「開始分析」（7 個欄位全填才可按；分析中變「取消」）。
- 按開始時依序檢查：分析中再按 → 取消（提示「取消中: 目前這個步驟結束後就會停止」，按鈕停用）；另一個分析在收尾 → 警告；資料夾不存在 → 錯誤；配對失敗 → 錯誤（完整清單）；工具檢查 → 錯誤；資料庫檔不存在 → 錯誤；清不掉輸出資料夾 → 錯誤（列出檔案）。通過後寫 `versions.txt`、在背景執行。
- 進度：「步驟 {n}/9 {步驟名}: {樣本}」＋比例。
- 結束：全部完成 → 資訊框；否則警告框（總結含逐樣本失敗／沒有結果與原因、※ 警告、・ 提醒如對照表過期、結果位置、看 log）；有任一完成 → 詢問「要開啟結果資料夾嗎?」。流程錯誤 → 錯誤框（看 log）。取消 → 警告「輸出資料夾內是未完成的中間檔, 請勿使用」。

**NGS 設定 ConfigWindow（480×480，非 modal）**
- Primer 組合（MiFish-U／Manual；MiFish-U 鎖住並填回預設引子）、正向／反向 Primer、品質門檻（20）、長度門檻（150）、中文名對照表（自動偵測最新 `ref_*.xlsx`，可「選擇」其他 xlsx）、確定（驗證：引子不可空白、只能是 IUPAC 代碼；門檻須為非負整數；錯誤用對話框）、取消。
- 設定**不保存**，每次開 NGS 視窗回到預設；開始分析時複製一份。

**Sanger 視窗 `src/sanger.py`（500×440）**
- 標題列同 NGS。步驟 1：資料庫選單（`Teleostei-12S`／`Teleostei-COI`，預設顯示「請選擇資料庫」）；步驟 2：ab1 資料夾＋「選擇」（回饋「找到 {count} 個 ab1 檔」或第一行錯誤）；步驟 3：輸出資料夾＋「選擇」；提示文字、進度條、「開始分析」（分析中停用，**不能取消**）。
- 檢查：另一個分析執行中、資料夾不存在、未選資料庫、沒有 ab1／樣本編號重複、資料庫不在專案資料夾、工具。輸出檔名 `月.日_N=數量`，重複加時間。
- 結束：總結（有比對 N、沒有結果 N＋前 10 個編號、警告、提醒、結果檔路徑）＋詢問開資料夾；錯誤框。

**被記住的狀態 `logs/ui_state.json`**：`language`；`ngs.database_path／database_selector／samples_path／outputs_path`；`sanger.database／samples_path／outputs_path`。選完就存、開始分析通過檢查後再存一次；資料夾已不存在的不填回。NGS 設定不記。

### 2.2 舊 → 新對照表

| 舊（位置／名稱） | 新（位置／名稱） | 備註 |
| --- | --- | --- |
| 啟動小視窗「Sanger」「NGS」 | 左欄兩個大項「NGS」「Sanger」 | 記住上次選的類型（新增 `ui_state.mode`） |
| 啟動小視窗「步驟 0」標題 | 移除 | 左欄本身就是選類型 |
| 語言切換 中文／English | 左欄底部，同樣的分段按鈕 | 分析中停用並附 tooltip，不再跳警告 |
| 版本標示 | 左欄最底（可選取文字）；視窗標題 | 不變 |
| 啟動時三種工具／版本對話框 | 工作區頂端橫幅（§4.1） | 「詳細」展開全文 |
| 使用說明／更新日誌 | 左欄底部同名文字按鈕 | 文件視窗改用 Markdown 呈現 |
| 回報問題 | 左欄底部「回報問題」 | 複製後在狀態列顯示「已複製診斷資訊」，不跳框 |
| NGS 步驟 1–3 工具路徑 | 「設定」對話框 → 「工具」區 | 狀態列顯示工具是否齊全 |
| NGS 步驟 4 資料庫資料夾＋下拉選單 | 步驟 ① 資料庫：資料夾列＋「資料庫」下拉 | 缺 taxdb 改為欄位下方警告 |
| NGS 步驟 5 樣本資料夾 | 步驟 ② 樣本資料夾 | 數量、問題、樣本清單就地顯示 |
| NGS 步驟 6 輸出資料夾 | 步驟 ③ 輸出資料夾 | 有舊結果時預先警告會被清除 |
| 提示文字 | 動作列左側的狀態文字 | 永遠回答「還缺什麼／正在做什麼」 |
| 進度條 | 動作列：A–I 步驟色塊＋細進度條＋經過時間 | |
| 「設定」 | 工作區標題列右側「設定」 | 旁邊顯示目前引子與門檻摘要 |
| 「開始分析」／「取消」 | 動作列右側，同名 | 取消後顯示「取消中」等待狀態 |
| 設定視窗：Primer 組合、正反向引子、品質／長度門檻 | 設定對話框「引子與門檻」區 | 錯誤改為欄位下方紅字；新增「還原預設」 |
| 設定視窗：中文名對照表 | 左欄「中文名對照表」區「更換」 | 同時套用到 NGS 與 Sanger（§7 註 1） |
| 結束時資訊框／警告框＋「要開啟結果資料夾嗎?」 | 「結果」分頁＋「開啟結果資料夾」 | 工作列閃爍、標題列提示 |
| 流程錯誤對話框 | 「結果」分頁的失敗狀態 | 附「開啟 log」「回報問題」 |
| 取消後警告框 | 動作列持續顯示的取消說明 | |
| Sanger 步驟 1–3 | Sanger 頁步驟 ①②③ | 與 NGS 同一套版面 |
| Sanger 開始分析（不可取消） | 可取消（步驟之間生效） | 需在 `run_sanger_analysis` 的 `progress()` 檢查 cancel |
| 只寫入 `logs/trim2sort.log` | 狀態列「Log」開啟即時 log 面板 | |

## 3. 資訊架構與流程

### 3.1 視窗結構

- 單一 `QMainWindow`。預設大小 1040×660；若螢幕可用區較小，取可用區的 96%（寬）×96%（高）。最小 900×540。可調整大小、記住大小與位置（`QSettings` 或寫入 ui_state 的 `window` 鍵；位置不在任何螢幕內時置中）。
- 區塊：左欄 `Rail`（固定寬 208）｜工作區（可伸縮）｜底部狀態列（跨全寬，高 28）。Log 面板在工作區與狀態列之間展開（只佔工作區寬度）。
- 工作區內以 `QStackedWidget` 放 NGS 頁與 Sanger 頁，各自保有欄位與結果；切換類型不會清掉另一頁的內容。
- 每頁頂端有分頁列：「分析」｜「結果」。「結果」在第一次分析結束前停用（tooltip：「分析結束後在這裡看每個樣本的結果」）。
- 分析中：左欄另一個類型仍可點（可查看），但該頁的「開始分析」停用並寫明原因；語言切換停用。

### 3.2 線框（1040×660，NGS「分析」分頁，可開始狀態）

```
┌────────────┬───────────────────────────────────────────────────────────────────────┐
│ [Trim2Sort]│ NGS 分析                                MiFish-U · Q20 · ≥150 bp [⚙ 設定]│ 標題列 h48
│  標誌 160×40│ ───────────────────────────────────────────────────────────────────── │
│            │  分析   結果                                                           │ 分頁 h32
│ ▌NGS▐      │                                                                       │
│  eDNA·配對端│ ①  資料庫                                                             │
│            │     [D:\eDNA_Data\db\12S                               ] [選擇]       │ 欄位 h32
│  Sanger    │     資料庫  [12S_fish_v3                          ▾]                  │
│  ab1 定序檔 │                                                                       │
│            │ ②  樣本資料夾                                                         │
│            │     [D:\eDNA_Data\run_1203                             ] [選擇]       │
│            │     ✓ 找到 12 個樣本   查看清單 ›                                      │ 回饋 h20
│            │                                                                       │
│ 中文名對照表 │ ③  輸出資料夾                                                         │
│ ref_20261212│     [D:\eDNA_Data\out_1203                             ] [選擇]       │
│ 2026-12-12 ●│     ⚠ 內有上一次的結果, 開始分析時會清除                               │
│ [補充表][更換]│                                                                       │
│ ──────────  │ ───────────────────────────────────────────────────────────────────── │
│ 使用說明     │ [A][B][C][D][E][F][G][H][I]  可以開始: 12 個樣本        [ 開始分析 ]   │ 動作列 h64
│ 更新日誌     │                                                                       │
│ 回報問題     │                                                                       │
│ [中文|English]│                                                                      │
│ v4.4.0 (…)  │                                                                       │
├────────────┴───────────────────────────────────────────────────────────────────────┤
│ 工具 ✓ cutadapt · vsearch · blastn                               Log ▴             │ 狀態列 h28
└────────────────────────────────────────────────────────────────────────────────────┘
```

尺寸與對齊：
- 工作區左右內距 24，上內距 16。步驟編號圓（直徑 22）在 28 寬的溝槽內，欄位左緣對齊標籤左緣（x = 24+28）。
- 欄位列：路徑欄伸縮、與「選擇」間距 8；「選擇」寬 88。欄位欄最大寬 720（寬螢幕時不無限拉長，置左）。
- 步驟之間 20；標籤到欄位 6；欄位到回饋 4。
- 動作列固定貼底（不隨表單捲動），上緣 1px 分隔線；表單區放在 `QScrollArea`，高度不夠時只有表單捲動。
- 左欄：標誌上內距 20、左右 24；類型項高 56、間距 4；「中文名對照表」區與連結區貼底，區塊間 16。

Sanger 頁同一版面：① 資料庫（下拉，`Teleostei-12S`／`Teleostei-COI`，無資料夾列）、② 樣本資料夾（ab1）、③ 輸出資料夾；標題列沒有「設定」，改顯示 `Primer: MiFish.fa · 品質修剪 30`（唯讀摘要）；步驟色塊為 1–4。

### 3.3 「結果」分頁線框（NGS，部分失敗）

```
│  分析   結果                                                                       │
│ 12 個樣本   完成 10 · 沒有結果 1 · 失敗 1                    [📁 開啟結果資料夾]     │ h40
│ ┌───────────────────────────────────────────────────────────────────────────────┐ │
│ │ ⚠ 沒有產生含中文名的版本: 找不到對照表                                         │ │ 警告區（有才出現）
│ │ ・中文名對照表產生於 2025-10-01, 已 437 天未更新; 更新方式見使用說明            │ │
│ └───────────────────────────────────────────────────────────────────────────────┘ │
│  狀態      樣本         OTU   物種   讀數      原因                                │ 表頭 h28
│  ● 失敗    site7         —     —       —      步驟「BLAST 比對」: …          [log] │
│  ● 沒有結果 site3         —     —       —      沒有任何 read 對合併成功              │
│  ● 完成    site1        69    39   48,210                                  [開啟] │ 列高 28
│  …                                                                                 │
│ 結果位於 D:\eDNA_Data\out_1203\I_sorted_blasts                        [複製路徑]   │ h28
```

- 預設排序：失敗 → 沒有結果 → 完成，同狀態內以樣本名自然排序；表頭可點排序。
- 「開啟」開 `[樣本]_zh_added.xlsx`，不存在則開 `[樣本].xlsx`；雙擊列同樣動作；失敗列的按鈕是「log」（開 log 面板並捲到該樣本第一筆錯誤，做不到就開 log 檔）。
- OTU／物種／讀數三欄見 §9（應做）：資料未接上前**整欄隱藏**，不可顯示 0；沒有結果與失敗的列顯示 `—`（代表「沒有算」，不是 0）。
- Sanger 結果：標題「24 個樣本   有比對結果 22 · 沒有結果 2」；按鈕「開啟結果檔」（`_zh.xlsx`，沒有則 `.xlsx`）、「開啟資料夾」；表格只列沒有結果的樣本（狀態、樣本、原因「修剪後沒有剩下序列, 或 BLAST 沒有比對」）；全部有結果時表格換成一行「每個樣本都有比對結果」。

### 3.4 流程

1. 開程式 → 進上次的類型（第一次為 NGS），欄位從 ui_state 填回並立即驗證（樣本數、輸出資料夾狀態）。
2. 填到可開始 → 動作列文字變「可以開始: 12 個樣本」，「開始分析」啟用。
3. 開始 → 先跑所有檢查（同現行順序）；任一失敗：錯誤顯示在對應欄位下方＋動作列文字，焦點移到該欄位的「選擇」，不跳框。
4. 執行中 → 表單停用；動作列顯示進度；視窗標題 `42% · NGS - Trim2Sort v4.4.0`。
5. 結束 → 自動切到「結果」分頁；`QApplication.alert(window)` 讓工作列閃爍；標題回復。取消則停在「分析」分頁。

### 3.5 鍵盤

- Tab 順序（NGS）：資料庫路徑欄 → 選擇 → 資料庫下拉 → 樣本路徑欄 → 選擇 → 輸出路徑欄 → 選擇 → 開始分析／取消 → 設定 → 分頁列。左欄與狀態列在最後（`setTabOrder` 明確設定，不靠建立順序）。
- 路徑欄可直接貼上路徑；按 Enter 或離開欄位時驗證（同按「選擇」後的流程）。
- `Ctrl+Enter`：開始分析（可開始時）。分析中**不**綁 Esc 取消（誤觸代價高）；取消只能按按鈕。
- `Ctrl+1` NGS、`Ctrl+2` Sanger；`Ctrl+,` 設定（NGS）；`Ctrl+L` 開關 Log；`Ctrl+O` 開啟結果資料夾（「結果」分頁）；`F1` 使用說明。
- 對話框：Enter = 主要按鈕，Esc = 取消。
- 分析中關視窗 → 確認框（唯一的確認框）：標題「分析進行中」，內文「關閉視窗會在目前這一步結束後停止分析, 輸出資料夾會留下未完成的檔案。」，按鈕「繼續分析」（預設）／「停止並關閉」。

## 4. 每個畫面的狀態

### 4.1 全域

| 狀態 | 顯示位置與寫法 |
| --- | --- |
| 程式不是最新 | 工作區頂端橫幅（警告色）：「程式不是最新版本」＋「詳細」展開 `format_outdated_warning` 全文；可關閉（本次執行不再出現） |
| 工具有問題 | 橫幅（錯誤色）：「工具檢查失敗: {工具名}」＋「詳細」；狀態列「工具 ✕ vsearch」紅字；不擋操作（離線仍可用），開始分析時同樣檢查 |
| 工具下載失敗但能執行 | 橫幅（警告色）：「工具自動下載失敗, 使用中的版本可能與清單不同」＋「詳細」 |
| 工具清單錯誤 | 開視窗前的錯誤框後結束（沿用現行） |
| 對照表正常 | 左欄：檔名、`產生於 2026-12-12`、綠點 |
| 對照表過期（>365 天） | 黃點＋「已 {days} 天未更新」，tooltip 寫更新方式（指向使用說明） |
| 對照表無日期 | 灰點＋「沒有產生日期」 |
| 找不到對照表 | 紅點＋「找不到對照表, 結果不會有中文名」 |
| 補充表 | 「補充表」按鈕：有檔案 → 用 `os.startfile` 開啟；沒有 → 建立含 ref 欄名的空表後開啟，狀態列提示「已建立補充表」 |
| 複製診斷資訊 | 狀態列右側提示「已複製診斷資訊」3 秒；失敗 → 錯誤框（沿用「無法取得診斷資訊」） |

橫幅：高度依內容（最少 36），內距 8/12，圓角 6，1px 語意邊框，語意淺底；圖示 16＋文字＋右側「詳細」「×」。多個橫幅垂直堆疊，間距 8。

### 4.2 NGS／Sanger「分析」分頁

| 狀態 | 欄位 | 動作列 |
| --- | --- | --- |
| 空白（第一次） | 路徑欄 placeholder「尚未選擇」；回饋行空 | 色塊全灰；「還缺: 資料庫, 樣本資料夾, 輸出資料夾」；開始分析停用 |
| 填到一半 | 已填的欄位顯示回饋 | 「還缺: {剩下的名稱}」 |
| 資料庫資料夾沒有資料庫 | 下拉停用、顯示「這個資料夾裡沒有 .nal / .ndb」（錯誤色） | 「還缺: 資料庫」 |
| 缺 taxdb | 資料夾列下方警告：「找不到 taxdb.btd / taxdb.bti, 結果的學名會是 N/A」 | 不擋開始 |
| 樣本 OK | ✓「找到 12 個樣本」＋「查看清單」 | |
| 樣本配對問題 | ✕ 第一個問題＋「, 另有 N 個問題」＋「查看全部」（就地展開清單，最多顯示 8 列、其餘捲動） | 「樣本檔案無法配對」；開始分析停用 |
| 樣本資料夾讀不到 | ✕「無法讀取樣本資料夾: {error}」 | 開始分析停用 |
| Sanger 樣本 | ✓「找到 24 個 ab1 檔」；✕「資料夾內沒有 .ab1 檔」或「{n} 個樣本編號重複」＋查看全部 | 同上 |
| 輸出資料夾為空 | 灰字「資料夾是空的」 | |
| 輸出內有上次結果（NGS：A_…I_ 任一存在） | ⚠「內有上一次的結果, 開始分析時會清除」 | 不擋開始 |
| 輸出與樣本是同一個資料夾 | ✕「輸出資料夾不能是樣本資料夾」 | 開始分析停用（防止清除時刪到原始資料） |
| 可開始 | | 「可以開始: 12 個樣本」；開始分析啟用（黃） |
| 開始時檢查失敗 | 該欄位下方紅字（資料夾不存在／資料庫檔不存在／清不掉輸出：列前 3 個檔名＋「另有 N 個」）；工具問題顯示在動作列並附「詳細」 | 「無法開始: {原因}」紅字 |
| 另一頁正在分析 | | 「Sanger 分析進行中, 結束後才能開始」；開始分析停用 |
| 上一個分析還在收尾 | | 「上一個分析正在停止, 請稍候」；停用，收尾後自動恢復 |
| 執行中 | 表單全部停用（含「設定」） | 見 4.3 |
| 已取消 | 表單恢復 | 警告色：「分析已取消。輸出資料夾內是未完成的中間檔, 請勿使用。」保留到下一次操作 |

### 4.3 動作列（執行中）

```
│ [A][B][■C][D][E][F][G][H][I]  步驟 3/9 品質控制: site2                  已執行 04:12  [ 取消 ] │
│ ███████████████████░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░ │ h4
```
- 動作列高 64 → 76（下方加 4px 進度條，內距 12）。
- 目前步驟 = `min(int(fraction × 總步數) + 1, 總步數)`；完成的步驟深色、目前黃色、未到灰框。每格 tooltip：「C 品質控制 → C_quality」（Sanger：「3 BLAST 比對」）。
- 步驟文字用回報的原文（`步驟 {number}/{total} {label}: {name}`）。
- 經過時間每秒更新 `mm:ss`（超過 1 小時 `h:mm:ss`）；不顯示預估剩餘時間（各步驟長度差很多，估不準就不估）。
- 等待取消：按鈕變「取消中…」停用；步驟文字換成警告色「取消中: 目前這個步驟結束後就會停止」；目前步驟色塊改為警告色外框。
- 分析失敗、全部失敗、部分失敗、完成 → 動作列回到可開始狀態，文字為「分析結束, 看「結果」分頁」或「分析失敗, 看「結果」分頁」。

### 4.4 「結果」分頁

| 狀態 | 顯示 |
| --- | --- |
| 尚未分析 | 分頁停用 |
| 全部完成 | 標題列數字；沒有警告區；表格全是完成 |
| 部分失敗／沒有結果 | 警告區列出 `warnings`（⚠）與 `notes`（・）；表格失敗與沒有結果排最前；失敗時底部加「失敗的詳細原因: 開啟 log」 |
| 全部失敗／全部沒有結果 | 同上，「開啟結果資料夾」停用（tooltip「沒有產生任何結果」） |
| 流程錯誤（不是單一樣本） | 整頁換成錯誤狀態：錯誤圖示、標題「分析失敗」、`describe_error` 文字（可選取）、按鈕「開啟 log」「回報問題」 |
| 只有提醒 | 提醒以灰字列在標題下方，不用警告色（沿用 `notes` 與 `warnings` 的區分） |

## 5. 設計 tokens

可直接轉成 `src/ui/tokens.py`（以下即檔案內容的骨架；名稱用途導向）。

```python
# 顏色（對比度為 WCAG 2.x，對應底色寫在註解）
INK          = "#15171C"  # 主要文字; 白底 17.9:1, BG 16.7:1
TEXT_MUTED   = "#5B6270"  # 次要文字; BG 5.7:1, 白 6.1:1
TEXT_DISABLED= "#9AA1AD"  # 停用文字 (WCAG 豁免); 白 2.6:1
BG           = "#F6F7F9"  # 工作區底
SURFACE      = "#FFFFFF"  # 欄位、表格、橫幅內容
SURFACE_HOVER= "#F0F2F5"  # 次要按鈕 hover、表格列 hover; INK 16.0:1
SURFACE_PRESS= "#E4E7EC"  # 次要按鈕 pressed、進度條軌道; INK 14.5:1
BORDER_INPUT = "#8C94A3"  # 欄位與次要按鈕框; 白 3.05:1 (非文字 3:1)
BORDER_SUBTLE= "#D5D9E0"  # 分隔線、表格格線 (裝飾, 不承載資訊)
FOCUS        = "#15171C"  # 焦點框 2px
BRAND_YELLOW = "#FFD60A"  # 主要按鈕、目前步驟、左欄選取; INK 於其上 12.7:1
YELLOW_HOVER = "#FFE45C"  # INK 14.1:1
YELLOW_PRESS = "#F2C200"  # INK 10.7:1
YELLOW_EDGE  = "#8C7200"  # 黃色按鈕外框; 對 BG 4.3:1, 讓黃鍵在淺底上有邊界
RAIL_BG      = "#15171C"
RAIL_TEXT    = "#E9EBEF"  # RAIL_BG 15.0:1
RAIL_MUTED   = "#9097A3"  # RAIL_BG 6.1:1; RAIL_HOVER 5.2:1
RAIL_HOVER   = "#23262D"
SUCCESS      = "#186B45"; SUCCESS_BG = "#E6F4EC"  # 5.7:1 (淺底), 白 6.5:1
WARNING      = "#8A5A00"; WARNING_BG = "#FFF4D6"; WARNING_EDGE = "#E8C56A"  # 5.4:1
ERROR        = "#B42318"; ERROR_BG   = "#FDECEA"; ERROR_EDGE   = "#F1A9A2"  # 5.8:1
PROGRESS_TRACK = SURFACE_PRESS; PROGRESS_FILL = INK
STEP_DONE_BG = INK;  STEP_DONE_TEXT = "#FFFFFF"   # 17.9:1
STEP_NOW_BG  = BRAND_YELLOW; STEP_NOW_TEXT = INK
STEP_TODO_BG = SURFACE; STEP_TODO_EDGE = BORDER_INPUT; STEP_TODO_TEXT = TEXT_MUTED

# 字型 (Qt 6 QFont.setFamilies: 英數用 Segoe UI, 缺字自動落到正黑體)
UI_FAMILIES   = ["Segoe UI", "Microsoft JhengHei UI"]
MONO_FAMILIES = ["Cascadia Mono", "Consolas"]   # 只用於引子序列、log、版本雜湊
#  角色            px  粗細       行高
TYPE = {
    "page_title":  (18, 600, 24),   # 「NGS 分析」
    "rail_item":   (15, 600, 20),   # 左欄 NGS / Sanger
    "rail_sub":    (12, 400, 16),
    "section":     (13, 600, 18),   # 步驟標籤、結果標題的數字
    "body":        (13, 400, 18),   # 欄位文字、回報文字、表格
    "small":       (12, 400, 16),   # 回饋行、狀態列、版本、tooltip
    "button":      (13, 600, 18),
    "step_letter": (11, 700, 14),
    "mono":        (12, 400, 17),
}
# 表格數字欄靠右; Segoe UI 數字本身等寬, 不需另設

# 間距 (4 的倍數)
SPACE = {"xs": 4, "sm": 8, "md": 12, "lg": 16, "xl": 20, "xxl": 24, "x3": 32}
RADIUS = {"control": 6, "panel": 8, "step": 4, "dot": 4, "badge": 10}
# 陰影: 不用 (QGraphicsDropShadowEffect 在舊電腦重繪成本高)。層次只靠底色差與 1px 邊框。

# 尺寸
SIZE = {
    "window_default": (1040, 660), "window_min": (900, 540),
    "rail_w": 208, "rail_item_h": 56, "logo": (160, 40),
    "statusbar_h": 28, "header_h": 48, "tab_h": 32,
    "field_h": 32, "button_h": 32, "primary_h": 36, "primary_min_w": 128,
    "browse_w": 88, "step_badge": 22, "step_cell": (26, 22), "step_gap": 2,
    "action_bar_h": 64, "action_bar_running_h": 76, "progress_h": 4,
    "table_row_h": 28, "log_h": 180, "banner_min_h": 36, "icon": 16, "field_max_w": 720,
}
```

### 5.1 元件狀態

| 元件 | normal | hover | pressed | focus | disabled |
| --- | --- | --- | --- | --- | --- |
| 主要按鈕（開始分析） | 底 BRAND_YELLOW、1px YELLOW_EDGE、字 INK 600 | 底 YELLOW_HOVER | 底 YELLOW_PRESS | 2px FOCUS 框（內距減 1 保持大小） | 底 SURFACE_PRESS、無框、字 TEXT_DISABLED |
| 次要按鈕（選擇、設定、取消、開啟） | 底 SURFACE、1px BORDER_INPUT、字 INK | 底 SURFACE_HOVER | 底 SURFACE_PRESS | 2px FOCUS | 底 BG、框 BORDER_SUBTLE、字 TEXT_DISABLED |
| 文字按鈕（查看清單、詳細、複製路徑） | 無底、字 INK 600、底線 | 底 SURFACE_HOVER | 底 SURFACE_PRESS | 2px FOCUS 圓角 4 | 字 TEXT_DISABLED |
| 路徑欄／下拉 | 底 SURFACE、1px BORDER_INPUT、內距 0/10 | 框 INK | — | 2px FOCUS | 底 BG、字 TEXT_MUTED |
| 欄位錯誤 | 1px ERROR 框；下方 ERROR 字 | 同 | — | 2px ERROR | — |
| 左欄類型項 | 字 RAIL_TEXT、副字 RAIL_MUTED | 底 RAIL_HOVER | 底 #2B2F38 | 2px BRAND_YELLOW 框 | 字 RAIL_MUTED |
| 左欄類型項（目前） | 底 BRAND_YELLOW、字 INK、副字 INK 70% | 不變 | 不變 | 2px RAIL_TEXT 框 | — |
| 左欄文字連結 | 字 RAIL_MUTED | 字 RAIL_TEXT、底 RAIL_HOVER | — | 2px BRAND_YELLOW | — |
| 分頁 | 字 TEXT_MUTED | 字 INK | — | 2px FOCUS | 字 TEXT_DISABLED |
| 分頁（目前） | 字 INK 600、下緣 2px INK | | | | |
| 表格列 | 底 SURFACE | 底 SURFACE_HOVER | — | 選取：底 #FFF7CC（黃 15%）、字 INK | — |
| 狀態徽章 | 圓點 8 + 文字；完成 SUCCESS、沒有結果 WARNING、失敗 ERROR | | | | |

所有按鈕游標為手形；停用元件一律附 tooltip 說明原因（「還缺: …」「分析進行中」）。

## 6. 動效規格

原則：這是一週幾次、每次等幾十分鐘的工具；動效只用來說明「狀態改變了」與「程式還活著」。Qt 的貝茲曲線寫法：

```python
def bezier(x1, y1, x2, y2) -> QEasingCurve:
    c = QEasingCurve(QEasingCurve.Type.BezierSpline)
    c.addCubicBezierSegment(QPointF(x1, y1), QPointF(x2, y2), QPointF(1, 1))
    return c
EASE_OUT    = bezier(0.23, 1, 0.32, 1)
EASE_IN_OUT = bezier(0.77, 0, 0.175, 1)
EASE        = bezier(0.25, 0.1, 0.25, 1)
```

| 什麼會動 | 為什麼 | 時間 | easing | 可否打斷 |
| --- | --- | --- | --- | --- |
| 進度條數值 | 回報是一格一格跳的，平滑後才看得出在前進 | 240ms | EASE_OUT | 可：新值到時從目前值重新出發（`QVariantAnimation` 改 start/end 再 start） |
| 步驟色塊換格（灰→黃、黃→深） | 讓眼睛注意到進到下一步 | 160ms 顏色插值 | EASE | 可：直接跳到終值 |
| 目前步驟色塊呼吸 | 長步驟（BLAST）可能幾分鐘不更新數字，證明沒有當掉 | 1600ms 一個來回，不透明度 1.0↔0.65，無限循環 | EASE_IN_OUT | 步驟改變或結束時立刻停在 1.0 |
| 取消等待時的呼吸 | 同上，改為警告色外框 | 同上 | EASE_IN_OUT | 同上 |
| Log 面板開合（滑鼠點） | 避免工作區突然被擠掉一塊 | 開 180ms、關 140ms（高度） | EASE_OUT | 可：從目前高度反向 |
| 狀態列提示（已複製…） | 短暫訊息需要出現與消失的過程 | 入 150ms、停 2.5s、出 200ms（不透明度） | EASE_OUT | 再次觸發時重設停留時間 |
| 主要按鈕 hover 顏色 | 指標移上去的回饋 | 100ms 顏色插值 | EASE | 可 |

不做動畫（直接切換）：
- 鍵盤觸發的一切（`Ctrl+L` 開 Log 直接出現、`Ctrl+1/2` 切頁）：重複動作加動畫只會變慢。
- 左欄切換 NGS／Sanger、分頁切換、結果出現：使用者等這一刻，延遲 200ms 都是阻礙。
- 次要按鈕、表格列、文字按鈕的 hover：數量多、出現頻繁，QSS 直接切換。
- 按下（pressed）：Qt Widgets 沒有便宜的縮放，用 pressed 底色即可。
- 「查看清單」展開、橫幅出現與關閉：版面高度動畫在 Qt 會讓整個 layout 每格重算，舊電腦會頓。
- 數字跳動（樣本數、計數）：資料不是表演。

系統關閉動畫時（`SystemParametersInfoW(SPI_GETCLIENTAREAANIMATION)` 為 False）：所有時間設 0，呼吸改為靜態（目前步驟維持黃底＋外框）。

## 7. 文案表

「沿用」= `src/utils/translations/` 已有此中文鍵與英文，直接用；未標示者為新字串。`{}` 為格式化參數。

### 7.1 外殼與左欄

| 位置 | 中文 | English |
| --- | --- | --- |
| 視窗標題 | Trim2Sort v{version}（沿用 get_window_title） | 同 |
| 執行中視窗標題 | {percent}% · {mode} - Trim2Sort | {percent}% · {mode} - Trim2Sort |
| 左欄 NGS | NGS | NGS |
| 左欄 NGS 副標 | eDNA · 配對端 FASTQ | eDNA · paired-end FASTQ |
| 左欄 Sanger | Sanger | Sanger |
| 左欄 Sanger 副標 | ab1 定序檔 | ab1 traces |
| 類型項 tooltip（分析中另一項） | {mode} 分析進行中 | {mode} analysis running |
| 對照表區標題 | 中文名對照表 | Chinese name table |
| 對照表日期 | 產生於 {date} | Generated {date} |
| 對照表過期 | 已 {days} 天未更新 | Not updated for {days} days |
| 過期 tooltip | 超過一年沒有重新產生, 對不上的物種會變多。更新方式見使用說明。 | Over a year old; more species will go unmatched. See the guide to update it. |
| 對照表無日期 | 沒有產生日期 | No generation date |
| 找不到對照表 | 找不到對照表, 結果不會有中文名 | No table found; results will have no Chinese names |
| 補充表按鈕 | 補充表 | Supplement |
| 補充表 tooltip | 開啟你自己的補充表 (docs/custom_ref.xlsx); 有填的格子會蓋過對照表 | Open your own supplement table (docs/custom_ref.xlsx); filled cells override the table |
| 建立補充表後提示 | 已建立補充表 | Supplement table created |
| 建立失敗（錯誤框標題／內文） | 無法建立補充表 ／ 無法建立:\n{path}\n\n{error} | Cannot create the supplement table ／ Cannot create:\n{path}\n\n{error} |
| 更換按鈕 | 更換 | Change |
| 更換 tooltip | 這次執行改用另一份對照表 (NGS 與 Sanger 都適用, 關閉程式後恢復自動選擇) | Use another table for this session (NGS and Sanger; resets when the program closes) |
| 已更換時檔名後綴 | (手動選擇) | (chosen manually) |
| 選檔對話框 | 選擇中文名對照表（沿用）; Excel 檔案（沿用）; 所有檔案（沿用） | 沿用 |
| 連結 | 使用說明 ／ 更新日誌 ／ 回報問題（沿用） | Guide ／ Changelog ／ Report a problem（沿用） |
| 回報問題 tooltip | 複製版本與工具狀態, 貼給維護者 | Copy version and tool status to send to the maintainer |
| 複製成功提示 | 已複製診斷資訊 | Diagnostics copied |
| 語言切換 tooltip（分析中） | 分析進行中不能切換語言 | The language cannot be changed during an analysis |
| 版本 | {label}（沿用 get_version_label） | 同 |

### 7.2 狀態列、橫幅、Log

| 位置 | 中文 | English |
| --- | --- | --- |
| 工具齊全 | 工具 ✓ cutadapt · vsearch · blastn | Tools ✓ cutadapt · vsearch · blastn |
| 工具有問題 | 工具 ✕ {names} | Tools ✕ {names} |
| Log 開關 | Log | Log |
| 橫幅：不是最新 | 程式不是最新版本（沿用） | Program is not up to date（沿用） |
| 橫幅：工具失敗 | 工具檢查失敗: {names} | Tool check failed: {names} |
| 橫幅：下載失敗 | 工具自動下載失敗, 使用中的版本可能與清單不同 | Automatic tool download failed; the version in use may differ from the list |
| 橫幅按鈕 | 詳細 ／ 收合 | Details ／ Hide |
| 橫幅關閉 tooltip | 這次不再顯示 | Hide for this session |
| Log 面板標題 | 執行紀錄 | Log |
| Log 截斷說明 | 只顯示最近 {count} 行, 完整紀錄在 logs/trim2sort.log | Showing the last {count} lines; the full log is in logs/trim2sort.log |
| Log 按鈕 | 開啟 log 檔 ／ 複製 | Open log file ／ Copy |

### 7.3 分析分頁（NGS／Sanger 共用標示 [共]）

| 位置 | 中文 | English |
| --- | --- | --- |
| 頁標題 | NGS 分析 ／ Sanger 分析 | NGS analysis ／ Sanger analysis |
| 分頁 [共] | 分析 ／ 結果 | Run ／ Results |
| 結果分頁停用 tooltip [共] | 分析結束後在這裡看每個樣本的結果 | Per-sample results appear here after an analysis |
| NGS 參數摘要 | {primer} · Q{quality} · ≥{length} bp | {primer} · Q{quality} · ≥{length} bp |
| 摘要已改 | （摘要後加）· 已修改 | · modified |
| Sanger 參數摘要 | Primer: {file} · 品質修剪 {cutoff} | Primer: {file} · quality trim {cutoff} |
| 設定按鈕 | 設定（沿用） | Settings（沿用） |
| 步驟 ① NGS | 資料庫 | Database |
| 資料庫資料夾 tooltip | BLAST 資料庫所在的資料夾, 路徑不可有中文 | Folder that holds the BLAST database; the path must not contain Chinese characters |
| 資料庫下拉標籤 | 資料庫 | Database |
| 沒有資料庫 | 這個資料夾裡沒有 .nal / .ndb | No .nal / .ndb in this folder |
| 缺 taxdb | 找不到 taxdb.btd / taxdb.bti, 結果的學名會是 N/A | taxdb.btd / taxdb.bti not found; scientific names will be N/A |
| 步驟 ① Sanger | 資料庫 | Database |
| Sanger 下拉 placeholder | 請選擇資料庫（沿用） | Select a database（沿用） |
| 步驟 ② [共] | 樣本資料夾 | Samples folder |
| 步驟 ③ [共] | 輸出資料夾 | Output folder |
| 路徑 placeholder [共] | 尚未選擇 | Not selected |
| 選擇按鈕 [共] | 選擇（沿用） | Select（沿用） |
| 樣本數 NGS | 找到 {count} 個樣本（沿用） | Found {count} samples（沿用） |
| 樣本數 Sanger | 找到 {count} 個 ab1 檔（沿用） | Found {count} ab1 files（沿用） |
| 查看清單 ／ 查看全部 ／ 收合 [共] | 查看清單 ／ 查看全部 ／ 收合 | Show list ／ Show all ／ Hide |
| 配對問題第一行 | {problem}, 另有 {extra} 個問題（組合沿用 `, 另有 {extra} 個問題`） | 沿用 |
| 清單欄名（NGS） | 樣本 ／ R1 ／ R2 | Sample ／ R1 ／ R2 |
| 讀不到資料夾 [共] | 無法讀取樣本資料夾: {error}（沿用） | 沿用 |
| 輸出為空 | 資料夾是空的 | Folder is empty |
| 輸出有舊結果 | 內有上一次的結果, 開始分析時會清除 | Contains previous results; they will be deleted when the analysis starts |
| 輸出等於樣本 | 輸出資料夾不能是樣本資料夾 | The output folder cannot be the samples folder |
| Sanger 輸出說明（回饋行灰字） | 結果檔名為 {prefix}.xlsx | Result file: {prefix}.xlsx |
| 還缺 [共] | 還缺: {items} | Missing: {items} |
| 可開始 [共] | 可以開始: {count} 個樣本 | Ready: {count} samples |
| 開始 [共] | 開始分析（沿用） | Analyze（沿用） |
| 開始 tooltip（可開始） | Ctrl+Enter | Ctrl+Enter |
| 開始中 [共] | 開始分析 {count} 個樣本（沿用） | Analyzing {count} samples（沿用） |
| 進度 NGS | 步驟 {number}/{total} {label}: {name}（沿用） | 沿用 |
| 進度 Sanger | 步驟 {step}/{total} {name}（沿用） | 沿用 |
| 色塊 tooltip NGS | {letter} {label} → {folder} | {letter} {label} → {folder} |
| 經過時間 | 已執行 {time} | Elapsed {time} |
| 取消 [共] | 取消（沿用） | Cancel（沿用） |
| 取消中按鈕 | 取消中… | Cancelling… |
| 取消中文字 | 取消中: 目前這個步驟結束後就會停止（沿用） | 沿用 |
| 已取消 | 分析已取消。輸出資料夾內是未完成的中間檔, 請勿使用。（沿用） | 沿用 |
| 另一頁分析中 | {mode} 分析進行中, 結束後才能開始 | {mode} analysis is running; start after it finishes |
| 收尾中 | 上一個分析正在停止, 請稍候 | The previous analysis is stopping, please wait |
| 無法開始 | 無法開始: {reason} | Cannot start: {reason} |
| 資料夾不存在（欄位下） | 資料夾不存在, 請重新選擇 | Folder not found. Select it again. |
| 資料庫檔不存在 | 在資料庫資料夾中找不到 {name}（取沿用字串首行） | 沿用 |
| 清不掉輸出 | 無法清空輸出資料夾（沿用）: {files}, 另有 {extra} 個 | 沿用 + `, plus {extra} more` |
| 結束後 | 分析結束, 看「結果」分頁 | Finished. See the Results tab. |
| 失敗後 | 分析失敗, 看「結果」分頁 | Analysis failed. See the Results tab. |

### 7.4 結果分頁

| 位置 | 中文 | English |
| --- | --- | --- |
| NGS 標題 | {total} 個樣本 | {total} samples |
| 計數 | 完成 {n} · 沒有結果 {n} · 失敗 {n}（狀態名沿用） | Done {n} · No result {n} · Failed {n} |
| Sanger 計數 | 有比對結果 {matched} · 沒有結果 {unmatched} | {matched} with matches · {unmatched} without results |
| 開啟資料夾 [共] | 開啟結果資料夾 | Open results folder |
| 開啟資料夾停用 tooltip | 沒有產生任何結果 | No results were produced |
| Sanger 開啟檔案 | 開啟結果檔 ／ 開啟資料夾 | Open result file ／ Open folder |
| 欄名 | 狀態 ／ 樣本 ／ OTU ／ 物種 ／ 讀數 ／ 原因 | Status ／ Sample ／ OTUs ／ Species ／ Reads ／ Reason |
| 列按鈕 | 開啟 ／ log | Open ／ Log |
| 開啟 tooltip | 開啟 {file} | Open {file} |
| 沒有算的數值 | — | — |
| Sanger 原因 | 修剪後沒有剩下序列, 或 BLAST 沒有比對 | No sequence left after trimming, or no BLAST match |
| Sanger 全有結果 | 每個樣本都有比對結果 | Every sample has a match |
| 結果位置 | 結果位於: {path}（沿用） | 沿用 |
| 複製路徑 | 複製路徑 | Copy path |
| 失敗說明 | 失敗的詳細原因: 開啟 log | Failure details: open the log |
| 流程錯誤標題 | 分析失敗（沿用） | 沿用 |
| 流程錯誤按鈕 | 開啟 log ／ 回報問題 | Open log ／ Report a problem |
| 開檔失敗（錯誤框） | 無法開啟檔案 ／ 無法開啟:\n{path}\n\n{error} | Cannot open file ／ Cannot open:\n{path}\n\n{error} |

### 7.5 設定對話框（NGS）

| 位置 | 中文 | English |
| --- | --- | --- |
| 標題 | NGS 設定（沿用） | NGS Settings（沿用） |
| 區塊 | 引子與門檻 ／ 工具 | Primers and thresholds ／ Tools |
| 欄位 | Primer 組合 ／ 正向 Primer (Forward) ／ 反向 Primer (Reverse) ／ 品質門檻 ／ 長度門檻（沿用，去掉結尾冒號） | 沿用 |
| 選項 | MiFish-U ／ 自訂 | MiFish-U ／ Custom |
| 品質門檻說明（欄位右側灰字） | 第一個低於此品質的位置截斷 | Truncate at the first base below this quality |
| 長度門檻說明 | bp, 短於此長度的序列捨棄 | bp; shorter sequences are discarded |
| 工具欄 | Cutadapt ／ Vsearch ／ Blastn | 同 |
| 工具狀態 | 自動偵測 ／ 手動指定 ／ 找不到 | Auto-detected ／ Set manually ／ Not found |
| 驗證錯誤（欄位下） | 沿用 `validate_config_values` 各訊息 | 沿用 |
| 按鈕 | 還原預設 ／ 取消（沿用） ／ 確定（沿用） | Restore defaults ／ Cancel ／ OK |

註 1：對照表選擇搬到左欄，Sanger 需改為讀取「目前使用的對照表」而非每次 `find_latest_ref_file()`；`versions.txt` 照實記錄該路徑。若早上來不及改 Sanger，左欄「更換」暫不出現（不可做成只對 NGS 生效卻沒說明的按鈕）。

## 8. 元件清單

| 元件 | 用途 | 屬性 | 狀態 |
| --- | --- | --- | --- |
| `Rail(QFrame)` | 左欄：標誌、類型項、對照表區、連結、語言、版本 | `current_mode`, `running_mode` | 見 5.1 |
| `ModeItem(QAbstractButton)` | 兩行文字＋圖示的類型項，自繪 | `title`, `subtitle`, `icon`, `checked` | normal/hover/pressed/focus/checked/disabled |
| `RefTableCard(QWidget)` | 對照表檔名、日期、狀態點、補充表／更換 | `path`, `generated_at`, `state: ok/stale/undated/missing`, `manual: bool` | 4 種狀態點 |
| `StepRow(QWidget)` | 一個步驟：編號圓、標籤、路徑欄、選擇、回饋行、可展開清單 | `number`, `label`, `path`, `feedback: Feedback` | empty/ok/warning/error/disabled |
| `Feedback`（dataclass） | 回饋行內容 | `kind: none/muted/ok/warning/error`, `text`, `detail_rows: list` | — |
| `PathField(QLineEdit)` | 可貼上路徑，Enter/離開時發 `committed` 訊號 | `placeholder` | normal/hover/focus/error/disabled |
| `PipelineStrip(QWidget)` | 自繪 A–I（或 1–4）色塊 | `steps: list[(letter, label, folder)]`, `current: int`, `state: idle/running/cancelling/done/failed` | 每格 todo/now/done；呼吸動畫 |
| `ActionBar(QWidget)` | 色塊＋狀態文字＋經過時間＋主要按鈕＋進度條 | `mode: blocked/ready/running/cancelling/cancelled/finished` | 見 4.2–4.3 |
| `Banner(QFrame)` | 頂端提醒 | `kind: warning/error`, `title`, `detail`, `dismissible` | collapsed/expanded |
| `ResultsView(QWidget)` | 結果分頁：標題計數、警告區、表格、底部路徑 | `report`, `kind: ngs/sanger` | 見 4.4 |
| `StatusBadgeDelegate(QStyledItemDelegate)` | 表格狀態欄：圓點＋文字 | `status` | — |
| `ResultsModel(QAbstractTableModel)` | 逐樣本資料（不寫平行陣列，一列一個 `SampleOutcome`） | — | 排序用 `QSortFilterProxyModel` |
| `LogPanel(QWidget)` | `QPlainTextEdit`（唯讀、`setMaximumBlockCount(5000)`、Consolas）＋標題列 | — | WARNING 列 WARNING 色、ERROR 列 ERROR 色 |
| `QtLogHandler(logging.Handler)` | 把 log 經 signal 送到主執行緒 | — | 只在主執行緒 append |
| `Toast`（狀態列右側 QLabel） | 短暫提示 | `text` | 見動效 |
| `SettingsDialog(QDialog)` | NGS 設定 | 讀寫 `NGSConfig` | 欄位錯誤時「確定」不關閉 |
| `DocViewer(QWidget)` | 使用說明／更新日誌 | `QTextBrowser.setMarkdown`，`setOpenExternalLinks(True)` | 讀檔失敗沿用錯誤框 |

### 8.1 圖示（共 11 個，16×16 格、1.5px 線、圓端，色隨文字）

以 SVG 字串存在 `src/ui/icons.py`，用 `QSvgRenderer` 依目前文字色繪製。

| 名稱 | 用途 | SVG path（viewBox 0 0 16 16） |
| --- | --- | --- |
| `ngs` | 左欄 NGS（兩條配對讀序） | `M2 5.5h9M5 10.5h9M11 5.5l-1.5-1.5M5 10.5l1.5 1.5` |
| `sanger` | 左欄 Sanger（層析峰） | `M1.5 12c1.5 0 1.5-7 3-7s1.5 7 3 7 1.5-4 3-4 1.5 4 3 4` |
| `folder` | 選擇、開啟資料夾 | `M2 4.5h4l1.5 1.5H14v6.5H2z` |
| `file` | 開啟檔案 | `M4 2h5l3 3v9H4zM9 2v3h3` |
| `check` | 回饋 OK | `M3.5 8.5l3 3 6-7` |
| `cross` | 回饋錯誤、關閉橫幅 | `M4 4l8 8M12 4l-8 8` |
| `alert` | 警告 | `M8 2.5l6 11H2zM8 7v3M8 11.8v.2` |
| `chevron` | 查看清單展開（旋轉 90° 表示已展開，直接切換） | `M6 4l4 4-4 4` |
| `sliders` | 設定 | `M3 4.5h10M3 11.5h10M6 3v3M10 10v3` |
| `copy` | 複製路徑、回報問題 | `M5.5 5.5h7v7h-7zM3.5 10.5v-7h7` |
| `log` | Log 開關、列按鈕 | `M3 4h10M3 8h10M3 12h6` |

步驟編號圓與狀態圓點用 QPainter 直接畫，不算圖示。不使用 Unicode 符號（✓ ✕ ⚠ ✦）當圖示；文案表中的 ✓／✕ 只是線框示意，實作用上表圖示。

## 9. 優先序

**必做（早上驗收一定要有）**
1. 單一主視窗：左欄（標誌、NGS／Sanger、語言、版本、使用說明／更新日誌／回報問題）＋狀態列；記住上次類型與所有舊有欄位狀態。
2. NGS 頁三步驟（資料庫資料夾＋下拉、樣本、輸出）與全部即時回饋：樣本數、配對問題＋可展開清單、缺 taxdb、輸出有舊結果、輸出等於樣本。
3. Sanger 頁同一套版面與回饋。
4. 動作列：還缺／可開始文字、開始分析、PipelineStrip、進度條、步驟文字、經過時間、取消與「取消中」狀態；Sanger 可取消（步驟之間）。
5. 開始時所有檢查改為就地錯誤（不跳框）；分析中關窗確認框。
6. 結果分頁：計數、警告與提醒、逐樣本表（狀態、樣本、原因）、開啟結果資料夾、開啟該樣本檔案、流程錯誤狀態；Sanger 結果檔按鈕與沒有結果的清單。結束時工作列閃爍、執行中標題顯示百分比。
7. NGS 設定對話框：引子、門檻、工具路徑、欄位內驗證、還原預設；標題列參數摘要。
8. 啟動檢查改為橫幅；狀態列工具摘要。
9. 左欄對照表區：檔名、產生日期、過期狀態、補充表按鈕（不存在則建立含欄名的空表）。
10. Log 面板（收合式）。
11. tokens 與 QSS 集中在單一檔案；兩種語言都不截字（英文在 900 寬下也放得下）。

**應做**
1. 結果表的 OTU／物種／讀數三欄（需在 `_write_result` 把數字放進 `SampleOutcome`；未接上前整欄隱藏）。
2. 對照表「更換」（同時套用 NGS 與 Sanger，見 §7 註 1）。
3. 動效：進度條平滑、目前步驟呼吸、Log 開合、狀態列提示。
4. 使用說明／更新日誌以 Markdown 呈現。
5. 視窗大小與位置記憶。

**可延後**
1. 物種組成長條圖：結果的 xlsx 已有完整資料，第一版只能畫「各樣本前 N 名」，N 以外的資料看不出被省略，比沒有更容易誤讀；等使用者說出要比較什麼（樣本間？`*NO HIT*` 比例？）再做。觸發條件：使用者第二次要求、或要求在程式內比較樣本。
2. 結果表篩選、搜尋。
3. 深色主題：觸發條件為使用者回報在暗室使用。

## 10. 驗收清單（看截圖逐項判定是／否）

1. 1366×768、125% 縮放下，視窗完整顯示，動作列與狀態列不被工作列遮住。
2. 英文介面在 900×540 下，沒有任何按鈕、標籤、回饋行被截斷或出現 `…`（路徑欄除外）。
3. 只有一個主視窗；NGS 與 Sanger 都能從左欄一次點到。
4. 左欄目前類型為黃底黑字，另一項為深底淺字。
5. 開程式時欄位填回上次的資料夾，樣本數回饋同時出現。
6. 三個步驟有 ①②③ 編號，標籤在欄位上方、左緣對齊。
7. 欄位未填完時，動作列寫出「還缺: …」且列出正確的名稱；開始分析為灰色。
8. 填完後動作列寫「可以開始: N 個樣本」，開始分析為黃底黑字、有深色細框。
9. 選了有配對問題的樣本資料夾：欄位下方紅字顯示第一個問題與「另有 N 個問題」，「查看全部」展開完整清單。
10. 輸出資料夾內有上次結果時，出現警告色提示「開始分析時會清除」。
11. 開始時的任何檢查失敗都沒有跳出對話框，錯誤出現在對應欄位下方。
12. 執行中：表單停用、色塊目前步驟為黃、已完成為深色、進度條前進、經過時間每秒變化。
13. 視窗標題在執行中顯示百分比，結束後恢復。
14. 按取消後按鈕變「取消中…」並停用，文字說明「目前這個步驟結束後就會停止」。
15. Sanger 分析也能取消。
16. 取消後動作列持續顯示「輸出資料夾內是未完成的中間檔, 請勿使用」。
17. 分析結束自動切到「結果」分頁，沒有 messagebox。
18. 結果表狀態欄有圓點＋文字（不只靠顏色），失敗與沒有結果排在最前。
19. 完成列的「開啟」開到正確的 xlsx；「開啟結果資料夾」開到 `I_sorted_blasts`（Sanger 開結果檔所在資料夾）。
20. 若 OTU／物種／讀數欄出現，失敗與沒有結果的列顯示 `—`，沒有任何湊出來的 0。
21. 流程錯誤時「結果」分頁顯示「分析失敗」、錯誤原文、開啟 log、回報問題。
22. 左欄對照表區顯示檔名與產生日期；把日期改成兩年前時出現「已 N 天未更新」。
23. 「補充表」在檔案不存在時建立含欄名的空表並開啟。
24. Log 面板可開關，內容即時增加，警告與錯誤有顏色區分。
25. 設定對話框輸入非 IUPAC 字元時，錯誤出現在欄位下方，對話框不關閉。
26. 設定改過後，標題列摘要顯示新值與「已修改」。
27. 分析中語言切換停用且有 tooltip；分析中關視窗跳出唯一的確認框，預設按鈕是「繼續分析」。
28. 全介面沒有驚嘆號、表情符號、Unicode 符號當圖示、陰影、漸層。
29. 鍵盤可走完整流程：Tab 依 §3.5 順序、Ctrl+Enter 開始、焦點框清楚可見。
30. 舊 → 新對照表（§2.2）每一列都能在新介面找到。
