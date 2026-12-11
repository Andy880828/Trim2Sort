"""英文翻譯: src/sanger.py、src/main.py、src/utils/ui_*.py、src/utils/background.py"""

UI: dict[str, str] = {
    "中文名對照表沒有產生日期 (舊格式), 無法判斷是否過期": (
        "The Chinese name table has no generation date (old format); its age is unknown"
    ),
    "中文名對照表產生於 {date}, 已 {days} 天未更新; 更新方式見使用說明": (
        "The Chinese name table was generated on {date}, {days} days ago; see the guide for how to update it"
    ),
    "補充表套用 {count} 筆": "Supplement table: {count} rows applied",
    "讀取補充表失敗: {path}": "Failed to read the supplement table: {path}",
    "補充表讀取失敗, 這次沒有套用: {path} ({error})": (
        "The supplement table could not be read and was not applied: {path} ({error})"
    ),
    "補充表沒有 Scientific_name 欄位, 這次沒有套用: {path}": (
        "The supplement table has no Scientific_name column and was not applied: {path}"
    ),
    "補充表有 {count} 筆重複的 Scientific_name, 只採用各自的第一筆": (
        "The supplement table has {count} duplicated Scientific_name rows; only the first of each is used"
    ),
    "補充表有對照表沒有的欄位, 已略過: {columns}": (
        "Columns in the supplement table that the reference table does not have were ignored: {columns}"
    ),
    "中文名對照表的產生日期無法辨識: {value}": "Unrecognized generation date in the Chinese name table: {value}",
    "中文名對照表的 genus 工作表欄位不完整, 這次不使用屬對科的對照": (
        "The genus sheet of the Chinese name table is missing columns; the genus-to-family lookup is not used this time"
    ),
    "無法設定視窗圖示: {error}": "Could not set the window icon: {error}",
    "分析進行中": "Analysis in progress",
    "分析進行中不能切換語言, 請等分析結束後再切換。": (
        "The language cannot be changed while an analysis is running. Please switch after it finishes."
    ),
    "介面語言已切換為 {language}": "Interface language switched to {language}",
    # --- ui_config.py: 跨視窗共用的按鈕與提示 ---
    "選擇": "Select",
    "設定": "Settings",
    "開始分析": "Analyze",
    "取消": "Cancel",
    "確定": "OK",
    "全部選好之後, 按「開始分析」": 'When everything is selected, click "Analyze"',
    "使用說明": "Guide",
    "更新日誌": "Changelog",
    "回報問題": "Report a problem",
    # --- ui_helpers.py ---
    "開啟結果": "Open results",
    "要開啟結果資料夾嗎?\n{folder}": "Open the results folder?\n{folder}",
    "無法開啟結果資料夾 {folder}: {error}": "Cannot open the results folder {folder}: {error}",
    "無法開啟資料夾": "Cannot open folder",
    "無法開啟結果資料夾:\n{folder}\n\n{error}": "Cannot open the results folder:\n{folder}\n\n{error}",
    "組合診斷資訊失敗: {error}": "Failed to build diagnostics: {error}",
    "無法取得診斷資訊": "Cannot get diagnostics",
    "已複製診斷資訊到剪貼簿": "Diagnostics copied to the clipboard",
    "已複製": "Copied",
    "診斷資訊已複製, 貼給維護者即可。": "Diagnostics copied. Paste them to the maintainer.",
    "無法讀取 {path}: {error}": "Cannot read {path}: {error}",
    "無法開啟文件": "Cannot open document",
    "無法讀取:\n{path}\n\n{error}": "Cannot read:\n{path}\n\n{error}",
    # --- ui_state.py ---
    "讀不到介面記錄 {path}, 以空白開始: {error}": "Cannot read the interface record {path}, starting empty: {error}",
    "介面記錄 {path} 不是有效的 JSON, 以空白開始: {error}": "Interface record {path} is not valid JSON, starting empty: {error}",
    "介面記錄 {path} 的內容不是物件 ({type_name}), 以空白開始": "Interface record {path} is not an object ({type_name}), starting empty",
    "介面記錄的 {section!r} 不是物件, 略過": "Interface record section {section!r} is not an object, skipped",
    "介面記錄的 {section}.{key} 不是非空字串 ({value!r}), 略過": "Interface record {section}.{key} is not a non-empty string ({value!r}), skipped",
    "介面記錄的 {section}.{key} 資料夾已不存在, 不填回去: {value}": "Interface record {section}.{key}: the folder no longer exists, not restored: {value}",
    "無法儲存介面記錄 {path}: {error}": "Cannot save the interface record {path}: {error}",
    # --- background.py ---
    "背景工作發生未預期的錯誤": "Unexpected error in the background task",
    "視窗已關閉, 已要求背景工作停止": "Window closed; the background task was asked to stop",
    # --- main.py ---
    "Trim2Sort 版本: {label} branch={branch} behind={behind} 本機修改={modified}": "Trim2Sort version: {label} branch={branch} behind={behind} local changes={modified}",
    "程式不是最新版本": "Program is not up to date",
    "\n\n自動下載失敗的原因:\n": "\n\nWhy the automatic download failed:\n",
    "工具檢查失敗": "Tool check failed",
    "工具自動下載失敗": "Automatic tool download failed",
    "工具目前可以執行, 但自動下載 / 更新沒有成功, 使用中的版本可能與清單不同:\n\n": "The tools can run, but the automatic download / update failed, so the version in use may differ from the list:\n\n",
    "步驟 0: 選擇定序資料的種類": "Step 0: Select the sequencing data type",
    "工具清單錯誤": "Tool list error",
    # --- sanger.py ---
    "primer 檔沒有任何序列: {path}": "The primer file has no sequences: {path}",
    "共 {total} 個樣本: 有比對結果 {matched}, 沒有結果 {unmatched}": "{total} samples: {matched} with matches, {unmatched} without results",
    " … 等 {count} 個": " ... and {count} in total",
    "● 沒有結果 (修剪後沒有剩下序列, 或 BLAST 沒有比對): {shown}{more}": "● No result (no sequence left after trimming, or no BLAST match): {shown}{more}",
    "※ {warning}": "* {warning}",
    "結果檔: {path}": "Result file: {path}",
    "資料夾內沒有 .ab1 檔:\n{folder}": "No .ab1 files in the folder:\n{folder}",
    "以下樣本編號對應到多個 ab1 檔, 結果會分不出是哪一個, 請修改檔名:\n": "The following sample IDs match more than one ab1 file, so results cannot be told apart. Please rename the files:\n",
    "找不到資料庫 {name}。\nSanger 分析的資料庫需放在專案資料夾下的 {folder}\\ :\n{path}": "Database {name} not found.\nThe database for Sanger analysis must be placed in {folder}\\ under the project folder:\n{path}",
    "步驟 {step}/{total} {name}": "Step {step}/{total} {name}",
    "讀取 {count} 個 ab1 檔": "Reading {count} ab1 files",
    "修剪 primer 與低品質端": "Trimming primers and low-quality ends",
    "BLAST 比對": "BLAST search",
    "整理結果": "Compiling results",
    "步驟 1: 選擇要比對的資料庫": "Step 1: Select the database to match against",
    "步驟 2: 選擇樣本 (.ab1) 所在的資料夾": "Step 2: Select the samples (.ab1) folder",
    "步驟 3: 選擇輸出結果的資料夾": "Step 3: Select the output folder",
    "請選擇資料庫": "Select a database",
    "無法讀取樣本資料夾 {folder}: {error}": "Cannot read the samples folder {folder}: {error}",
    "無法讀取樣本資料夾: {error}": "Cannot read the samples folder: {error}",
    "找到 {count} 個 ab1 檔": "Found {count} ab1 files",
    "上一個分析還在進行": "Previous analysis still running",
    "另一個分析還在執行中, 請等它結束後再開始。": "Another analysis is still running. Please wait for it to finish.",
    "輸入或輸出資料夾不存在": "The input or output folder does not exist",
    "資料夾不存在": "Folder not found",
    "樣本或輸出資料夾不存在, 請重新選擇。": "The samples or output folder does not exist. Please select it again.",
    "未選擇資料庫": "No database selected",
    "請先在「步驟 1」選擇資料庫。": 'Please select a database in "Step 1" first.',
    "無法開始分析": "Cannot start analysis",
    "樣本數": "Number of samples",
    "Primer 檔": "Primer file",
    "品質修剪門檻": "Quality trimming cutoff",
    "資料庫": "Database",
    "中文名對照表 (ref)": "Chinese name table (ref)",
    "未設定": "Not set",
    "分析已取消": "Analysis cancelled",
    "開始分析 {count} 個樣本": "Analyzing {count} samples",
    "分析結束": "Analysis finished",
    "分析結束:\n{summary}": "Analysis finished:\n{summary}",
    "分析完成": "Analysis complete",
    "分析結束, 但有需要注意的項目": "Analysis finished, but some items need attention",
    "分析失敗": "Analysis failed",
    "Sanger 分析過程發生錯誤: {error}": "Error during Sanger analysis: {error}",
    "Sanger 分析失敗, 詳細內容請看 logs/trim2sort.log\n\n{detail}": "Sanger analysis failed. See logs/trim2sort.log for details.\n\n{detail}",
}
