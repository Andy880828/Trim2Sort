"""英文翻譯: src/sanger.py、src/main.py、src/utils/ui_state.py、src/utils/background.py、對照表與補充表訊息"""

UI: dict[str, str] = {
    "中文名對照表沒有產生日期（舊格式），無法判斷是否過期": (
        "The Chinese name table has no generation date (old format); its age is unknown"
    ),
    "中文名對照表產生於 {date}，已 {days} 天未更新；更新方式見使用說明": (
        "The Chinese name table was generated on {date}, {days} days ago; see the guide for how to update it"
    ),
    "補充表套用 {count} 筆": "Supplement table: {count} rows applied",
    "讀取補充表失敗：{path}": "Failed to read the supplement table: {path}",
    "補充表讀取失敗，這次沒有套用：{path} ({error})": (
        "The supplement table could not be read and was not applied: {path} ({error})"
    ),
    "補充表沒有 Scientific_name 欄位，這次沒有套用：{path}": (
        "The supplement table has no Scientific_name column and was not applied: {path}"
    ),
    "補充表有 {count} 筆重複的 Scientific_name，只採用各自的第一筆": (
        "The supplement table has {count} duplicated Scientific_name rows; only the first of each is used"
    ),
    "補充表有對照表沒有的欄位，已略過：{columns}": (
        "Columns in the supplement table that the Chinese name table does not have were ignored: {columns}"
    ),
    "中文名對照表的產生日期無法辨識：{value}": "Unrecognized generation date in the Chinese name table: {value}",
    "中文名對照表的 genus 工作表欄位不完整，這次不使用屬對科的對照": (
        "The genus sheet of the Chinese name table is missing columns; the genus-to-family lookup is not used this time"
    ),
    "分析進行中": "Analysis in progress",
    "介面語言已切換為 {language}": "Interface language switched to {language}",
    # --- 共用的按鈕與提示 ---
    "選擇": "Select",
    "開始分析": "Start analysis",
    "取消": "Cancel",
    "確定": "OK",
    "使用說明": "Guide",
    "更新日誌": "Changelog",
    "回報問題": "Report an issue",
    # --- 診斷資訊與文件 ---
    "組合診斷資訊失敗：{error}": "Failed to build diagnostics: {error}",
    "無法取得診斷資訊": "Cannot get diagnostics",
    "已複製診斷資訊到剪貼簿": "Diagnostics copied to the clipboard",
    "已複製": "Copied",
    "無法讀取 {path}：{error}": "Cannot read {path}: {error}",
    "無法開啟文件": "Cannot open document",
    "無法讀取：\n{path}\n\n{error}": "Cannot read:\n{path}\n\n{error}",
    # --- 說明視窗 ---
    "目錄": "Contents",
    "搜尋（Ctrl+F）": "Search (Ctrl+F)",
    "在文件中搜尋": "Search in document",
    "上一個": "Previous match",
    "下一個": "Next match",
    "關閉搜尋": "Close search",
    "沒有符合的內容": "No matches",
    "找不到檔案：\n{path}": "File not found:\n{path}",
    "無法用預設程式開啟：\n{url}": "Cannot open with the default program:\n{url}",
    "無法用預設程式開啟：{url}": "Cannot open with the default program: {url}",
    "說明文件的連結指向不存在的檔案：{path}": "A link in the document points to a missing file: {path}",
    "說明文件的標題數不一致：{path}（轉換 {expected}，排版 {actual}）": "Heading count mismatch in the document {path} (parsed {expected}, laid out {actual})",
    # --- ui_state.py ---
    "讀不到介面紀錄 {path}，以空白開始：{error}": "Cannot read the interface record {path}, starting empty: {error}",
    "介面紀錄 {path} 不是有效的 JSON，以空白開始：{error}": "Interface record {path} is not valid JSON, starting empty: {error}",
    "介面紀錄 {path} 的內容不是物件 ({type_name})，以空白開始": "Interface record {path} is not an object ({type_name}), starting empty",
    "介面紀錄的 {section!r} 不是物件，略過": "Interface record section {section!r} is not an object, skipped",
    "介面紀錄的 {section}.{key} 不是非空字串 ({value!r})，略過": "Interface record {section}.{key} is not a non-empty string ({value!r}), skipped",
    "介面紀錄的 {section}.{key} 資料夾已不存在，不填回去：{value}": "Interface record {section}.{key}: the folder no longer exists, not restored: {value}",
    "無法儲存介面紀錄 {path}：{error}": "Cannot save the interface record {path}: {error}",
    # --- background.py ---
    "背景工作發生未預期的錯誤": "Unexpected error in the background task",
    # --- 啟動檢查 ---
    "Trim2Sort 版本：{label} branch={branch} behind={behind} 本機修改={modified}": "Trim2Sort version: {label} branch={branch} behind={behind} local changes={modified}",
    "程式不是最新版本": "Program is not up to date",
    "\n\n自動下載失敗的原因：\n": "\n\nWhy the automatic download failed:\n",
    "工具目前可以執行，但自動下載或更新沒有成功，使用中的版本可能與清單不同：\n\n": "The tools can run, but the automatic download / update failed, so the version in use may differ from the list:\n\n",
    "工具清單錯誤": "Tool list error",
    # --- sanger.py ---
    "共 {total} 個樣本：有比對結果 {matched}，沒有結果 {unmatched}": "{total} samples: {matched} with matches, {unmatched} without results",
    " … 等 {count} 個": " ... and {count} in total",
    "● 沒有結果（修剪後沒有序列，或 BLAST 沒有比對結果）：{shown}{more}": "● No result (no sequence left after trimming, or no BLAST match): {shown}{more}",
    "※ {warning}": "* {warning}",
    "結果檔：{path}": "Result file: {path}",
    "資料夾內沒有 .ab1 檔：\n{folder}": "No .ab1 files in the folder:\n{folder}",
    "以下樣本編號對應到多個 ab1 檔，結果會分不出是哪一個，請修改檔名：\n": "The following sample IDs match more than one ab1 file, so results cannot be told apart. Please rename the files:\n",
    "無法讀取 cutadapt 報告：{path} ({error})": "Cannot read the cutadapt report: {path} ({error})",
    "讀不到 cutadapt 報告，不知道幾條序列找到 Primer（{name}）": (
        "Cannot read the cutadapt report, so the number of sequences with a primer ({name}) "
        "is unknown"
    ),
    "cutadapt：{total} 條序列中 {found} 條找到 Primer": (
        "cutadapt: primers found in {found} of {total} sequences"
    ),
    "{total} 條序列都沒有找到 Primer（{name}），請確認 Primer 組合與定序的基因片段相符": (
        "No primer ({name}) was found in any of the {total} sequences. Check that the primer set "
        "matches the sequenced gene region"
    ),
    "{total} 條序列中 {found} 條找到 Primer（{name}）": (
        "Primers ({name}) found in {found} of {total} sequences"
    ),
    "步驟 {step}/{total} {name}": "Step {step}/{total} {name}",
    "找到 {count} 個 ab1 檔": "Found {count} ab1 files",
    "品質修剪門檻": "Quality trimming threshold",
}
