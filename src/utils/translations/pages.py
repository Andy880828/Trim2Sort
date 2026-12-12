"""英文翻譯: src/ui/analysis.py、ngs_page.py、sanger_page.py、settings_dialog.py (分析頁)"""

PAGES: dict[str, str] = {
    # 標題與分頁
    "NGS 分析": "NGS analysis",
    "Sanger 分析": "Sanger analysis",
    "分析": "Run",
    "結果": "Results",
    "分析結束後在這裡看每個樣本的結果": "Per-sample results appear here after an analysis",
    "品質修剪 {cutoff}": "Quality trim {cutoff}",
    "Primer: {file} · 品質修剪 {cutoff}": "Primer: {file} · quality trim {cutoff}",
    "自訂": "Custom",
    "{summary} · 已修改": "{summary} · modified",
    # 步驟與欄位
    "樣本資料夾": "Samples folder",
    "存放樣本檔案的資料夾": "Folder that holds the sample files",
    "分析結果寫入的資料夾": "Folder where the results are written",
    "BLAST 資料庫所在的資料夾, 路徑不可有中文": (
        "Folder that holds the BLAST database; the path must not contain Chinese characters"
    ),
    "Sanger 序列比對用的資料庫": "Database used for the Sanger sequence search",
    "先選擇資料庫資料夾": "Select the database folder first",
    "選擇資料庫資料夾": "Select the database folder",
    "選擇樣本資料夾": "Select the samples folder",
    "選擇輸出資料夾": "Select the output folder",
    # 回饋
    "資料夾不存在, 請重新選擇": "Folder not found. Select it again.",
    "無法讀取資料夾: {error}": "Cannot read the folder: {error}",
    "這個資料夾裡沒有 .nal / .ndb": "No .nal / .ndb in this folder",
    "找不到 taxdb.btd / taxdb.bti, 結果的學名會是 N/A": (
        "taxdb.btd / taxdb.bti not found; scientific names will be N/A"
    ),
    "查看清單": "Show list",
    "查看全部": "Show all",
    "內有上一次的結果, 開始分析時會清除": (
        "Contains previous results; they will be deleted when the analysis starts"
    ),
    "資料夾是空的": "Folder is empty",
    "輸出資料夾不能是樣本資料夾": "The output folder cannot be the samples folder",
    "{count} 個樣本編號重複": "{count} duplicated sample IDs",
    "資料夾內沒有 .ab1 檔": "No .ab1 files in the folder",
    "檔案": "File",
    "結果檔名為 {prefix}.xlsx": "Result file: {prefix}.xlsx",
    # 動作列
    "還缺: {items}": "Missing: {items}",
    "可以開始: {count} 個樣本": "Ready: {count} samples",
    "無法開始: {reason}": "Cannot start: {reason}",
    "{mode} 分析進行中, 結束後才能開始": "{mode} analysis is running; start after it finishes",
    "上一個分析正在停止, 請稍候": "The previous analysis is stopping, please wait",
    "取消中…": "Cancelling…",
    "已執行 {time}": "Elapsed {time}",
    "分析結束, 看「結果」分頁": "Finished. See the Results tab.",
    "分析失敗, 看「結果」分頁": "Analysis failed. See the Results tab.",
    "開始分析前的檢查發生未預期的錯誤": "Unexpected error while checking before the analysis",
    "顯示分析結果時發生錯誤": "Error while showing the analysis results",
    # 設定對話框
    "引子與門檻": "Primers and thresholds",
    "Primer 組合": "Primer set",
    "正向 Primer (Forward)": "Forward primer",
    "反向 Primer (Reverse)": "Reverse primer",
    "第一個低於此品質的位置截斷": "Truncate at the first base below this quality",
    "bp, 短於此長度的序列捨棄": "bp; shorter sequences are discarded",
    "MiFish-U 的引子固定, 要修改請選「自訂」": (
        "The MiFish-U primers are fixed; choose Custom to edit them"
    ),
    "自動偵測": "Auto-detected",
    "手動指定": "Set manually",
    "選擇 {name} 執行檔": "Select the {name} executable",
    "還原預設": "Restore defaults",
}
