"""英文翻譯: src/ngs.py"""

NGS: dict[str, str] = {
    # 樣本狀態與總結
    "完成": "Done",
    "沒有結果": "No result",
    "失敗": "Failed",
    "共 {total} 個樣本: {breakdown}": "{total} samples: {breakdown}",
    "● {sample} {status}: {detail}": "● {sample} {status}: {detail}",
    "結果位於: {path}": "Results are in: {path}",
    "失敗的詳細原因請看 logs/trim2sort.log": "See logs/trim2sort.log for details on the failures",
    # 設定驗證
    "品質門檻": "Quality threshold",
    "長度門檻": "Length threshold",
    "{label} 不可空白。": "{label} cannot be empty.",
    "{label} 含有不是核苷酸代碼的字元: {chars}": (
        "{label} contains characters that are not nucleotide codes: {chars}"
    ),
    "{label} 必須是整數, 目前輸入的是: {entered!r}": (
        "{label} must be an integer. You entered: {entered!r}"
    ),
    "{label} 不可為負數: {value}": "{label} cannot be negative: {value}",
    # 設定視窗
    "NGS 設定": "NGS Settings",
    "Primer 組合:": "Primer set:",
    "正向 Primer (Forward):": "Forward primer:",
    "反向 Primer (Reverse):": "Reverse primer:",
    "品質門檻:": "Quality threshold:",
    "長度門檻:": "Length threshold:",
    "中文名對照表 (自動偵測):": "Chinese name table (auto-detected):",
    "選擇中文名對照表": "Select the Chinese name table",
    "Excel 檔案": "Excel files",
    "所有檔案": "All files",
    "設定有誤": "Invalid settings",
    # 主視窗
    "步驟 1: Cutadapt (自動偵測, 來自 Python 環境)": ("Step 1: Cutadapt (auto-detected)"),
    "步驟 2: Vsearch (自動偵測, 第一次執行時自動下載)": ("Step 2: Vsearch (auto-detected)"),
    "步驟 3: Blastn (自動偵測)": "Step 3: Blastn (auto-detected)",
    "步驟 4: 選擇資料庫所在的資料夾": "Step 4: Select the database folder",
    "步驟 5: 選擇樣本所在的資料夾": "Step 5: Select the samples folder",
    "步驟 6: 選擇輸出結果的資料夾": "Step 6: Select the output folder",
    "選擇資料庫 (.nal / .ndb)": "Select a database (.nal / .ndb)",
    "找不到物種名稱資料": "Species name data not found",
    "資料庫資料夾內找不到 taxdb.btd 與 taxdb.bti, 結果中的學名會顯示為 N/A。": (
        "taxdb.btd and taxdb.bti were not found in the database folder. "
        "Scientific names in the results will show as N/A."
    ),
    "找到 {count} 個樣本": "Found {count} samples",
    ", 另有 {extra} 個問題": ", plus {extra} more problems",
    "{problem}{more} (按「{analyse}」可看完整清單)": (
        '{problem}{more} (click "{analyse}" to see the full list)'
    ),
    "無法讀取樣本資料夾 {path}: {error}": "Cannot read the samples folder {path}: {error}",
    "無法讀取樣本資料夾: {error}": "Cannot read the samples folder: {error}",
    # 開始 / 取消 / 結束分析
    "取消中: 目前這個步驟結束後就會停止": "Cancelling: will stop after the current step finishes",
    "上一個分析還在收尾": "Previous analysis is still finishing",
    "上一個分析正在停止中, 請稍候幾秒再開始。": (
        "The previous analysis is still stopping. Please wait a few seconds and try again."
    ),
    "樣本或輸出資料夾不存在": "The samples or output folder does not exist",
    "資料夾不存在": "Folder not found",
    "樣本或輸出資料夾不存在, 請重新選擇。": (
        "The samples or output folder does not exist. Please select it again."
    ),
    "樣本檔案無法配對: {error}": "Sample files cannot be paired: {error}",
    "樣本檔案無法配對": "Sample files cannot be paired",
    "工具檢查失敗": "Tool check failed",
    "在資料庫資料夾中找不到 {name}:\n{directory}\n請重新選擇資料庫。": (
        "{name} was not found in the database folder:\n{directory}\nPlease select a database again."
    ),
    "找不到資料庫": "Database not found",
    "無法清空輸出資料夾": "Cannot clear the output folder",
    "樣本數": "Number of samples",
    "品質截尾門檻": "Quality truncation threshold",
    "最短長度": "Minimum length",
    "Identity 門檻 (%)": "Identity threshold (%)",
    "資料庫": "Database",
    "中文名對照表 (ref)": "Chinese name table (ref)",
    "未設定": "Not set",
    "開始分析 {count} 個樣本": "Analyzing {count} samples",
    "分析結束": "Analysis finished",
    "分析結束:\n{summary}": "Analysis finished:\n{summary}",
    "分析完成": "Analysis complete",
    "分析結束, 但有需要注意的項目": "Analysis finished, but some items need attention",
    "分析失敗": "Analysis failed",
    "分析過程發生錯誤: {error}": "An error occurred during analysis: {error}",
    "分析過程發生錯誤, 詳細內容請看 logs/trim2sort.log\n\n{error}": (
        "An error occurred during analysis. See logs/trim2sort.log for details.\n\n{error}"
    ),
    "分析已取消": "Analysis cancelled",
    "分析已由使用者取消": "Analysis was cancelled by the user",
    "分析已取消。輸出資料夾內是未完成的中間檔, 請勿使用。": (
        "Analysis cancelled. The output folder contains unfinished intermediate files. "
        "Do not use them."
    ),
    # 樣本配對
    "資料夾內沒有序列檔 (支援的副檔名: {suffixes})。": (
        "No sequence files in the folder (supported extensions: {suffixes})."
    ),
    "{name}: 檔名中找不到 R1 / R2 (或結尾的 _1 / _2)": (
        "{name}: no R1 / R2 (or trailing _1 / _2) found in the file name"
    ),
    "{name}: 與 {other} 重複": "{name}: duplicates {other}",
    "{name}: 找不到對應的 {missing} 檔": "{name}: matching {missing} file not found",
    "{name}: R1 / R2 標記之前沒有樣本名稱": "{name}: no sample name before the R1 / R2 marker",
    "有多組檔案的樣本名稱都是「{name}」, 輸出會互相覆蓋": (
        'Several file sets have the sample name "{name}"; their outputs would overwrite each other'
    ),
    "以下檔案無法配成 R1 / R2, 請修正檔名或移出樣本資料夾後再分析:\n\n{problems}": (
        "These files cannot be paired as R1 / R2. "
        "Fix the file names or move them out of the samples folder, then analyze again:\n\n"
        "{problems}"
    ),
    "\n… 另有 {extra} 個": "\n… and {extra} more",
    "以下檔案或資料夾刪不掉, 請關閉正在使用它們的程式 (例如 Excel) 後再試:\n\n{files}": (
        "These files or folders could not be deleted. "
        "Close any program using them (such as Excel) and try again:\n\n{files}"
    ),
    # 分析流程
    "修剪 Primers": "Trimming primers",
    "合併配對序列": "Merging read pairs",
    "品質控制": "Quality control",
    "過濾長度": "Length filtering",
    "序列去重": "Dereplication",
    "建立 ZOTU": "Building ZOTUs",
    "建立 OTU 表格": "Building OTU table",
    "BLAST 比對": "BLAST search",
    "整理結果": "Compiling results",
    "開始 NGS 分析 (共 {count} 個樣本)": "Starting NGS analysis ({count} samples)",
    "NGS 分析流程結束": "NGS analysis workflow finished",
    "步驟 {number}/{total}: {label} (共 {count} 個樣本)": (
        "Step {number}/{total}: {label} ({count} samples)"
    ),
    "步驟 {number}/{total} {label}: {name}": "Step {number}/{total} {label}: {name}",
    "步驟 {number}/{total}: {label} 耗時 {elapsed:.1f} 秒": (
        "Step {number}/{total}: {label} took {elapsed:.1f} s"
    ),
    "{name}: 步驟「{label}」失敗": '{name}: step "{label}" failed',
    "步驟「{label}」: {error}": 'Step "{label}": {error}',
    "修剪後沒有任何 read: 找不到引子, 請確認引子設定與樣本是否相符": (
        "No reads left after trimming: primers were not found. "
        "Check that the primer settings match the sample"
    ),
    "無法讀取 cutadapt 報告, 未取得丟棄數量: {path} ({error})": (
        "Cannot read the cutadapt report, discarded counts unavailable: {path} ({error})"
    ),
    "{sample} cutadapt: 輸入 {total} 對, 保留 {kept} 對; 丟棄 {too_short} 對 (修剪後長度為 0), {untrimmed} 對 (找不到 primer)": (
        "{sample} cutadapt: {total} pairs in, {kept} kept; "
        "discarded {too_short} (length 0 after trimming), {untrimmed} (primer not found)"
    ),
    "沒有任何 read 對合併成功": "No read pairs were merged",
    "品質截尾後沒有任何序列": "No sequences left after quality truncation",
    "沒有任何序列的長度達到 {length} bp": "No sequence reaches a length of {length} bp",
    "去重後沒有任何序列": "No sequences left after dereplication",
    "沒有任何 ZOTU: 沒有序列重複出現達 {minsize} 次 (讀數太少)": (
        "No ZOTUs: no sequence occurs at least {minsize} times (too few reads)"
    ),
    "去除嵌合體後沒有任何 ZOTU": "No ZOTUs left after chimera removal",
    "沒有任何 read 對應到 ZOTU": "No reads map to a ZOTU",
    "已輸出結果: {name}": "Result written: {name}",
    # 開始前的檢查 (prepare_ngs_run / prepare_sanger_run)
    "樣本資料夾不存在, 請重新選擇: {path}": "The samples folder does not exist. Select it again: {path}",
    "輸出資料夾不存在, 請重新選擇: {path}": "The output folder does not exist. Select it again: {path}",
    "輸出資料夾不可用": "Output folder not usable",
    (
        "輸出資料夾與樣本資料夾相同, 或樣本位於會被清除的子資料夾內。"
        "分析開始時會清除輸出資料夾內的流程子資料夾, 請改選其他輸出資料夾: {path}"
    ): (
        "The output folder is the same as the samples folder, or the samples are inside a "
        "subfolder that would be cleared. The pipeline subfolders in the output folder are "
        "cleared when the analysis starts. Select a different output folder: {path}"
    ),
    "輸出資料夾不可與樣本資料夾相同, 請改選其他資料夾: {path}": (
        "The output folder cannot be the same as the samples folder. Select a different "
        "folder: {path}"
    ),
    "無法讀取樣本資料夾": "Cannot read the samples folder",
    "請先選擇資料庫。": "Select a database first.",
    "未選擇資料庫": "No database selected",
    "無法開始分析": "Cannot start analysis",
    # Sanger 步驟名稱
    "讀取 ab1 檔": "Reading ab1 files",
    "修剪 primer 與低品質端": "Trimming primers and low-quality ends",
    # 對照表工具
    "讀不到對照表的產生日期: {path} ({error})": (
        "Cannot read the generation date of the reference table: {path} ({error})"
    ),
    "無法建立補充表 {path}: {error}": "Cannot create the supplement table {path}: {error}",
}
