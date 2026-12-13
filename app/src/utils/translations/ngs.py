"""英文翻譯: src/ngs.py、src/primers.py"""

NGS: dict[str, str] = {
    # 樣本狀態與總結
    "完成": "Done",
    "沒有結果": "No result",
    "失敗": "Failed",
    "共 {total} 個樣本：{breakdown}": "{total} samples: {breakdown}",
    "● {sample} {status}: {detail}": "● {sample} {status}: {detail}",
    "結果位於：{path}": "Results are in: {path}",
    "失敗的詳細原因請看 app/logs/trim2sort.log": "See app/logs/trim2sort.log for details on the failures",
    # 設定驗證
    "品質門檻": "Quality threshold",
    "長度門檻": "Length threshold",
    "{label} 不可空白": "{label} cannot be empty",
    "正向 Primer": "Forward primer",
    "反向 Primer": "Reverse primer",
    "{label} 含有非 IUPAC 鹼基代碼：{chars}": "{label} has non-IUPAC base codes: {chars}",
    "{label}須為整數（目前：{entered}）": "{label} must be a whole number (entered: {entered})",
    "{label} 不可為負數：{value}": "{label} cannot be negative: {value}",
    # Primer 組合 (src/primers.py) 與 versions.txt
    "正向 Primer（5'→3'）": "Forward primer (5'→3')",
    "反向 Primer（5'→3'）": "Reverse primer (5'→3')",
    "自訂（未儲存）": "Custom (unsaved)",
    "名稱不可空白": "The name cannot be empty",
    "名稱不可含換行等控制字元": "The name cannot contain line breaks or other control characters",
    "名稱最多 {limit} 個字": "The name can have at most {limit} characters",
    "第 {n} 筆": "Entry {n}",
    "「{name}」": '"{name}"',
    "{entry}：{reason}": "{entry}: {reason}",
    "讀不到檔案：{error}": "Cannot read the file: {error}",
    "不是有效的 JSON：{error}": "Not valid JSON: {error}",
    "內容不是 JSON 物件": "The content is not a JSON object",
    "缺少格式版本（version）": "The format version (version) is missing",
    "格式版本是 {version!r}，這個程式只認得 {expected}": (
        "The format version is {version!r}; this program only reads {expected}"
    ),
    "缺少 primer_sets 清單": "The primer_sets list is missing",
    "整個檔案無法使用：{reason}": "The whole file cannot be used: {reason}",
    "不是 JSON 物件": "Not a JSON object",
    "缺少欄位或不是文字：{fields}": "Missing or non-text fields: {fields}",
    "與內建組合同名": "Same name as a built-in set",
    "名稱與前面的組合重複": "Same name as an earlier set",
    "自訂 Primer 檔 {path} 有一筆沒有載入：{problem}": (
        "An entry in the custom primer file {path} was not loaded: {problem}"
    ),
    "自訂 Primer 檔 {path} 無法使用，沒有載入任何組合：{reason}": (
        "The custom primer file {path} cannot be used; no sets were loaded: {reason}"
    ),
    "自訂 Primer 檔有問題，改寫前已備份：{path}": (
        "The custom primer file had problems; it was backed up before rewriting: {path}"
    ),
    "已儲存自訂 Primer 組合（{count} 組）：{path}": "Saved custom primer sets ({count}): {path}",
    # NGS 設定對話框
    "NGS 設定": "NGS Settings",
    "選擇中文名對照表": "Select the Chinese name table",
    "Excel 檔案": "Excel files",
    "所有檔案": "All files",
    # 分析頁
    "找到 {count} 個樣本": "Found {count} samples",
    "，另有 {extra} 個問題": ", plus {extra} more problems",
    "無法讀取樣本資料夾：{error}": "Cannot read the samples folder: {error}",
    # 開始 / 取消 / 結束分析
    "資料夾不存在": "Folder not found",
    "樣本檔案無法配對": "Sample files cannot be paired",
    "工具檢查失敗": "Tool check failed",
    "在 BLAST 資料庫資料夾中找不到 {name}：\n{directory}\n請重新選擇資料庫。": "{name} was not found in the BLAST database folder:\n{directory}\nPlease select a database again.",
    "找不到 BLAST 資料庫": "BLAST database not found",
    "輸出資料夾有檔案被占用": "files in the output folder are in use",
    "樣本數": "Number of samples",
    "Identity 門檻（%）": "Identity threshold (%)",
    "資料庫": "Database",
    "中文名對照表（ref）": "Chinese name table (ref)",
    "未設定": "Not set",
    # 樣本配對
    "資料夾內沒有序列檔（支援的副檔名：{suffixes}）。": (
        "No sequence files in the folder (supported extensions: {suffixes})."
    ),
    "{name}：檔名中找不到 R1／R2（或結尾的 _1／_2）": (
        "{name}: no R1 / R2 (or trailing _1 / _2) found in the file name"
    ),
    "{name}：與 {other} 重複": "{name}: duplicates {other}",
    "{name}：找不到對應的 {missing} 檔": "{name}: matching {missing} file not found",
    "{name}：R1／R2 標記之前沒有樣本名稱": "{name}: no sample name before the R1 / R2 marker",
    "有多組檔案的樣本名稱都是「{name}」，輸出會互相覆蓋": (
        'Several file sets have the sample name "{name}"; their outputs would overwrite each other'
    ),
    "以下檔案無法配成 R1／R2，請修正檔名或移出樣本資料夾後再分析：\n\n{problems}": (
        "These files cannot be paired as R1 / R2. "
        "Fix the file names or move them out of the samples folder, then analyze again:\n\n"
        "{problems}"
    ),
    "\n… 另有 {extra} 個": "\n… and {extra} more",
    "以下檔案無法刪除，請先關閉使用中的程式（如 Excel）再試：\n\n{files}": (
        "These files are in use and cannot be deleted. "
        "Close the program using them (such as Excel) and try again:\n\n{files}"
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
    "開始 NGS 分析（共 {count} 個樣本）": "Starting NGS analysis ({count} samples)",
    "NGS 分析流程結束": "NGS analysis workflow finished",
    "步驟 {number}/{total}：{label}（共 {count} 個樣本）": (
        "Step {number}/{total}: {label} ({count} samples)"
    ),
    "步驟 {number}/{total} {label}：{name}": "Step {number}/{total} {label}: {name}",
    "步驟 {number}/{total}：{label} 耗時 {elapsed:.1f} 秒": (
        "Step {number}/{total}: {label} took {elapsed:.1f} s"
    ),
    "{name}：步驟「{label}」失敗": '{name}: step "{label}" failed',
    "步驟「{label}」：{error}": 'Step "{label}": {error}',
    "修剪後沒有 read：找不到 Primer": "No reads after trimming: primer not found",
    "無法從 cutadapt 報告檢查 Primer 方向：{path} ({error})": (
        "Cannot check the primer orientation from the cutadapt report: {path} ({error})"
    ),
    "反向 Primer 在 R2 開頭幾乎找不到（{reverse}／{forward} 對）：可能填成了反向互補，請照訂購或文獻上的 5'→3' 序列填": (
        "The reverse primer was almost never found at the start of R2 ({reverse}/{forward} pairs): "
        "it may have been entered as its reverse complement. Enter it 5'→3', as ordered or published"
    ),
    "無法讀取 cutadapt 報告，未取得丟棄數量：{path} ({error})": (
        "Cannot read the cutadapt report, discarded counts unavailable: {path} ({error})"
    ),
    "{sample} cutadapt：輸入 {total} 對，保留 {kept} 對；丟棄 {too_short} 對（修剪後長度為 0），{untrimmed} 對（找不到 primer）": (
        "{sample} cutadapt: {total} pairs in, {kept} kept; "
        "discarded {too_short} (length 0 after trimming), {untrimmed} (primer not found)"
    ),
    "沒有任何 read 對合併成功": "No read pairs were merged",
    "品質截尾後沒有任何序列": "No sequences left after quality truncation",
    "沒有任何序列的長度達到 {length} bp": "No sequence reaches a length of {length} bp",
    "去重後沒有任何序列": "No sequences left after dereplication",
    "沒有任何 ZOTU：沒有序列重複出現達 {minsize} 次（讀數太少）": (
        "No ZOTUs: no sequence occurs at least {minsize} times (too few reads)"
    ),
    "去除嵌合體後沒有任何 ZOTU": "No ZOTUs left after chimera removal",
    "沒有任何 read 對應到 ZOTU": "No reads map to a ZOTU",
    "已輸出結果：{name}": "Result written: {name}",
    # 開始前的檢查 (prepare_ngs_run / prepare_sanger_run)
    "樣本資料夾不存在，請重新選擇：{path}": "The samples folder does not exist. Select it again: {path}",
    "輸出資料夾不存在，請重新選擇：{path}": "The output folder does not exist. Select it again: {path}",
    "輸出資料夾不可用": "Output folder not usable",
    (
        "輸出資料夾不可用，請改選其他資料夾\n"
        "輸出資料夾與樣本資料夾相同，或樣本位於會被清除的子資料夾內。"
        "分析開始時會清除輸出資料夾內的步驟資料夾（A 到 I）：{path}"
    ): (
        "Output folder not usable. Pick another one\n"
        "The output folder is the same as the samples folder, or the samples are inside a "
        "subfolder that would be cleared. The step folders (A to I) in the output folder are "
        "cleared when the analysis starts: {path}"
    ),
    "輸出資料夾不可與樣本資料夾相同，請改選其他資料夾：{path}": (
        "The output folder cannot be the same as the samples folder. Select a different "
        "folder: {path}"
    ),
    "無法讀取樣本資料夾": "Cannot read the samples folder",
    "無法開始分析": "Cannot start analysis",
    # Sanger 步驟名稱
    "讀取 ab1 檔": "Reading ab1 files",
    "修剪 primer 與低品質端": "Trimming primers and low-quality ends",
    # 對照表工具
    "讀不到對照表的產生日期：{path} ({error})": (
        "Cannot read the generation date of the Chinese name table: {path} ({error})"
    ),
    "無法建立補充表 {path}：{error}": "Cannot create the supplement table {path}: {error}",
    # BLAST 資料庫預讀
    "預讀略過 {name}：{error}": "Skipped {name} while preloading: {error}",
    "預讀失敗 {name}：{error}": "Failed to preload {name}: {error}",
    # run.json (src/run_config.py) 與載入 (ui/ngs_page.py)
    "已寫入設定紀錄：{path}": "Wrote the run settings: {path}",
    "無法寫入設定紀錄": "Cannot write the run settings",
    "無法寫入 run.json：{error}": "Cannot write run.json: {error}",
    "缺少欄位：{field}": "Missing field: {field}",
    "欄位的內容不對：{field}": "Invalid value in field: {field}",
    "檔案格式版本 {version} 比這個程式認得的 {expected} 新，請更新程式": "File format version {version} is newer than the {expected} this program supports. Please update the program",
    "檔案格式版本不對：{version}": "Invalid file format version: {version}",
    "不是 NGS 分析的設定（分析類型：{kind}）": "Not NGS analysis settings (analysis type: {kind})",
    "Primer 序列不能用：{reason}": "Unusable primer sequence: {reason}",
    "少了 {count} 個（{names}）": "{count} missing ({names})",
    "多了 {count} 個（{names}）": "{count} extra ({names})",
    "檔名不同 {count} 個（{names}）": "{count} with different file names ({names})",
    "載入": "Load",
    "載入設定：把 run.json 記下的設定填回頁面，不會開始分析": "Load settings: fill the page with the settings saved in run.json. This does not start the analysis",
    "{item}：{value}": "{item}: {value}",
    "有 run.json（上次的設定紀錄）": "run.json found (settings of the last run)",
    "請重新選擇": "Choose again",
    "無法載入 {path}：{error}": "Cannot load {path}: {error}",
    "無法載入 run.json：{reason}": "Cannot load run.json: {reason}",
    "已載入 {time} 的設定": "Loaded the settings from {time}",
    "已載入 {time} 的設定，{count} 項沒有套用": "Loaded the settings from {time}; {count} not applied",
    "{text}（逐項見輸出資料夾列的「詳細」）": '{text} (see "Details" on the output folder row)',
    "載入設定：{problem}": "Loading settings: {problem}",
    "資料庫資料夾不存在：{path}": "BLAST database folder does not exist: {path}",
    "找不到資料庫 {name}，請重新選擇": "Database {name} not found. Please choose again",
    "樣本資料夾不存在：{path}": "Sample folder does not exist: {path}",
    "樣本資料夾無法配對，沒有核對樣本清單": "The sample folder cannot be paired, so the sample list was not checked",
    "樣本與當時不同：{diff}": "Samples differ from that run: {diff}",
    "已填入；樣本名稱與檔名和當時相同": "Filled in; sample names and file names match that run",
    "Primer 組合「{name}」不在清單裡，已用檔案裡的序列當成未儲存的自訂組合": 'Primer set "{name}" is not in the list. Using the file\'s sequences (unsaved custom set)',
    "Primer 組合「{name}」名稱相同但序列不同，已用檔案裡的序列當成未儲存的自訂組合": 'Primer set "{name}" has different sequences. Using the file\'s (unsaved custom set)',
    "工具路徑": "Tool paths",
    "不認得的工具 {name}，沒有套用": "Unknown tool {name}, not applied",
    "工具 {name} 的路徑不存在：{path}，沒有套用": "Path of tool {name} does not exist: {path}. Not applied",
    "手動指定 {count} 個": "{count} set manually",
    "當時沒有使用對照表，目前仍使用 {name}": "That run used no reference table; {name} is still in use",
    "當時沒有使用，目前也沒有": "That run used none, and none is in use now",
    "改用 {name}": "Switched to {name}",
    "對照表不存在：{path}，仍使用 {name}": "Reference table does not exist: {path}. {name} is still in use",
    "（無）": "(none)",
}
