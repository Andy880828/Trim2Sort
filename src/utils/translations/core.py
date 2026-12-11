"""英文翻譯: src/utils/tools.py、其他 utils 模組、dependencies/tools.toml 的 install_hint、scripts/make_blastndb_helper.py"""

CORE: dict[str, str] = {
    # --- dependencies/tools.toml 的 install_hint (key 必須與 toml 的文字一字不差) ---
    "cutadapt 由 uv 安裝, 請在專案資料夾執行 uv sync (或重新執行 .bat)。": (
        "cutadapt is installed by uv. Run uv sync in the project folder (or run the .bat again)."
    ),
    "vsearch 會自動下載到 dependencies/; 也可用環境變數 TRIM2SORT_VSEARCH 指定自備的執行檔。": (
        "vsearch is downloaded to dependencies/ automatically; "
        "you can also point the TRIM2SORT_VSEARCH environment variable at your own executable."
    ),
    "BLAST+ 會自動下載到 dependencies/; 也可用環境變數 TRIM2SORT_BLASTN 指定自備的執行檔。": (
        "BLAST+ is downloaded to dependencies/ automatically; "
        "you can also point the TRIM2SORT_BLASTN environment variable at your own executable."
    ),
    "BLAST+ 會自動下載到 dependencies/; 也可用環境變數 TRIM2SORT_MAKEBLASTDB 指定自備的執行檔。": (
        "BLAST+ is downloaded to dependencies/ automatically; "
        "you can also point the TRIM2SORT_MAKEBLASTDB environment variable at your own executable."
    ),
    # --- src/utils/tools.py ---
    "缺少": "missing",
    "雜湊與 tools.toml 不符": "hash does not match tools.toml",
    # 原文不含中文的標記字串: 補上對照只是避免英文模式每次記「缺翻譯」警告
    "dependencies/": "dependencies/",
    "commit: {commit}": "commit: {commit}",
    "branch: {branch}": "branch: {branch}",
    "GUI 指定": "set in the GUI",
    "環境變數": "environment variable",
    "Python 虛擬環境": "Python virtual environment",
    "系統 PATH": "system PATH",
    "以下工具無法使用, 請先排除後再執行分析:": (
        "The following tools are unavailable. Please fix them before running the analysis:"
    ),
    "可下載的工具請重新執行「execute(開啟請按我).bat」, 或在專案資料夾執行:": (
        "To download missing tools, run the launcher .bat file in the project folder again, "
        "or run this in the project folder:"
    ),
    "開始下載: {url}": "Downloading: {url}",
    "下載完成且 sha256 相符 ({size} MB)": "Download complete and sha256 matches ({size} MB)",
    "{name} {version} 安裝完成": "{name} {version} installed",
    "目前執行的不是最新版本 (落後 {count} 個更新, 目前版本 {label})。": (
        "This is not the latest version ({count} updates behind, current version {label})."
    ),
    "自動更新 (git pull) 沒有成功, 新版的修正尚未生效。": (
        "The automatic update (git pull) did not succeed, so the latest fixes are not active yet."
    ),
    "查不到": "unknown",
    "版本: {label}": "Version: {label}",
    "落後遠端的更新數: {count}": "Updates behind remote: {count}",
    "本機修改的檔案: {files}": "Locally modified files: {files}",
    "作業系統: {os}": "Operating system: {os}",
    "[工具]": "[Tools]",
    "log 檔: {path}": "Log file: {path}",
    "記錄時間: {time}": "Recorded at: {time}",
    "已寫入版本記錄: {path}": "Version record written: {path}",
    "工具全部就緒 ({count} 個)": "All tools are ready ({count})",
    "版本號查不到": "version unknown",
    "tools.toml 沒有定義工具: {name}": "tools.toml does not define tool: {name}",
    "找不到 {name}。{hint}": "{name} not found.{hint}",
    "{name} 執行失敗 (結束碼 {code}): {command}\n輸出: {output}": (
        "{name} failed (exit code {code}): {command}\nOutput: {output}"
    ),
    "{name} 的版本輸出無法辨識: {command}\n輸出: {output}": (
        "Could not parse the version output of {name}: {command}\nOutput: {output}"
    ),
    "連線中斷: 只收到 {received}/{total} bytes": (
        "Connection interrupted: received only {received}/{total} bytes"
    ),
    "拒絕下載非 https 網址: {url}": "Refusing to download from a non-https URL: {url}",
    (
        "下載失敗 (已嘗試 {attempt} 次): {url}\n原始錯誤: {error}\n"
        "已下載的部分會保留, 下次執行時接續。"
        "請確認這台電腦連得到上述網址 (防火牆 / Proxy), 或改用環境變數指定已安裝的執行檔。"
    ): (
        "Download failed (tried {attempt} times): {url}\nOriginal error: {error}\n"
        "The partial download is kept and will resume next time. "
        "Make sure this computer can reach the URL above (firewall / proxy), "
        "or point the environment variable at an already installed executable."
    ),
    (
        "下載檔 sha256 不符, 已刪除: {url}\n預期: {expected}\n實際: {actual}\n"
        "可能是下載不完整、來源檔案被更換, 或 tools.toml 的雜湊需要更新。"
    ): (
        "Downloaded file sha256 mismatch, deleted: {url}\nExpected: {expected}\nActual: {actual}\n"
        "The download may be incomplete, the source file may have been replaced, "
        "or the hash in tools.toml may need updating."
    ),
    "{label} 解出的檔案 sha256 不符: {name}\n預期: {expected}\n實際: {actual}": (
        "sha256 mismatch for the file extracted from {label}: {name}\n"
        "Expected: {expected}\nActual: {actual}"
    ),
    "tools.toml: dest 不可指到 dependencies/ 之外: {dest}": (
        "tools.toml: dest must stay inside dependencies/: {dest}"
    ),
    "{name} {version}: {dest} {reason}, 準備下載": (
        "{name} {version}: {dest} {reason}, preparing to download"
    ),
    "以下檔案有本機修改, 這通常就是更新被擋下的原因:": (
        "These files have local changes, which is usually why the update was blocked:"
    ),
    "請先還原或另存這些修改, 再重新執行 .bat。": (
        "Please revert or save these changes elsewhere, then run the .bat again."
    ),
    "請確認網路連線後重新執行 .bat, 並留意視窗中 git 的錯誤訊息。": (
        "Check your network connection and run the .bat again, "
        "and watch for git error messages in the window."
    ),
    "找不到": "not found",
    "    來源: {origin}": "    Source: {origin}",
    "    路徑: {path}": "    Path: {path}",
    "[分析參數]": "[Analysis parameters]",
    "Trim2Sort 外部工具下載與檢查": "Trim2Sort external tool download and check",
    "只檢查, 不下載": "Check only, do not download",
    "{count} 個工具無法使用: {names}": "{count} tool(s) unavailable: {names}",
    "commit 查不到": "commit unknown",
    "本機有修改": "locally modified",
    "落後 {count} 個更新": "{count} updates behind",
    "tools.toml: packages.{name}.url 必須是 https 網址: {url}": (
        "tools.toml: packages.{name}.url must be an https URL: {url}"
    ),
    "tools.toml: packages.{name}.format 不支援: {format}": (
        "tools.toml: packages.{name}.format is not supported: {format}"
    ),
    "tools.toml: packages.{name}.files 不可為空": "tools.toml: packages.{name}.files must not be empty",
    (
        "工具清單無法讀取或內容有誤: {path}\n原始錯誤: {error}\n"
        "請還原這個檔案 (例如 git checkout -- dependencies/tools.toml) 後重新開啟程式。"
    ): (
        "The tool list cannot be read or is invalid: {path}\nOriginal error: {error}\n"
        "Restore this file (e.g. git checkout -- dependencies/tools.toml) and restart the program."
    ),
    "指定的 {name} 路徑不存在: {path}": "The specified path for {name} does not exist: {path}",
    "自動偵測 {name} 失敗: {error}": "Auto-detecting {name} failed: {error}",
    "{name} 沒有回應 (超過 {seconds} 秒): {command}": (
        "{name} did not respond (over {seconds} seconds): {command}"
    ),
    "{name} 無法執行: {path}\n原始錯誤: {error}": (
        "{name} cannot be executed: {path}\nOriginal error: {error}"
    ),
    "工具檢查通過: {name} {version} | {origin} | {path}": (
        "Tool check passed: {name} {version} | {origin} | {path}"
    ),
    "工具檢查失敗: {name} | {problem}": "Tool check failed: {name} | {problem}",
    "{name} 未通過檢查, 不可用於分析: {problem}": (
        "{name} did not pass the check and cannot be used for analysis: {problem}"
    ),
    "無法寫入 {path} (檔案可能正在執行中, 請關閉 Trim2Sort 後重試)\n原始錯誤: {error}": (
        "Cannot write {path} (the file may be in use; close Trim2Sort and try again)\n"
        "Original error: {error}"
    ),
    "{dest} 與 tools.toml 不符, 將以清單版本取代; 原檔已備份為 {backup}": (
        "{dest} does not match tools.toml and will be replaced with the listed version; "
        "the original was backed up as {backup}"
    ),
    "{name}: 已由環境變數指定, 略過下載": (
        "{name}: set through an environment variable, skipping download"
    ),
    "讀不到 pyproject.toml 的版本號: {error}": "Could not read the version from pyproject.toml: {error}",
    "    問題: {problem}": "    Problem: {problem}",
    "tools.toml: tools.{name}.package 指向不存在的套件: {package}": (
        "tools.toml: tools.{name}.package points to a package that does not exist: {package}"
    ),
    "tools.toml: tools.{name}.path ({path}) 不在 packages.{package}.files 內": (
        "tools.toml: tools.{name}.path ({path}) is not in packages.{package}.files"
    ),
    "環境變數 {env} 指定的 {name} 不存在: {value}\n請修正或移除這個環境變數。": (
        "{name} specified by environment variable {env} does not exist: {value}\n"
        "Fix or remove this environment variable."
    ),
    "下載中斷 (第 {attempt}/{attempts} 次, 已收到 {size} MB): {error}": (
        "Download interrupted (attempt {attempt}/{attempts}, {size} MB received): {error}"
    ),
    "{name} 封存檔內找不到: {member}": "{name}: not found in the archive: {member}",
    "{name} 準備失敗: {error}": "{name} setup failed: {error}",
    "{name} 安裝失敗": "{name} installation failed",
    "{name}: 安裝失敗 ({error})": "{name}: installation failed ({error})",
    "查不到 (非 git 倉庫或未安裝 git)": "unknown (not a git repository or git is not installed)",
    "無": "none",
    "(無輸出)": "(no output)",
    "下載進度: {percent:.0%} ({received:.1f}/{total:.1f} MB)": (
        "Download progress: {percent:.0%} ({received:.1f}/{total:.1f} MB)"
    ),
    "未取得版本": "version not obtained",
    "{name} 封存檔內的 {member} 不是檔案": "{member} in the {name} archive is not a file",
    # --- src/utils/excel_utils.py ---
    "中文名對照表有 {count} 筆重複的 Scientific_name, 只採用各自的第一筆": (
        "The Chinese-name reference table has {count} duplicated Scientific_name entries; "
        "only the first of each is used"
    ),
    "沒有設定中文名對照表 (ref), 這次不會產生含中文名的版本": (
        "No Chinese-name reference table (ref) is set; "
        "the version with Chinese names will not be produced this time"
    ),
    "讀取中文名對照表失敗: {path}": "Failed to read the Chinese-name reference table: {path}",
    "中文名對照表沒有 Scientific_name 欄位, 這次不會產生含中文名的版本: {path}": (
        "The Chinese-name reference table has no Scientific_name column; "
        "the version with Chinese names will not be produced this time: {path}"
    ),
    "中文名對照表讀取失敗, 這次不會產生含中文名的版本: {path} ({error})": (
        "Failed to read the Chinese-name reference table; "
        "the version with Chinese names will not be produced this time: {path} ({error})"
    ),
    # --- src/utils/path_utils.py ---
    "未找到任何 ref 檔案": "No ref file found",
    "找到最新的 ref 檔案: {path}": "Found the latest ref file: {path}",
    # --- src/utils/sequence_utils.py ---
    "序列含有無法辨識的字元 {chars!r}: {seq}": "Sequence contains unrecognized characters {chars!r}: {seq}",
    # --- src/utils/subprocess_utils.py ---
    "{tool} 執行失敗 (結束碼 {code}): {reason}": "{tool} failed (exit code {code}): {reason}",
    "沒有輸出任何訊息": "no output",
    "命令執行失敗: {command}": "Command failed: {command}",
    "執行命令時發生未預期錯誤: {error}": "Unexpected error while running the command: {error}",
    "錯誤訊息: {message}": "Error message: {message}",
    # --- scripts/make_blastndb_helper.py ---
    "解壓縮 tar.gz 檔案: {source} -> {target}": "Extracting tar.gz file: {source} -> {target}",
    "第一層解壓縮完成, 檔案已解壓到: {path}": "First-level extraction complete, extracted to: {path}",
    "解壓縮完成, 檔案已解壓到: {path}": "Extraction complete, extracted to: {path}",
    "讀取 accession2taxid 並篩出 {count} 個 accession: {path}": (
        "Reading accession2taxid and selecting {count} accessions: {path}"
    ),
    "共讀取 {lines} 行, 查到 {found} / {wanted} 個 accession 的 taxid": (
        "Read {lines} lines; found taxid for {found} / {wanted} accessions"
    ),
    "資料庫名稱 (title)": "Database name (title)",
    "開始建置 BLAST 核酸資料庫": "Starting to build the BLAST nucleotide database",
    "=== 步驟 0: 檢查 FASTA 標頭 ===": "=== Step 0: Checking FASTA headers ===",
    "FASTA 共 {count} 條序列": "The FASTA has {count} sequences",
    "發現嵌套的 tar.gz 檔案, 進行第二層解壓縮": "Found a nested tar.gz file, extracting the second level",
    "資料庫建置成功, 找到 .ndb 和 .ntf 檔案": "Database built successfully, found .ndb and .ntf files",
    "資料庫建置失敗, 缺少必要檔案: .ndb={has_ndb}, .ntf={has_ntf}": (
        "Database build failed, required files are missing: .ndb={has_ndb}, .ntf={has_ntf}"
    ),
    "查不到 taxid": "taxid not found",
    "建置含 taxid 的 BLAST 核酸資料庫": "Build a BLAST nucleotide database with taxids",
    "序列 FASTA 檔案路徑": "Sequence FASTA file path",
    "nucl_gb.accession2taxid.gz 路徑 (或所在資料夾)": (
        "Path of nucl_gb.accession2taxid.gz (or its folder)"
    ),
    "taxdb.tar.gz 路徑": "Path of taxdb.tar.gz",
    "資料庫名稱 (同時作為輸出檔名)": "Database name (also used as the output file name)",
    "輸出資料夾": "Output folder",
    "nucl_gb.accession2taxid.gz 路徑": "Path of nucl_gb.accession2taxid.gz",
    "accession2taxid_path 不存在: {path}": "accession2taxid_path does not exist: {path}",
    "sequence_fasta_path 不存在: {path}": "sequence_fasta_path does not exist: {path}",
    "taxdb_path 不存在: {path}": "taxdb_path does not exist: {path}",
    (
        "{count} 條序列的 ID 超過 {limit} 字元, makeblastdb -parse_seqids 會拒絕建庫。"
        "第一筆: {first}... 請先把標頭改成單一 accession 再建庫。"
    ): (
        "{count} sequence IDs are longer than {limit} characters, "
        "so makeblastdb -parse_seqids will refuse to build the database. "
        "First one: {first}... Change the headers to a single accession first."
    ),
    "{count} 條序列的標頭含多個 accession (以 ; 連接), 建庫時會改以其中一個 accession 為 ID": (
        "{count} sequence headers contain multiple accessions (joined by ;); "
        "one accession will be used as the ID when building the database"
    ),
    "=== 步驟 1: 解壓縮 taxdb ===": "=== Step 1: Extracting taxdb ===",
    "=== 步驟 2: 建立 taxid 對照表 ===": "=== Step 2: Building the taxid map ===",
    "=== 步驟 3: 建立資料庫 ===": "=== Step 3: Building the database ===",
    "執行命令: {command}": "Running command: {command}",
    "執行目錄: {path}": "Working directory: {path}",
    "資料庫建置命令執行完成": "Database build command finished",
    "=== 步驟 4: 確認建庫成功 ===": "=== Step 4: Verifying the database ===",
    "刪除臨時目錄": "Deleting the temporary folder",
    "已刪除臨時目錄: {path}": "Temporary folder deleted: {path}",
    "BLAST 核酸資料庫建置流程完成": "BLAST nucleotide database build finished",
    "第二層解壓縮完成: {path}": "Second-level extraction complete: {path}",
    "taxdb.bti 格式不符, 清單中不會有物種名: {path}": (
        "taxdb.bti format mismatch, the list will have no species names: {path}"
    ),
    "讀取 taxdb 失敗, 清單中不會有物種名: {error}": (
        "Failed to read taxdb, the list will have no species names: {error}"
    ),
    "資料庫中的 ID": "ID in the database",
    "BLAST 會報出的物種": "Species BLAST will report",
    "不同物種數": "Number of distinct species",
    "所有 accession": "All accessions",
    "各 accession 的物種": "Species of each accession",
    "找不到 nucl_gb.accession2taxid.gz: {path}": "nucl_gb.accession2taxid.gz not found: {path}",
    ("{count} 條序列的 ID 在 accession2taxid 中查不到 taxid (物種名會是 N/A), 清單見 {path}"): (
        "{count} sequence IDs have no taxid in accession2taxid (species name will be N/A); "
        "see the list at {path}"
    ),
    "=== 步驟 2b: 整理多重 accession 標頭 ===": "=== Step 2b: Normalizing multi-accession headers ===",
    (
        "已改寫 {normalized} 條標頭: 其中 {not_first} 條的第一個 accession 不能用 "
        "(沒有 taxid 或已被使用) 而改用後面的, {unmapped} 條所有 accession 都查不到 taxid "
        "(物種名會是 N/A)"
    ): (
        "Rewrote {normalized} headers: {not_first} of them could not use the first accession "
        "(no taxid or already in use) and used a later one; "
        "{unmapped} have no taxid for any accession (species name will be N/A)"
    ),
    "資料庫建置失敗, 保留臨時目錄以供檢查": (
        "Database build failed, keeping the temporary folder for inspection"
    ),
    "建庫過程中發生錯誤": "An error occurred while building the database",
    "標頭 {header} 的所有 accession 都已被其他序列使用, 無法挑出代表 ID": (
        "All accessions in header {header} are already used by other sequences; "
        "cannot pick a representative ID"
    ),
    "查不到名稱": "name not found",
    "預期的檔案不存在: {path}": "Expected file does not exist: {path}",
    (
        "{count} 條序列對應到多個物種 (不同物種的序列完全相同), "
        "BLAST 只會報出其中一個; 清單見 {path}"
    ): (
        "{count} sequences map to multiple species (identical sequences from different species); "
        "BLAST will report only one of them; see the list at {path}"
    ),
}
