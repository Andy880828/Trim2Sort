"""英文翻譯: src/utils/tools.py、其他 utils 模組、dependencies/tools.toml 的 install_hint、scripts/make_blastndb_helper.py"""

CORE: dict[str, str] = {
    "TaiCOL 標為 invalid (可能是誤用名而不是真正的異名), 不採用": (
        "Marked invalid in TaiCOL (possibly a misapplied name rather than a true synonym); not used"
    ),
    "TaiCOL 標為 invalid 而不採用 (見 skipped.csv): {count}": (
        "Marked invalid in TaiCOL and not used (see skipped.csv): {count}"
    ),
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
    # --- scripts/update_ref.py ---
    "(整列)": "(whole row)",
    "學名正規化 (去頭尾空白、特殊空白換成一般空白、多重空白壓成一個)": (
        "Scientific name normalized (trimmed, special spaces turned into plain spaces, "
        "repeated spaces collapsed)"
    ),
    "正規化後與另一列的學名重複, 保留資訊較完整的一列, 這一列捨棄": (
        "Duplicate of another row after normalization; the more complete row is kept, this one is dropped"
    ),
    "正規化後與另一列的學名重複, 這一列資訊較完整而保留": (
        "Duplicate of another row after normalization; this row is more complete and is kept"
    ),
    "去除前後空白": "Leading/trailing whitespace removed",
    "舊表中文名空白, 採用 TaiCOL": "Old Chinese name was empty; TaiCOL value adopted",
    "舊表中文名含私用區壞字, 採用 TaiCOL": (
        "Old Chinese name contained private-use (broken) characters; TaiCOL value adopted"
    ),
    "TaiCOL 判定此學名是異名, 填入現行有效名": (
        "TaiCOL classifies this name as a synonym; current valid name filled in"
    ),
    "舊表有效名與 TaiCOL 不同, 採用 TaiCOL": "Old valid name differs from TaiCOL; TaiCOL adopted",
    "有效名與學名相同, 依舊表慣例留空": (
        "Valid name equals the scientific name; left empty following the old table's convention"
    ),
    "科與 TaiCOL 不同, 採用 TaiCOL": "Family differs from TaiCOL; TaiCOL adopted",
    "科中文名與 TaiCOL 不同, 採用 TaiCOL": "Family Chinese name differs from TaiCOL; TaiCOL adopted",
    "科已改為 TaiCOL 的科, 但 TaiCOL 沒有該科的中文名; 舊中文名屬於舊的科, 故清空": (
        "Family changed to TaiCOL's family but TaiCOL has no Chinese name for it; "
        "the old Chinese name belonged to the old family, so it was cleared"
    ),
    "新增: TaiCOL 的有效名, 舊表沒有": "Added: TaiCOL valid name missing from the old table",
    "新增: TaiCOL 的異名, 舊表沒有 (中文名取自其有效名)": (
        "Added: TaiCOL synonym missing from the old table (Chinese name taken from its valid name)"
    ),
    "同名異物: 此名稱同時是另一個有效名, 不新增異名列": (
        "Homonym: this name is also a valid name elsewhere; no synonym row added"
    ),
    "此異名在 TaiCOL 對到多個不同的有效名, 無法判定, 不新增也不更新": (
        "This synonym maps to several different valid names in TaiCOL; undecidable, not added or updated"
    ),
    "TaiCOL 有多個內容不同的同名有效名, 無法判定, 不新增也不更新": (
        "TaiCOL has several valid names with this name but different content; "
        "undecidable, not added or updated"
    ),
    "異名找不到對應的有效名列, 不新增": "No valid-name row found for this synonym; not added",
    "同一個屬名在 NCBI 對到多個科, 不收錄進 genus 表": (
        "This genus name maps to several families in NCBI; excluded from the genus sheet"
    ),
    "NCBI 的這個屬沒有 family 階層的祖先, 不收錄進 genus 表": (
        "This NCBI genus has no family-rank ancestor; excluded from the genus sheet"
    ),
    "TaiCOL 名錄": "TaiCOL checklist",
    "NCBI 分類": "NCBI taxonomy",
    "TaiCOL 名錄 v{version} ({released})": "TaiCOL checklist v{version} ({released})",
    "TaiCOL API ({dates} 取得)": "TaiCOL API (fetched {dates})",
    "舊表列數: {count}": "Rows in the old table: {count}",
    "輸出的舊表列 (全部保留, 正規化後重複者除外): {count}": (
        "Old-table rows in the output (all kept except normalized duplicates): {count}"
    ),
    "學名正規化後重複而捨棄的列: {count}": "Rows dropped as duplicates after normalization: {count}",
    "學名經過正規化的列: {count}": "Rows whose scientific name was normalized: {count}",
    "中文名與 TaiCOL 相同 (不動): {count}": "Chinese name same as TaiCOL (unchanged): {count}",
    "TaiCOL 查得到但沒有中文名 (中文名不動): {count}": (
        "Found in TaiCOL but without a Chinese name (name unchanged): {count}"
    ),
    "有效名與學名相同而清空: {count}": "Valid name cleared because it equals the scientific name: {count}",
    "更新科 (Family): {count}": "Family updated: {count}",
    "更新科中文名 (Family_cn): {count}": "Family_cn updated: {count}",
    "科已更新但查無科中文名而清空: {count}": (
        "Family updated but no family Chinese name available, so cleared: {count}"
    ),
    "科 / 科中文名 / 有效名去除前後空白: {count}": (
        "Family / Family_cn / Valid_name whitespace trimmed: {count}"
    ),
    "新增列 - TaiCOL 有效名: {count}": "Added rows - TaiCOL valid names: {count}",
    "新增列 - TaiCOL 異名: {count}": "Added rows - TaiCOL synonyms: {count}",
    "同名異物而未新增 (見 skipped.csv): {count}": "Homonyms not added (see skipped.csv): {count}",
    "無法判定而未新增 (見 skipped.csv): {count}": "Undecidable names not added (see skipped.csv): {count}",
    "舊表有、來源查無的列 (原樣保留): {count}": (
        "Old rows not found in the source (kept as they are): {count}"
    ),
    "舊表的列對到無法判定的名稱 (原樣保留): {count}": (
        "Old rows matching undecidable names (kept as they are): {count}"
    ),
    "新表物種列數: {count}": "Species rows in the new table: {count}",
    "新表有物種中文名的列: {count}": "Species rows with a Chinese name: {count}",
    "屬表列數: {count}": "Rows in the genus sheet: {count}",
    "屬表有科中文名的列: {count}": "Genus rows with a family Chinese name: {count}",
    "屬名對到多個科而不收錄: {count}": "Genus names excluded for mapping to several families: {count}",
    "屬沒有 family 階層而不收錄: {count}": "Genera excluded for lacking a family rank: {count}",
    "科中文名: 快取 {cached} 個, 需查詢 {todo} 個": (
        "Family Chinese names: {cached} cached, {todo} to query"
    ),
    "請求失敗: {url} ({error})": "Request failed: {url} ({error})",
    "無資料": "no data",
    "屬表有科中文名的比例: {ratio}": "Share of genus rows with a family Chinese name: {ratio}",
    "TaiCOL 名錄 v{version} (發布 {released}): 魚類 {rows} 列, 可查學名 {names} 個": (
        "TaiCOL checklist v{version} (released {released}): {rows} fish rows, {names} usable names"
    ),
    "讀取 NCBI taxdump (約需一分鐘)": "Reading the NCBI taxdump (takes about a minute)",
    "TaiCOL 名錄: v{version}, 發布 {released}": "TaiCOL checklist: v{version}, released {released}",
    "NCBI taxdump 日期: {date}": "NCBI taxdump date: {date}",
    "輸出: {path}": "Output: {path}",
    "續傳下載 {url} (已有 {size} 位元組)": "Resuming download of {url} ({size} bytes already present)",
    "下載 {url}": "Downloading {url}",
    "下載不完整: {url} 預期 {total} 位元組, 實際 {size}; 重跑會接著下載": (
        "Incomplete download: {url} expected {total} bytes, got {size}; rerun to resume"
    ),
    "使用快取 ({days} 天前取得): {path}": "Using cache (fetched {days} days ago): {path}",
    "快取已 {days} 天, 重新下載: {path}": "Cache is {days} days old, downloading again: {path}",
    "離線模式但沒有快取: {path}": "Offline mode but no cache: {path}",
    "離線模式但科中文名快取缺 {count} 個 (例: {name})": (
        "Offline mode but {count} family names are missing from the cache (e.g. {name})"
    ),
    "{count} 個科查詢失敗 (例: {name}); 已查的結果有保留, 重跑會接著查": (
        "{count} family lookups failed (e.g. {name}); finished results are kept, rerun to continue"
    ),
    "DwC-A 的 eml.xml 讀不到版本或發布日期: {path}": (
        "Cannot read the version or release date from eml.xml in the DwC-A: {path}"
    ),
    "學名": "Scientific name",
    "欄位": "Column",
    "舊值": "Old value",
    "新值": "New value",
    "原因": "Reason",
    "來源": "Source",
    "現行有效名": "Current valid name",
    "TaiCOL 中文名": "TaiCOL Chinese name",
    "差異類型": "Difference type",
    "備註": "Note",
    "項目": "Item",
    "名稱": "Name",
    "細節": "Detail",
    "舊表缺少欄位 {columns}: {path}": "The old table lacks columns {columns}: {path}",
    "由 TaiCOL 與 NCBI 更新中文名對照表 (不覆蓋舊檔, 另存新版)": (
        "Update the Chinese-name reference table from TaiCOL and NCBI (saved as a new file)"
    ),
    "舊對照表路徑 (預設: docs/ 中最新的 ref_*.xlsx)": (
        "Old reference table path (default: newest ref_*.xlsx in docs/)"
    ),
    "新對照表路徑 (預設: docs/ref_<今天日期>.xlsx)": (
        "New reference table path (default: docs/ref_<today>.xlsx)"
    ),
    "下載快取與報告的位置 (預設: logs/ref_update/)": (
        "Folder for download cache and reports (default: logs/ref_update/)"
    ),
    "只用快取, 不連網": "Use the cache only; no network",
    "找不到舊對照表: {path}": "Old reference table not found: {path}",
    "輸出與來源是同一個檔案 ({path}): 這份對照表就是今天產生的, 不需要再更新; 真的要重做請用 --output 指定另一個檔名": (
        "The output is the same file as the source ({path}): this table was generated today and needs no update; "
        "to rebuild it anyway, pass --output with another file name"
    ),
    "NCBI taxdump 找不到魚類分類群: {name}": "Fish taxon not found in the NCBI taxdump: {name}",
    "下載失敗: {url} 回應 {code}": "Download failed: {url} returned {code}",
    "下載失敗: {url} ({error})": "Download failed: {url} ({error})",
    "科名格式異常, 不送出請求: {name}": "Unusual family name; request not sent: {name}",
    "這次執行對 {host} 的請求已達上限 {limit}, 停止 (已查的結果有保留)": (
        "Cumulative requests to {host} reached the limit of {limit}; stopping (finished results are kept)"
    ),
    "科中文名進度: {done} / {total}": "Family names progress: {done} / {total}",
    "DwC-A 內容不符預期 (缺 taxon.txt 或 eml.xml): {path}": (
        "Unexpected DwC-A content (taxon.txt or eml.xml missing): {path}"
    ),
    "taxdump 缺少 nodes.dmp: {path}": "taxdump lacks nodes.dmp: {path}",
    "taxdump 缺少 names.dmp: {path}": "taxdump lacks names.dmp: {path}",
    "對 {host} 的請求: 本次 {run} 個 (累計 {total} 個)": (
        "Requests to {host}: {run} this run ({total} cumulative)"
    ),
    "對方拒絕請求, 已停止: {error}": "The server refused the request; stopped: {error}",
    "更新對照表時發生未預期的錯誤": "Unexpected error while updating the reference table",
    "{url} 回應 {code}, 已停止, 不重試也不繞過": (
        "{url} returned {code}; stopped, no retry and no workaround"
    ),
    "下載中斷: {url} (已保留 {size} 位元組, 重跑會接著下載; 原因: {error})": (
        "Download interrupted: {url} ({size} bytes kept, rerun to resume; cause: {error})"
    ),
    "對到的列來源查無": "Matched row is not in the source",
    "科與 NCBI 不同": "Family differs from NCBI",
    "科與 NCBI 不同 (只列出, 不改; review.csv): {count}": (
        "Family differs from NCBI (listed only, not changed; review.csv): {count}"
    ),
    "  其中 TaiCOL 查得到: {count}": "  of which found in TaiCOL: {count}",
    "  其中來源查無: {count}": "  of which not in the source: {count}",
    "中文名採用 TaiCOL": "Chinese name taken from TaiCOL",
    "有效名依國際名錄": "Valid name taken from an international checklist",
    "國際名錄視為有效名, 有效名留空": "Accepted in an international checklist; valid name left empty",
    "新增列 - NCBI 異名": "Added row - NCBI synonym",
    "同一個 NCBI 物種對到的列, 中文名或科不一致, 不新增": (
        "Rows matching this NCBI taxon differ in Chinese name or family; not added"
    ),
    "同一個 NCBI 物種對到的列沒有中文名或科, 不新增": (
        "Rows matching this NCBI taxon have no Chinese name or family; not added"
    ),
    "此名稱屬於多個 NCBI 物種, 對到的內容不同, 不新增": (
        "This name belongs to several NCBI taxa that match different content; not added"
    ),
    "國際名錄查無": "Not in the international checklists",
    "查無": "not found",
    "沒有完全比對的紀錄": "no exact match",
    "只有非魚類的紀錄": "only non-fish records",
    "同名多筆, 有效名不一致": "several records with inconsistent valid names",
    "狀態為 {status}": "status is {status}",
    "是異名但沒有可用的有效名": "synonym without a usable valid name",
    "非物種階層的異名, 無法取得有效名": "synonym below species rank; valid name unavailable",
    "名稱格式不送出查詢": "name format not sent",
    "TaiCOL 視為有效名, 保留舊有效名": "TaiCOL treats it as valid; old valid name kept",
    "中文名採用 TaiCOL (舊表空白): {count}": "Chinese name from TaiCOL (old was empty): {count}",
    "中文名採用 TaiCOL (舊表含私用區壞字): {count}": (
        "Chinese name from TaiCOL (old had private-use characters): {count}"
    ),
    "中文名採用 TaiCOL (與舊值不同): {count}": "Chinese name from TaiCOL (differed from old): {count}",
    "有效名依 WoRMS 判定的列: {count}": "Rows with valid name decided by WoRMS: {count}",
    "有效名依 GBIF 判定的列: {count}": "Rows with valid name decided by GBIF: {count}",
    "有效名依 TaiCOL 判定的列: {count}": "Rows with valid name decided by TaiCOL: {count}",
    "有效名沿用舊值的列 (國際名錄與 TaiCOL 都沒有判定): {count}": (
        "Rows with the old valid name kept (no decision from the international checklists or TaiCOL): {count}"
    ),
    "有效名有變動的列: {count}": "Rows with a changed valid name: {count}",
    "舊表有有效名而 TaiCOL 視為有效名: {count}": (
        "Old valid name set while TaiCOL treats the name as valid: {count}"
    ),
    "  其中 WoRMS 視為有效名, 有效名清空: {count}": "  of which WoRMS accepts the name; cleared: {count}",
    "  其中 WoRMS 判定為異名, 有效名與舊值相同: {count}": (
        "  of which WoRMS says synonym; same as old: {count}"
    ),
    "  其中 WoRMS 判定為異名, 有效名與舊值不同: {count}": (
        "  of which WoRMS says synonym; differs from old: {count}"
    ),
    "  其中 GBIF 視為有效名, 有效名清空: {count}": "  of which GBIF accepts the name; cleared: {count}",
    "  其中 GBIF 判定為異名, 有效名與舊值相同: {count}": (
        "  of which GBIF says synonym; same as old: {count}"
    ),
    "  其中 GBIF 判定為異名, 有效名與舊值不同: {count}": (
        "  of which GBIF says synonym; differs from old: {count}"
    ),
    "  其中國際名錄查無, 保留舊值: {count}": "  of which not in the checklists; old value kept: {count}",
    "新增列 - NCBI 異名: {count}": "Added rows - NCBI synonyms: {count}",
    "NCBI 異名未新增 (見 skipped.csv): {count}": "NCBI synonyms not added (see skipped.csv): {count}",
    "  其中科與 NCBI 不同: {count}": "  of which family differs from NCBI: {count}",
    "待確認 (review.csv): {count}": "Items to review (review.csv): {count}",
    "{source}: 快取 {cached} 個, 需查詢 {todo} 個": "{source}: {cached} cached, {todo} to query",
    "NCBI 魚類物種與亞種節點: {count} 個": "NCBI fish species and subspecies nodes: {count}",
    "{source} ({date} 取得)": "{source} (fetched {date})",
    "{source} 回應的格式不符預期 (請求 {count} 個名稱)": (
        "Unexpected response format from {source} ({count} names requested)"
    ),
    "離線模式但 {source} 的快取缺 {count} 個名稱 (例: {name})": (
        "Offline mode but {count} names are missing from the {source} cache (e.g. {name})"
    ),
    "{source}: {count} 個名稱查詢失敗 (例: {name}); 已查的結果有保留, 重跑會接著查": (
        "{source}: {count} name lookups failed (e.g. {name}); finished results are kept, rerun to continue"
    ),
    "中文名": "Chinese name",
    "{taicol}。與舊表不同時採用 TaiCOL, TaiCOL 沒有時沿用舊表。": (
        "{taicol}. TaiCOL wins when it differs from the old table; the old value is kept when TaiCOL has none."
    ),
    "{taicol} 的科。科中文名取自 {family}。NCBI 異名列複製自對應物種的列。": (
        "Family from {taicol}. Family Chinese name from {family}. NCBI synonym rows copy the matching species' row."
    ),
    "依 WoRMS ({worms} 取得); 查不到再依 GBIF ({gbif} 取得); 都沒有判定依 TaiCOL, 再沒有則沿用舊表。": (
        "WoRMS (fetched {worms}); GBIF (fetched {gbif}) when WoRMS has none; "
        "then TaiCOL; otherwise the old table's value."
    ),
    "NCBI taxdump ({date}) 的魚類異名。": "Fish synonyms from the NCBI taxdump ({date}).",
    "沿用 2024 年的舊表, 不會更新。新增列留空。": (
        "Carried over from the 2024 table; not updated. Left empty for added rows."
    ),
    "快取有 {count} 行讀不了, 略過: {path}": "{count} unreadable cache lines skipped: {path}",
    "{source} 進度: {done} / {total}": "{source} progress: {done} / {total}",
}
