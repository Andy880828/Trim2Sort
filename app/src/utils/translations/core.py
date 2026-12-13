"""英文翻譯: src/utils/tools.py、其他 utils 模組、dependencies/tools.toml 的 install_hint、scripts/make_blastndb_helper.py"""

CORE: dict[str, str] = {
    "TaiCOL 標為 invalid（可能是誤用名而不是真正的異名），不採用": (
        "Marked invalid in TaiCOL (possibly a misapplied name rather than a true synonym); not used"
    ),
    "TaiCOL 標為 invalid 而不採用（見 skipped.csv）：{count}": (
        "Marked invalid in TaiCOL and not used (see skipped.csv): {count}"
    ),
    # --- dependencies/tools.toml 的 install_hint (key 必須與 toml 的文字一字不差) ---
    "cutadapt 由 uv 安裝，請在 app 資料夾執行 uv sync（或重新執行啟動檔）。": (
        "cutadapt is installed by uv. Run uv sync in the app folder (or run the launcher again)."
    ),
    "vsearch 會自動下載到 dependencies/；也可用環境變數 TRIM2SORT_VSEARCH 指定自備的執行檔。": (
        "vsearch is downloaded to dependencies/ automatically; "
        "you can also point the TRIM2SORT_VSEARCH environment variable at your own executable."
    ),
    "BLAST+ 會自動下載到 dependencies/；也可用環境變數 TRIM2SORT_BLASTN 指定自備的執行檔。": (
        "BLAST+ is downloaded to dependencies/ automatically; "
        "you can also point the TRIM2SORT_BLASTN environment variable at your own executable."
    ),
    "BLAST+ 會自動下載到 dependencies/；也可用環境變數 TRIM2SORT_MAKEBLASTDB 指定自備的執行檔。": (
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
    "以下工具無法使用，請先排除後再執行分析：": (
        "The following tools are unavailable. Please fix them before running the analysis:"
    ),
    "可下載的工具請重新執行「{launcher}」，或在 app 資料夾執行：": (
        "To download missing tools, run the {launcher} again, or run this in the app folder:"
    ),
    "開始下載：{url}": "Downloading: {url}",
    "下載完成且 sha256 相符 ({size} MB)": "Download complete and sha256 matches ({size} MB)",
    "{name} {version} 安裝完成": "{name} {version} installed",
    "目前執行的不是最新版本（落後 {count} 個更新，目前版本 {label}）。": (
        "This is not the latest version ({count} updates behind, current version {label})."
    ),
    "自動更新 (git pull) 沒有成功，新版的修正尚未生效。": (
        "The automatic update (git pull) did not succeed, so the latest fixes are not active yet."
    ),
    "查不到": "unknown",
    "版本：{label}": "Version: {label}",
    "落後遠端的更新數：{count}": "Updates behind remote: {count}",
    "本機修改的檔案：{files}": "Locally modified files: {files}",
    "作業系統：{os}": "Operating system: {os}",
    "[工具]": "[Tools]",
    "log 檔：{path}": "Log file: {path}",
    "紀錄時間：{time}": "Recorded at: {time}",
    "已寫入版本紀錄：{path}": "Version record written: {path}",
    "工具全部就緒（{count} 個）": "All tools are ready ({count})",
    "版本號查不到": "version unknown",
    "tools.toml 沒有定義工具：{name}": "tools.toml does not define tool: {name}",
    "找不到 {name}。{hint}": "{name} not found.{hint}",
    "{name} 執行失敗（結束碼 {code}）：{command}\n輸出：{output}": (
        "{name} failed (exit code {code}): {command}\nOutput: {output}"
    ),
    "{name} 的版本輸出無法辨識：{command}\n輸出：{output}": (
        "Could not parse the version output of {name}: {command}\nOutput: {output}"
    ),
    "連線中斷：只收到 {received}/{total} bytes": (
        "Connection interrupted: received only {received}/{total} bytes"
    ),
    "拒絕下載非 https 網址：{url}": "Refusing to download from a non-https URL: {url}",
    (
        "下載失敗（已嘗試 {attempt} 次）：{url}\n原始錯誤：{error}\n"
        "已下載的部分會保留，下次執行時接續。"
        "請確認這台電腦連得到上述網址（防火牆 / Proxy），或改用環境變數指定已安裝的執行檔。"
    ): (
        "Download failed (tried {attempt} times): {url}\nOriginal error: {error}\n"
        "The partial download is kept and will resume next time. "
        "Make sure this computer can reach the URL above (firewall / proxy), "
        "or point the environment variable at an already installed executable."
    ),
    (
        "下載檔 sha256 不符，已刪除：{url}\n預期：{expected}\n實際：{actual}\n"
        "可能是下載不完整、來源檔案被更換，或 tools.toml 的雜湊需要更新。"
    ): (
        "Downloaded file sha256 mismatch, deleted: {url}\nExpected: {expected}\nActual: {actual}\n"
        "The download may be incomplete, the source file may have been replaced, "
        "or the hash in tools.toml may need updating."
    ),
    "{label} 解出的檔案 sha256 不符：{name}\n預期：{expected}\n實際：{actual}": (
        "sha256 mismatch for the file extracted from {label}: {name}\n"
        "Expected: {expected}\nActual: {actual}"
    ),
    "tools.toml：dest 不可指到 dependencies/ 之外：{dest}": (
        "tools.toml: dest must stay inside dependencies/: {dest}"
    ),
    "{name} {version}：{dest} {reason}，準備下載": (
        "{name} {version}: {dest} {reason}, preparing to download"
    ),
    "以下檔案有本機修改，這通常就是更新被擋下的原因：": (
        "These files have local changes, which is usually why the update was blocked:"
    ),
    "請先還原或另存這些修改，再重新執行 {launcher}。": (
        "Please revert or save these changes elsewhere, then run the {launcher} again."
    ),
    "請確認網路連線後重新執行 {launcher}，並留意視窗中 git 的錯誤訊息。": (
        "Check your network connection and run the {launcher} again, "
        "and watch for git error messages in the window."
    ),
    "找不到": "not found",
    "    來源：{origin}": "    Source: {origin}",
    "    路徑：{path}": "    Path: {path}",
    "[參數]": "[Parameters]",
    "Trim2Sort 外部工具下載與檢查": "Trim2Sort external tool download and check",
    "只檢查，不下載": "Check only, do not download",
    "{count} 個工具無法使用：{names}": "{count} tool(s) unavailable: {names}",
    "commit 查不到": "commit unknown",
    "本機有修改": "locally modified",
    "落後 {count} 個更新": "{count} updates behind",
    "tools.toml：packages.{name}.url 必須是 https 網址：{url}": (
        "tools.toml: packages.{name}.url must be an https URL: {url}"
    ),
    "tools.toml：packages.{name}.format 不支援：{format}": (
        "tools.toml: packages.{name}.format is not supported: {format}"
    ),
    "tools.toml：packages.{name}.files 不可為空": "tools.toml: packages.{name}.files must not be empty",
    (
        "工具清單無法讀取或內容有誤：{path}\n原始錯誤：{error}\n"
        "請還原這個檔案（例如 git checkout -- app/dependencies/tools.toml）後重新開啟程式。"
    ): (
        "The tool list cannot be read or is invalid: {path}\nOriginal error: {error}\n"
        "Restore this file (e.g. git checkout -- app/dependencies/tools.toml) and restart the program."
    ),
    "指定的 {name} 路徑不存在：{path}": "The specified path for {name} does not exist: {path}",
    "自動偵測 {name} 失敗：{error}": "Auto-detecting {name} failed: {error}",
    "{name} 沒有回應（超過 {seconds} 秒）：{command}": (
        "{name} did not respond (over {seconds} seconds): {command}"
    ),
    "{name} 無法執行：{path}\n原始錯誤：{error}": (
        "{name} cannot be executed: {path}\nOriginal error: {error}"
    ),
    "工具檢查通過：{name} {version} | {origin} | {path}": (
        "Tool check passed: {name} {version} | {origin} | {path}"
    ),
    "工具檢查失敗：{name} | {problem}": "Tool check failed: {name} | {problem}",
    "{name} 未通過檢查，不可用於分析：{problem}": (
        "{name} did not pass the check and cannot be used for analysis: {problem}"
    ),
    "無法寫入 {path}（檔案可能正在執行中，請關閉 Trim2Sort 後重試）\n原始錯誤：{error}": (
        "Cannot write {path} (the file may be in use; close Trim2Sort and try again)\n"
        "Original error: {error}"
    ),
    "{dest} 與 tools.toml 不符，將以清單版本取代；原檔已備份為 {backup}": (
        "{dest} does not match tools.toml and will be replaced with the listed version; "
        "the original was backed up as {backup}"
    ),
    "{name}：已由環境變數指定，略過下載": (
        "{name}: set through an environment variable, skipping download"
    ),
    "讀不到 pyproject.toml 的版本號：{error}": "Could not read the version from pyproject.toml: {error}",
    "    問題：{problem}": "    Problem: {problem}",
    "tools.toml：tools.{name}.package 指向不存在的套件：{package}": (
        "tools.toml: tools.{name}.package points to a package that does not exist: {package}"
    ),
    "環境變數 {env} 指定的 {name} 不存在：{value}\n請修正或移除這個環境變數。": (
        "{name} specified by environment variable {env} does not exist: {value}\n"
        "Fix or remove this environment variable."
    ),
    "下載中斷（第 {attempt}/{attempts} 次，已收到 {size} MB）：{error}": (
        "Download interrupted (attempt {attempt}/{attempts}, {size} MB received): {error}"
    ),
    "{name} 封存檔內找不到：{member}": "{name}: not found in the archive: {member}",
    "{name} 準備失敗：{error}": "{name} setup failed: {error}",
    "{name} 安裝失敗": "{name} installation failed",
    "{name}：安裝失敗 ({error})": "{name}: installation failed ({error})",
    "查不到（非 git 倉庫或未安裝 git）": "unknown (not a git repository or git is not installed)",
    "無": "none",
    "（無輸出）": "(no output)",
    "下載進度：{percent:.0%} ({received:.1f}/{total:.1f} MB)": (
        "Download progress: {percent:.0%} ({received:.1f}/{total:.1f} MB)"
    ),
    "未取得版本": "version not obtained",
    "{name}：{version}": "{name}: {version}",
    "{version}（{details}）": "{version} ({details})",
    "{name} 封存檔內的 {member} 不是檔案": "{member} in the {name} archive is not a file",
    # --- src/utils/excel_utils.py ---
    "中文名對照表有 {count} 筆重複的 Scientific_name，只採用各自的第一筆": (
        "The Chinese name table has {count} duplicated Scientific_name entries; "
        "only the first of each is used"
    ),
    "沒有設定中文名對照表（ref），這次不會產生含中文名的版本": (
        "No Chinese name table (ref) is set; "
        "the version with Chinese names will not be produced this time"
    ),
    "讀取中文名對照表失敗：{path}": "Failed to read the Chinese name table: {path}",
    "中文名對照表沒有 Scientific_name 欄位，這次不會產生含中文名的版本：{path}": (
        "The Chinese name table has no Scientific_name column; "
        "the version with Chinese names will not be produced this time: {path}"
    ),
    "中文名對照表讀取失敗，這次不會產生含中文名的版本：{path} ({error})": (
        "Failed to read the Chinese name table; "
        "the version with Chinese names will not be produced this time: {path} ({error})"
    ),
    # --- src/utils/path_utils.py ---
    "找不到任何 ref 檔案": "No ref file found",
    "找到最新的 ref 檔案：{path}": "Found the latest ref file: {path}",
    # --- src/utils/sequence_utils.py ---
    "序列含有無法辨識的字元 {chars!r}：{seq}": "Sequence contains unrecognized characters {chars!r}: {seq}",
    # --- src/utils/subprocess_utils.py ---
    "{tool} 執行失敗（結束碼 {code}）：{reason}": "{tool} failed (exit code {code}): {reason}",
    "沒有輸出任何訊息": "no output",
    "命令執行失敗：{command}": "Command failed: {command}",
    "執行命令時發生未預期錯誤：{error}": "Unexpected error while running the command: {error}",
    "錯誤訊息：{message}": "Error message: {message}",
    # --- scripts/make_blastndb_helper.py ---
    "解壓縮 tar.gz 檔案：{source} -> {target}": "Extracting tar.gz file: {source} -> {target}",
    "第一層解壓縮完成，檔案已解壓到：{path}": "First-level extraction complete, extracted to: {path}",
    "解壓縮完成，檔案已解壓到：{path}": "Extraction complete, extracted to: {path}",
    "讀取 accession2taxid 並篩出 {count} 個 accession：{path}": (
        "Reading accession2taxid and selecting {count} accessions: {path}"
    ),
    "共讀取 {lines} 行，查到 {found} / {wanted} 個 accession 的 taxid": (
        "Read {lines} lines; found taxid for {found} / {wanted} accessions"
    ),
    "資料庫名稱 (title)": "Database name (title)",
    "開始建立 BLAST 核酸資料庫": "Starting to build the BLAST nucleotide database",
    "FASTA 共 {count} 條序列": "The FASTA has {count} sequences",
    "發現嵌套的 tar.gz 檔案，進行第二層解壓縮": "Found a nested tar.gz file, extracting the second level",
    "查不到 taxid": "taxid not found",
    "建立含 taxid 的 BLAST 核酸資料庫": "Build a BLAST nucleotide database with taxids",
    "序列 FASTA 檔案路徑": "Sequence FASTA file path",
    "nucl_gb.accession2taxid.gz 路徑（或所在資料夾）": (
        "Path of nucl_gb.accession2taxid.gz (or its folder)"
    ),
    "taxdb.tar.gz 路徑": "Path of taxdb.tar.gz",
    "資料庫名稱（同時作為輸出檔名）": "Database name (also used as the output file name)",
    "輸出資料夾": "Output folder",
    "nucl_gb.accession2taxid.gz 路徑": "Path of nucl_gb.accession2taxid.gz",
    (
        "{count} 條序列的 ID 超過 {limit} 字元，makeblastdb -parse_seqids 會拒絕建庫。"
        "第一筆：{first}... 請先把標頭改成單一 accession 再建庫。"
    ): (
        "{count} sequence IDs are longer than {limit} characters, "
        "so makeblastdb -parse_seqids will refuse to build the database. "
        "First one: {first}... Change the headers to a single accession first."
    ),
    "{count} 條序列的標頭含多個 accession（以 ; 連接），建庫時會改以其中一個 accession 為 ID": (
        "{count} sequence headers contain multiple accessions (joined by ;); "
        "one accession will be used as the ID when building the database"
    ),
    "=== 步驟 3：建立 BLAST 資料庫 ===": "=== Step 3: Build the BLAST database ===",
    "執行命令：{command}": "Running command: {command}",
    "執行目錄：{path}": "Working directory: {path}",
    "輸出資料夾的路徑含空白，改在 {path} 建庫後搬進輸出資料夾": "The output folder path contains a space; building in {path} and moving the files into the output folder afterwards",
    "輸出資料夾的路徑含空白，BLAST 無法在那裡建庫，而且找不到不含空白的暫存位置：{path}": "The output folder path contains a space, so BLAST cannot build the database there, and no temporary location without a space was found: {path}",
    "第二層解壓縮完成：{path}": "Second-level extraction complete: {path}",
    "讀取 taxdb 失敗，清單中不會有物種名：{error}": (
        "Failed to read taxdb, the list will have no species names: {error}"
    ),
    "資料庫中的 ID": "ID in the database",
    "BLAST 會報出的物種": "Species BLAST will report",
    "不同物種數": "Number of distinct species",
    "所有 accession": "All accessions",
    "各 accession 的物種": "Species of each accession",
    "找不到 nucl_gb.accession2taxid.gz：{path}": "nucl_gb.accession2taxid.gz not found: {path}",
    (
        "已改寫 {normalized} 條標頭：其中 {not_first} 條的第一個 accession 不能用"
        "（沒有 taxid 或已被使用）而改用後面的，{unmapped} 條所有 accession 都查不到 taxid"
        "（物種名會是 N/A）"
    ): (
        "Rewrote {normalized} headers: {not_first} of them could not use the first accession "
        "(no taxid or already in use) and used a later one; "
        "{unmapped} have no taxid for any accession (species name will be N/A)"
    ),
    "建庫過程中發生錯誤": "An error occurred while building the database",
    "標頭 {header} 的所有 accession 都已被其他序列使用，無法挑出代表 ID": (
        "All accessions in header {header} are already used by other sequences; "
        "cannot pick a representative ID"
    ),
    "查不到名稱": "name not found",
    (
        "{count} 條序列對應到多個物種（不同物種的序列完全相同），"
        "BLAST 只會報出其中一個；清單見 {path}"
    ): (
        "{count} sequences map to multiple species (identical sequences from different species); "
        "BLAST will report only one of them; see the list at {path}"
    ),
    # --- scripts/update_ref.py ---
    "（整列）": "(whole row)",
    "學名正規化（去頭尾空白、特殊空白換成一般空白、多重空白壓成一個）": (
        "Scientific name normalized (trimmed, special spaces turned into plain spaces, "
        "repeated spaces collapsed)"
    ),
    "正規化後與另一列的學名重複，保留資訊較完整的一列，這一列捨棄": (
        "Duplicate of another row after normalization; the more complete row is kept, this one is dropped"
    ),
    "正規化後與另一列的學名重複，這一列資訊較完整而保留": (
        "Duplicate of another row after normalization; this row is more complete and is kept"
    ),
    "有效名與學名相同，依舊表慣例留空": (
        "Valid name equals the scientific name; left empty following the old table's convention"
    ),
    "新增：TaiCOL 的有效名，舊表沒有": "Added: TaiCOL valid name missing from the old table",
    "新增：TaiCOL 的異名，舊表沒有（中文名取自其有效名）": (
        "Added: TaiCOL synonym missing from the old table (Chinese name taken from its valid name)"
    ),
    "同名異物：此名稱同時是另一個有效名，不新增異名列": (
        "Homonym: this name is also a valid name elsewhere; no synonym row added"
    ),
    "此異名在 TaiCOL 對到多個不同的有效名，無法判定，不新增也不更新": (
        "This synonym maps to several different valid names in TaiCOL; undecidable, not added or updated"
    ),
    "TaiCOL 有多個內容不同的同名有效名，無法判定，不新增也不更新": (
        "TaiCOL has several valid names with this name but different content; "
        "undecidable, not added or updated"
    ),
    "異名找不到對應的有效名列，不新增": "No valid-name row found for this synonym; not added",
    "同一個屬名在 NCBI 對到多個科，不收錄進 genus 表": (
        "This genus name maps to several families in NCBI; excluded from the genus sheet"
    ),
    "NCBI 的這個屬沒有 family 階層的祖先，不收錄進 genus 表": (
        "This NCBI genus has no family-rank ancestor; excluded from the genus sheet"
    ),
    "TaiCOL 名錄": "TaiCOL checklist",
    "NCBI 分類": "NCBI taxonomy",
    "TaiCOL 名錄 v{version} ({released})": "TaiCOL checklist v{version} ({released})",
    "TaiCOL API（{dates} 取得）": "TaiCOL API (fetched {dates})",
    "學名正規化後重複而捨棄的列：{count}": "Rows dropped as duplicates after normalization: {count}",
    "學名經過正規化的列：{count}": "Rows whose scientific name was normalized: {count}",
    "新增列 - TaiCOL 有效名：{count}": "Added rows - TaiCOL valid names: {count}",
    "新增列 - TaiCOL 異名：{count}": "Added rows - TaiCOL synonyms: {count}",
    "同名異物而未新增（見 skipped.csv）：{count}": "Homonyms not added (see skipped.csv): {count}",
    "無法判定而未新增（見 skipped.csv）：{count}": "Undecidable names not added (see skipped.csv): {count}",
    "新表物種列數：{count}": "Species rows in the new table: {count}",
    "新表有物種中文名的列：{count}": "Species rows with a Chinese name: {count}",
    "屬表列數：{count}": "Rows in the genus sheet: {count}",
    "屬表有科中文名的列：{count}": "Genus rows with a family Chinese name: {count}",
    "科中文名：快取 {cached} 個，需查詢 {todo} 個": (
        "Family Chinese names: {cached} cached, {todo} to query"
    ),
    "請求失敗：{url} ({error})": "Request failed: {url} ({error})",
    "無資料": "no data",
    "屬表有科中文名的比例：{ratio}": "Share of genus rows with a family Chinese name: {ratio}",
    "TaiCOL 名錄 v{version}（發布 {released}）：魚類 {rows} 列，可查學名 {names} 個": (
        "TaiCOL checklist v{version} (released {released}): {rows} fish rows, {names} usable names"
    ),
    "讀取 NCBI taxdump（約需一分鐘）": "Reading the NCBI taxdump (takes about a minute)",
    "TaiCOL 名錄：v{version}，發布 {released}": "TaiCOL checklist: v{version}, released {released}",
    "NCBI taxdump 日期：{date}": "NCBI taxdump date: {date}",
    "輸出：{path}": "Output: {path}",
    "續傳下載 {url}（已有 {size} 位元組）": "Resuming download of {url} ({size} bytes already present)",
    "下載 {url}": "Downloading {url}",
    "下載不完整：{url} 預期 {total} 位元組，實際 {size}；重跑會接著下載": (
        "Incomplete download: {url} expected {total} bytes, got {size}; rerun to resume"
    ),
    "使用快取（{days} 天前取得）：{path}": "Using cache (fetched {days} days ago): {path}",
    "快取已 {days} 天，重新下載：{path}": "Cache is {days} days old, downloading again: {path}",
    "離線模式但沒有快取：{path}": "Offline mode but no cache: {path}",
    "離線模式但科中文名快取缺 {count} 個（例：{name}）": (
        "Offline mode but {count} family names are missing from the cache (e.g. {name})"
    ),
    "{count} 個科查詢失敗（例：{name}）；已查的結果有保留，重跑會接著查": (
        "{count} family lookups failed (e.g. {name}); finished results are kept, rerun to continue"
    ),
    "DwC-A 的 eml.xml 讀不到版本或發布日期：{path}": (
        "Cannot read the version or release date from eml.xml in the DwC-A: {path}"
    ),
    "學名": "Scientific name",
    "欄位": "Column",
    "舊值": "Old value",
    "新值": "New value",
    "原因": "Reason",
    "來源": "Source",
    "差異類型": "Difference type",
    "備註": "Note",
    "項目": "Item",
    "名稱": "Name",
    "細節": "Detail",
    "舊表缺少欄位 {columns}：{path}": "The old table lacks columns {columns}: {path}",
    "新對照表路徑（預設：ref/ref_<今天日期>.xlsx）": (
        "New reference table path (default: ref/ref_<today>.xlsx)"
    ),
    "下載快取與報告的位置（預設：app/logs/ref_update/）": (
        "Folder for download cache and reports (default: app/logs/ref_update/)"
    ),
    "只用快取，不連網": "Use the cache only; no network",
    "找不到舊對照表：{path}": "Old reference table not found: {path}",
    "輸出與來源是同一個檔案 ({path})：這份對照表就是今天產生的，不需要再更新；真的要重做請用 --output 指定另一個檔名": (
        "The output is the same file as the source ({path}): this table was generated today and needs no update; "
        "to rebuild it anyway, pass --output with another file name"
    ),
    "NCBI taxdump 找不到魚類分類群：{name}": "Fish taxon not found in the NCBI taxdump: {name}",
    "下載失敗：{url} 回應 {code}": "Download failed: {url} returned {code}",
    "下載失敗：{url} ({error})": "Download failed: {url} ({error})",
    "科名格式異常，不送出請求：{name}": "Unusual family name; request not sent: {name}",
    "這次執行對 {host} 的請求已達上限 {limit}，停止（已查的結果有保留）": (
        "Cumulative requests to {host} reached the limit of {limit}; stopping (finished results are kept)"
    ),
    "科中文名進度：{done} / {total}": "Family names progress: {done} / {total}",
    "DwC-A 內容不符預期（缺 taxon.txt 或 eml.xml）：{path}": (
        "Unexpected DwC-A content (taxon.txt or eml.xml missing): {path}"
    ),
    "taxdump 缺少 nodes.dmp：{path}": "taxdump lacks nodes.dmp: {path}",
    "taxdump 缺少 names.dmp：{path}": "taxdump lacks names.dmp: {path}",
    "對 {host} 的請求：本次 {run} 個（累計 {total} 個）": (
        "Requests to {host}: {run} this run ({total} cumulative)"
    ),
    "對方拒絕請求，已停止：{error}": "The server refused the request; stopped: {error}",
    "更新對照表時發生未預期的錯誤": "Unexpected error while updating the reference table",
    "{url} 回應 {code}，已停止，不重試也不繞過": (
        "{url} returned {code}; stopped, no retry and no workaround"
    ),
    "下載中斷：{url}（已保留 {size} 位元組，重跑會接著下載；原因：{error}）": (
        "Download interrupted: {url} ({size} bytes kept, rerun to resume; cause: {error})"
    ),
    "對到的列來源查無": "Matched row is not in the source",
    "科與 NCBI 不同": "Family differs from NCBI",
    "新增列 - NCBI 異名": "Added row - NCBI synonym",
    "同一個 NCBI 物種對到的列，中文名或科不一致，不新增": (
        "Rows matching this NCBI taxon differ in Chinese name or family; not added"
    ),
    "同一個 NCBI 物種對到的列沒有中文名或科，不新增": (
        "Rows matching this NCBI taxon have no Chinese name or family; not added"
    ),
    "此名稱屬於多個 NCBI 物種，對到的內容不同，不新增": (
        "This name belongs to several NCBI taxa that match different content; not added"
    ),
    "查無": "not found",
    "沒有完全比對的紀錄": "no exact match",
    "只有非魚類的紀錄": "only non-fish records",
    "同名多筆，有效名不一致": "several records with inconsistent valid names",
    "狀態為 {status}": "status is {status}",
    "是異名但沒有可用的有效名": "synonym without a usable valid name",
    "名稱格式不送出查詢": "name format not sent",
    "有效名依 WoRMS 判定的列：{count}": "Rows with valid name decided by WoRMS: {count}",
    "有效名有變動的列（含新增列）：{count}": "Rows with a changed valid name (added rows included): {count}",
    "新增列 - NCBI 異名：{count}": "Added rows - NCBI synonyms: {count}",
    "NCBI 異名未新增（見 skipped.csv）：{count}": "NCBI synonyms not added (see skipped.csv): {count}",
    "  其中科與 NCBI 不同：{count}": "  of which family differs from NCBI: {count}",
    "待確認 (review.csv)：{count}": "Items to review (review.csv): {count}",
    "{source}：快取 {cached} 個，需查詢 {todo} 個": "{source}: {cached} cached, {todo} to query",
    "NCBI 魚類物種與亞種節點：{count} 個": "NCBI fish species and subspecies nodes: {count}",
    "{source}（{date} 取得）": "{source} (fetched {date})",
    "{source} 回應的格式不符預期（請求 {count} 個名稱）": (
        "Unexpected response format from {source} ({count} names requested)"
    ),
    "{source} 連續 {count} 個請求失敗，停止（可能被擋或網頁改版；已查的結果有保留）": (
        "{count} consecutive requests to {source} failed; stopping "
        "(possibly blocked, or the page layout changed; finished results are kept)"
    ),
    "臺灣魚類資料庫": "The Fish Database of Taiwan",
    "離線模式但 {source} 的快取缺 {count} 個名稱（例：{name}）": (
        "Offline mode but {count} names are missing from the {source} cache (e.g. {name})"
    ),
    "{source}：{count} 個名稱查詢失敗（例：{name}）；已查的結果有保留，重跑會接著查": (
        "{source}: {count} name lookups failed (e.g. {name}); finished results are kept, rerun to continue"
    ),
    "快取有 {count} 行讀不了，略過：{path}": "{count} unreadable cache lines skipped: {path}",
    "{source} 進度：{done} / {total}": "{source} progress: {done} / {total}",
    "  {kind}：{count}": "  {kind}: {count}",
    "  受影響的物種列：{count}": "  affected species rows: {count}",
    "  同屬多科而取多數的屬（review.csv）：{count}": (
        "  genera split across families, majority taken (review.csv): {count}"
    ),
    "  科依 FishBase 的屬：{count}": "  genera with the family from FishBase: {count}",
    "  科依 NCBI 的屬（review.csv）：{count}": "  genera with the family from NCBI (review.csv): {count}",
    "  科依物種表的屬：{count}": "  genera with the family from the species table: {count}",
    "--fetch-ecof 與 --offline 不能同時使用": "--fetch-ecof and --offline cannot be used together",
    "ECoF 查詢已停止，保留已查到的結果，其餘照常完成：{error}": (
        "ECoF queries stopped; results so far are kept and the rest of the run continues: {error}"
    ),
    "ECoF 的科": "ECoF family",
    "ECoF 覆蓋不完整，為了全表一致，科一律從 FishBase 起算：FishBase → 屬表 → 沿用原值。判定列數：FishBase {fb}、屬表 {genus}、沿用原值 {kept}（ECoF {ecof}）。ECoF 已知而與輸出不同的 {differs} 列列在 review.csv。": (
        "ECoF coverage is incomplete, so for a consistent table every family starts from "
        "FishBase: FishBase → genus table → existing value. Rows decided: FishBase {fb}, genus "
        "table {genus}, existing value {kept} (ECoF {ecof}). The {differs} rows where ECoF is "
        "known and differs from the output are listed in review.csv."
    ),
    "ECoF：表內 {total} 個二名法學名中，已查到 {covered} 個（{dates} 取得）。": (
        "ECoF: {covered} of the {total} binomials in the table were found (fetched {dates})."
    ),
    "FishBase {version}（檔案日期 {date}）": "FishBase {version} (file date {date})",
    "FishBase 的屬": "FishBase genus",
    "FishBase 的資料以 CC BY-NC 授權（Froese & Pauly, FishBase）；TaiCOL 以 CC BY 4.0 授權。": (
        "FishBase data are licensed CC BY-NC (Froese & Pauly, FishBase); TaiCOL data are CC BY 4.0."
    ),
    "NCBI 的屬": "NCBI genus",
    "TaiCOL 的中文名": "TaiCOL Chinese name",
    "TaiCOL 的主要名稱掉了「䲗」（其別名欄是「蜥䲗科」）": (
        "TaiCOL's main name drops a character (its alias column has the full name)"
    ),
    "TaiCOL 科中文名：離線而快取沒有、因此沒有查詢的科 {count} 個": (
        "TaiCOL family Chinese names: {count} families not queried (offline, not cached)"
    ),
    "WoRMS：離線而快取沒有、因此沒有判定的名稱 {count} 個": (
        "WoRMS: {count} names without a decision (offline, not cached)"
    ),
    "review.csv 各分類筆數：": "review.csv by category:",
    "「斑」誤作「班」": "Wrong character for 'spot'",
    "「鯔」誤作「輜」": "Wrong character for 'mullet'",
    "「鳚」統一為魚類名錄的「䲁」": "Blenny character unified to the form used by the Fish Database of Taiwan",
    "「𩼧」被拆成「魚賓」兩個字": "A single character had been split into two",
    "中文名依 TaiCOL 的列：{count}": "Rows with the Chinese name from TaiCOL: {count}",
    "中文名依臺灣魚類資料庫": "Chinese name from the Fish Database of Taiwan",
    "中文名依臺灣魚類資料庫的列：{count}": "Rows with the Chinese name from the Fish Database of Taiwan: {count}",
    "中文名依臺灣魚類資料庫（異名取有效名）的列：{count}": (
        "Rows with the Chinese name from the Fish Database of Taiwan (synonym, via its valid "
        "name): {count}"
    ),
    "中文名沿用原值的列：{count}": "Rows keeping the existing Chinese name: {count}",
    "中文名經過用字更正的列：{count}": "Rows whose Chinese name was corrected: {count}",
    "中文名：舊表與 TaiCOL 不同（魚類名錄沒有這個物種），保留舊表": (
        "Chinese name: old table differs from TaiCOL (species not in the Fish Database of "
        "Taiwan); old value kept"
    ),
    "中文含「鳚」、簡體魚字旁或私用區字元：{value}": (
        "Chinese text contains the old blenny character, a simplified fish radical or private-use"
        " characters: {value}"
    ),
    "人名後的「氏」誤作「式」": "Wrong character after a person's name",
    "來源判定此學名是有效名，有效名留空": "Source treats the name as valid; valid name left empty",
    "來源判定此學名是異名，填入有效名": "Source treats the name as a synonym; valid name filled in",
    "來源都沒有這個物種，科依屬表": "No source has this species; family taken from the genus table",
    "依序：ECoF → FishBase → 屬表 → 沿用原值。判定列數：ECoF {ecof}、FishBase {fb}、屬表 {genus}、沿用原值 {kept}。": (
        "In order: ECoF → FishBase → genus table → existing value. Rows decided: ECoF {ecof}, "
        "FishBase {fb}, genus table {genus}, existing value {kept}."
    ),
    "依序：ECoF → {fishbase} → WoRMS（{worms} 取得）→ 沿用原值。有效名留空代表學名本身就是有效名。判定列數：ECoF {ecof}、FishBase {fb}、WoRMS {w}、沿用原值 {kept}（列在 review.csv）。": (
        "In order: ECoF → {fishbase} → WoRMS (fetched {worms}) → existing value. An empty valid "
        "name means the name itself is valid. Rows decided: ECoF {ecof}, FishBase {fb}, WoRMS "
        "{w}, existing value {kept} (listed in review.csv)."
    ),
    "依序：魚類名錄（{fishdb}）→ 異名取有效名在名錄的中文名 → 舊表 → TaiCOL（{taicol}）→ 空白。含私用區字元的值視同沒有。列數：名錄 {a}、名錄（有效名）{b}、舊表 {c}、TaiCOL {d}、空白 {none}。": (
        "In order: Fish Database of Taiwan ({fishdb}) → for synonyms, the valid name's entry "
        "there → old table → TaiCOL ({taicol}) → empty. Values with private-use characters count "
        "as missing. Rows: database {a}, database via valid name {b}, old table {c}, TaiCOL {d}, "
        "empty {none}."
    ),
    "兩張表共用同一份對照。依序：臺灣魚類資料庫魚類名錄（{fishdb}）→ 舊表該科最常見的值 → {api} → 留空（不自行翻譯）。科數：名錄 {a}、舊表 {b}、TaiCOL {c}、沒有中文名 {missing}（物種表 {rows} 列）。": (
        "One mapping shared by both sheets. In order: Fish Database of Taiwan ({fishdb}) → the "
        "most common value for the family in the old table → {api} → empty (never translated by "
        "us). Families: database {a}, old table {b}, TaiCOL {c}, no Chinese name {missing} "
        "({rows} species rows)."
    ),
    "兩欄的意思": "Meaning of the two columns",
    "分布由 ECoF 補上的列：{count}": "Rows with the distribution filled from ECoF: {count}",
    "原值含私用區字元（壞字），其他來源都沒有，清空": (
        "Existing value had private-use (broken) characters and no other source has one; cleared"
    ),
    "原本空白，填入 ECoF 的有效物種紀錄": "Was empty; filled from the ECoF record of the valid species",
    "去除前後空白或括號註記": "Leading/trailing whitespace or a bracketed note removed",
    "只有誤用名（misapplied name）的紀錄": "Only misapplied-name records",
    "同一個科有多個科中文名：{family}：{values}": "Family has more than one Chinese name: {family}: {values}",
    "同屬多科時屬於少數的有效名列（review.csv）：{count}": (
        "Valid-name rows in the minority of a genus split across families (review.csv): {count}"
    ),
    "名錄與舊表都沒有可用的中文名，採用 TaiCOL": (
        "Neither the Fish Database of Taiwan nor the old table has a usable Chinese name; TaiCOL "
        "used"
    ),
    "舊表 {kept} 列全部保留；新增 TaiCOL 有效名 {a} 列、TaiCOL 同模異名 {b} 列（{taicol}）、魚類名錄 {c} 列、NCBI 異名 {d} 列（{ncbi}）。": (
        "All {kept} old-table rows kept; added {a} TaiCOL valid names, {b} TaiCOL homotypic "
        "synonyms ({taicol}), {c} Fish Database of Taiwan species and {d} NCBI synonyms ({ncbi})."
    ),
    "舊表列數：{count}": "Old table rows: {count}",
    "舊表路徑（預設：ref/ 中最新的 ref_*.xlsx；建議用實驗室原表）": (
        "Old table path (default: the newest ref_*.xlsx in ref/; the lab's original table is "
        "recommended)"
    ),
    "屬名在 NCBI 對到多個科而不收錄：{count}": (
        "Genera left out because NCBI maps them to several families: {count}"
    ),
    "屬在 NCBI 沒有 family 階層而不收錄：{count}": (
        "Genera left out because NCBI has no family rank above them: {count}"
    ),
    "屬表收錄 NCBI 的魚類屬（{ncbi}）。科依序：物種表同屬有效名列的多數 → FishBase 的屬 → NCBI。屬數：物種表 {species}、FishBase {fb}、NCBI {n}；同屬多科而取多數 {split}。": (
        "The genus table lists NCBI fish genera ({ncbi}). Family, in order: majority of the "
        "genus's valid-name rows in the species table → FishBase genus → NCBI. Genera: species "
        "table {species}, FishBase {fb}, NCBI {n}; split across families, majority taken {split}."
    ),
    "屬表的科": "Genus table family",
    "屬表：ECoF／FishBase 都沒有這個屬，科依 NCBI": (
        "Genus table: neither ECoF nor FishBase has the genus; family from NCBI"
    ),
    "屬表：{genus}（{source}）": "Genus table: {genus} ({source})",
    "屬表：同屬的有效名分屬多個科，取多數": (
        "Genus table: the genus's valid names fall in several families; majority taken"
    ),
    "所有輸出的中文都經過用字更正：「鳚」統一為魚類名錄的「䲁」、簡體與日文字形換成繁體、{values} 筆逐一指定的錯字（scripts/update_ref.py 的 CN_VALUE_FIXES）。物種中文名更正 {rows} 列。": (
        "All Chinese output is corrected: the blenny character is unified to the Fish Database of"
        " Taiwan's form, simplified and Japanese forms become traditional, and {values} listed "
        "typos are fixed (CN_VALUE_FIXES in scripts/update_ref.py). Species Chinese names "
        "corrected: {rows} rows."
    ),
    "新增列 - 臺灣魚類資料庫：{count}": "Added rows - Fish Database of Taiwan: {count}",
    "新增：臺灣魚類資料庫的物種，表裡沒有": "Added: species in the Fish Database of Taiwan missing from the table",
    "日文字形「黒」改為「黑」": "Japanese form of 'black' changed to the traditional form",
    "大陸與日文字形「黄」改為「黃」": "Mainland and Japanese form of 'yellow' changed to the traditional form",
    "日文字形「緑」改為「綠」": "Japanese form of 'green' changed to the traditional form",
    "日文字形「鋭」改為「銳」": "Japanese form of 'sharp' changed to the traditional form",
    "日文字形「戸」改為「戶」": "Japanese form of 'door' changed to the traditional form",
    "日文字形「頬」改為「頰」": "Japanese form of 'cheek' changed to the traditional form",
    "日文字形「帯」改為「帶」": "Japanese form of 'band' changed to the traditional form",
    "更新中文名對照表（不覆蓋舊檔，另存新版）。讀 FishBase 需要 pyarrow：uv run --group ref python scripts/update_ref.py": (
        "Update the Chinese name table (saved as a new file). Reading FishBase needs "
        "pyarrow: uv run --group ref python scripts/update_ref.py"
    ),
    "有效名依 ECoF 判定的列：{count}": "Rows with the valid name decided by ECoF: {count}",
    "有效名依 FishBase 判定的列：{count}": "Rows with the valid name decided by FishBase: {count}",
    "有效名沿用原值的列（三個來源都沒有判定；review.csv）：{count}": (
        "Rows keeping the existing valid name (no decision from any of the three sources; "
        "review.csv): {count}"
    ),
    "有效名：ECoF、FishBase、WoRMS 都沒有判定，沿用原值": (
        "Valid name: no decision from ECoF, FishBase or WoRMS; existing value kept"
    ),
    "查詢 ECoF 快取沒有的學名（預設只用既有快取）：先按屬查，判定不了的才按種查，間隔 5 秒。2026-12-13 曾在約 1,000 個請求後被擋數小時；被擋時腳本會停下，不要繞過": (
        "Query ECoF for names not in its cache (by default only the existing cache is used): genus"
        " pages first, then species pages for what they cannot settle, 5 seconds apart. ECoF blocked"
        " us for a few hours on 2026-12-13 after about 1,000 requests; the script stops when blocked"
        " and must not be worked around"
    ),
    "棲地由 ECoF 補上的列：{count}": "Rows with the habitat filled from ECoF: {count}",
    "比對的值": "Compared value",
    "沒有中文名的列：{count}": "Rows without a Chinese name: {count}",
    "沒有查詢（快取沒有）": "not queried (not cached)",
    "沒有查詢（離線，快取沒有）": "not queried (offline, not cached)",
    "沒有科中文名的科（review.csv）：{count}": "Families without a Chinese name (review.csv): {count}",
    "沒有科中文名的科：{families}": "Families without a Chinese name: {families}",
    "沿用的有效名": "Valid name kept",
    "沿用的科": "Family kept",
    "漏了「竺」": "Missing character",
    "物種表 {rows} 列、屬表 {genera} 列": "{rows} species rows, {genera} genus rows",
    "物種表的有效名列": "species table valid-name rows",
    "物種表與屬表的科不一致：{name} 是 {family}，屬表的 {genus} 是 {genus_family}": (
        "Species and genus tables disagree: {name} is in {family}, genus {genus} is in "
        "{genus_family}"
    ),
    "用字更正": "Character correction",
    "用字更正清單沒有命中的條目：{entries}": "Correction entries that matched nothing: {entries}",
    "逐列查證清單沒有作用的條目：{entries}": "Row-fix entries with no effect: {entries}",
    "逐列查證後指定": "Set after checking this row against the sources",
    "Tetrodon 是 Tetraodon 的誤拼；FishBase、WoRMS、TaiCOL、NCBI 歸 Takifugu ocellatus，ECoF 則把這個拼法記成 Bennett 與 Peters 的同名異物（使用者 2026-12-13 決定依前者）": "Tetrodon is a misspelling of Tetraodon; FishBase, WoRMS, TaiCOL and NCBI place it in Takifugu ocellatus, while ECoF lists this spelling as homonyms of Bennett and Peters (the user chose the former on 2026-12-13)",
    "ECoF 的現況是 Valid as Malthopsis jordani Gilbert 1905（夏威夷）；舊表的中文名是魚類名錄給 M. gigas 的名字": "ECoF: Valid as Malthopsis jordani Gilbert 1905 (Hawaii); the old Chinese name is the Taiwan fish checklist's name for M. gigas",
    "ECoF 的現況是 Valid as Anguilla pacifica Schmidt 1928；FishBase 與 WoRMS 併入 A. bicolor": "ECoF: Current status: Valid as Anguilla pacifica Schmidt 1928; FishBase and WoRMS place it in A. bicolor",
    "ECoF 的現況是 Valid as Jaydia carinata（Cuvier 1828）；TaiCOL 與魚類名錄相同，種小名配合屬名的性別": "ECoF: Valid as Jaydia carinata (Cuvier 1828); TaiCOL and the Taiwan fish checklist agree (the epithet follows the gender of the genus)",
    "舊表的中文名是 A. labiatus 的名字（舊表把本種當成它的異名）；本種查不到有出處的中文名": "The old table's Chinese name belongs to A. labiatus (the old table treated this species as its synonym); no sourced Chinese name was found for this species",
    "ECoF 的現況是 Valid as Lethrinus scoparius（Holleman 等，2022）；舊表的中文名是魚類名錄給 L. nebulosus 的名字": "ECoF: Valid as Lethrinus scoparius (Holleman et al. 2022); the old Chinese name is the Taiwan fish checklist's name for L. nebulosus",
    "ECoF 與 WoRMS 判為 Rhinobatos schlegelii 的異名（Last 等，2016）；FishBase 與 TaiCOL 仍列為有效": "ECoF and WoRMS: synonym of Rhinobatos schlegelii (Last et al. 2016); FishBase and TaiCOL still list it as valid",
    "ECoF（Linnaeus 1758 那一筆）、FishBase、WoRMS、TaiCOL、NCBI 一致；ECoF 另一筆是 Bleeker 的裸名": "ECoF (the Linnaeus 1758 record), FishBase, WoRMS, TaiCOL and NCBI agree; the other ECoF record is a nomen nudum of Bleeker",
    "逐列查證後指定的列（ROW_FIXES）：{count}": "Rows set after a row-by-row check (ROW_FIXES): {count}",
    "{name}（表裡沒有這個學名）": "{name} (not in the table)",
    "{name}（有效名 {valid} 不在表裡，沒有套用）": "{name} (valid name {valid} is not in the table; not applied)",
    "{name}（規則已經得出同樣的值）": "{name} (the rules already give this value)",
    "異名：中文名取自有效名在臺灣魚類資料庫的中文名": (
        "Synonym: Chinese name taken from the valid name's entry in the Fish Database of Taiwan"
    ),
    "目前的值": "Current value",
    "科中文名依 TaiCOL 的科：{count}": "Families with the Chinese name from TaiCOL: {count}",
    "科中文名依科的中文名對照": "Family Chinese name taken from the family mapping",
    "科中文名依臺灣魚類資料庫的科：{count}": (
        "Families with the Chinese name from the Fish Database of Taiwan: {count}"
    ),
    "科中文名依舊表的科：{count}": "Families with the Chinese name from the old table: {count}",
    "科中文名有變動的列（含新增列）：{count}": "Rows whose family Chinese name changed (added rows included): {count}",
    "科中文名：各來源都沒有": "Family Chinese name: no source has one",
    "科依 ECoF 的列：{count}": "Rows with the family from ECoF: {count}",
    "科依 FishBase 的列：{count}": "Rows with the family from FishBase: {count}",
    "科依來源判定": "Family decided by the source",
    "科依屬表的列：{count}": "Rows with the family from the genus table: {count}",
    "科名含括號註記：{family}": "Family name has a bracketed note: {family}",
    "科中文名含括號或問號（來源以拆字代替缺字）：{value}": (
        "Family Chinese name contains brackets or a question mark "
        "(the source spelled out a missing character): {value}"
    ),
    "TaiCOL 的主要名稱以拆開的兩個字代替「鿕」（其別名欄是「鿕科」）": (
        "TaiCOL spells out a missing character in its primary name; its alternative name has the character"
    ),
    "TaiCOL 的主要名稱以拆開的兩個字代替「鿕」（其別名欄是「巽他鿕亞科」）": (
        "TaiCOL spells out a missing character in its primary name; "
        "its alternative name has the character (subfamily wording kept as in TaiCOL)"
    ),
    "科有變動的列（含新增列）：{count}": "Rows whose family changed (added rows included): {count}",
    "科沿用原值的列（review.csv）：{count}": "Rows keeping the existing family (review.csv): {count}",
    "科與 ECoF 不同的列（review.csv）：{count}": "Rows whose family differs from ECoF (review.csv): {count}",
    "科／有效名去除前後空白或括號註記：{count}": (
        "Family / valid name whitespace or bracketed notes removed: {count}"
    ),
    "科：ECoF 與 FishBase 不同": "Family: ECoF differs from FishBase",
    "科：ECoF 覆蓋不完整，為了全表一致，科一律從 FishBase 起算（ECoF 只用在有效名與棲地分布）；ECoF 已知而與輸出不同的列在 review.csv。": (
        "Family: ECoF coverage is incomplete, so for a consistent table every family starts from "
        "FishBase (ECoF is used only for valid names, habitat and distribution); rows where ECoF "
        "is known and differs from the output are in review.csv."
    ),
    "科：來源與屬表都沒有，沿用原值": (
        "Family: neither the sources nor the genus table have it; existing value kept"
    ),
    "科：同屬的有效名分屬多個科，這一列是少數（屬表取多數）": (
        "Family: the genus's valid names fall in several families and this row is in the minority"
        " (the genus table takes the majority)"
    ),
    "科：每個二名法學名都有 ECoF 快取，科以 ECoF 為第一順位。": (
        "Family: every binomial is in the ECoF cache, so ECoF comes first."
    ),
    "簡體字「鲃」改為繁體「䰾」（魚類名錄的寫法）": (
        "Simplified character changed to the traditional form used by the Fish Database of Taiwan"
    ),
    "簡體字「鲆」改為繁體「鮃」": "Simplified character changed to the traditional form (flounder)",
    "簡體字「鲉」改為繁體「鮋」": "Simplified character changed to the traditional form (scorpionfish)",
    "簡體字「鳗」改為繁體「鰻」": "Simplified character changed to the traditional form (eel)",
    "簡體字「鳞」改為繁體「鱗」": "Simplified character changed to the traditional form (scale)",
    "簡體字「鲶」改為繁體「鯰」": "Simplified character changed to the traditional form (catfish)",
    "簡體字「鳉」改為繁體「鱂」": "Simplified character changed to the traditional form (killifish)",
    "簡體字「鲽」改為繁體「鰈」": "Simplified character changed to the traditional form (righteye flounder)",
    "舊表": "old table",
    "舊表有值的不動；空白的填入 ECoF 有效物種紀錄的值（棲地 {h} 列、分布 {d} 列）。": (
        "Existing values are left as they are; empty cells are filled from the ECoF record of the"
        " valid species (habitat {h} rows, distribution {d} rows)."
    ),
    "讀 FishBase 的 parquet 需要 pyarrow，它不在一般相依裡。請在 app/ 執行：uv run --group ref python scripts/update_ref.py": (
        "Reading the FishBase parquet files needs pyarrow, which is not a regular dependency. Run"
        " in app/: uv run --group ref python scripts/update_ref.py"
    ),
    "輸出前的檢查沒有通過（{count} 項，例：{first}）；沒有寫出對照表，明細見 {path}": (
        "Pre-output checks failed ({count} issues, e.g. {first}); the table was not written. "
        "Details: {path}"
    ),
    "輸出前的檢查沒有通過：{count} 項": "Pre-output checks failed: {count} issues",
    "輸出的中文名": "Output Chinese name",
    "輸出的舊表列（全部保留，正規化後重複者除外）：{count}": (
        "Old table rows written (all kept except duplicates after normalization): {count}"
    ),
    "輸出的科": "Output family",
    "這次有查詢 ECoF（--fetch-ecof）。": "ECoF was queried in this run (--fetch-ecof).",
    "ECoF 的紀錄有 {count} 個學名取自屬頁（一個屬一個請求），其中 {synonyms} 個判定為異名、沒有逐一按種查詢確認。": "{count} names take their ECoF records from genus pages (one request per genus); {synonyms} of them are judged synonyms without a per-species query to confirm.",
    "這次沒有查詢 ECoF，只用既有快取。": "ECoF was not queried in this run; only the existing cache was used.",
    "；": "; ",
}
