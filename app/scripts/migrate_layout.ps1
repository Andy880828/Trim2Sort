<#
舊版 (5.0 以前) 的資料夾結構轉成新版: 程式本體收進 app\, 對照表放 ref\。
由「execute(開啟請按我).bat」在 git pull 之後、發現舊結構殘留時呼叫; 可重複執行, 做完再跑不會有任何動作。

只做以下事情, 其餘檔案與資料夾 (app、ref、db-*、README.md、.bat、.git*、使用者自己放的檔案) 一律不碰:
  搬移 (目的地不存在才搬): dependencies\vsearch、dependencies\blast+、dependencies\.download -> app\dependencies\
                          logs -> app\logs (app\logs 已存在時逐檔搬目的地沒有的檔案)
                          docs\custom_ref.xlsx -> ref\custom_ref.xlsx
  刪除 (都可重建): 根目錄的 .venv、.pytest_cache、.ruff_cache、__pycache__,
                  以及舊 src、tests、scripts 底下的 __pycache__
  移除「已經空了」的舊 src、tests、scripts、static、docs、dependencies; 裡面還有檔案的不刪, 列出來給使用者。

前置條件: app\pyproject.toml 存在而根目錄沒有 pyproject.toml (= 新版已拉下來、舊版尚未清理); 不成立就什麼都不做。
任何一步失敗 (例如檔案被占用) 會印出原因、繼續其他步驟, 最後以結束碼 1 結束; .bat 仍會繼續啟動程式。
加上 -WhatIf 只列出會做什麼, 不做任何變動 (測試用)。

為什麼獨立成這支檔案: .bat 在繁體中文 Windows 的主控台 (CP950) 印 UTF-8 中文會變亂碼, PowerShell 不會。
本檔必須以「UTF-8 with BOM」儲存, Windows PowerShell 5.1 才會把它當成 UTF-8 讀取。
語言跟著使用者在程式裡選的 (ui_state.json 的 language, 新舊位置都找); 讀不到就用中文。
#>
[CmdletBinding(SupportsShouldProcess)]
param()

# 預覽由 $dry 自己處理 (訊息才能在地化並列出「會做什麼」); 內部的 cmdlet 不再各自預覽
$dry = [bool]$WhatIfPreference
$WhatIfPreference = $false

$AppDir = Split-Path -Parent $PSScriptRoot
$Root = Split-Path -Parent $AppDir

$Messages = @{
    zh = @{
        Title     = "整理資料夾: 把程式本體收進 app\ (只會做這一次)"
        Preview   = "[預覽] "
        Moved     = "搬移: {0} -> {1}"
        KeepOld   = "目的地已有同名檔案, 保留原檔不動: {0}"
        Deleted   = "刪除 (可重建): {0}"
        Emptied   = "移除空資料夾: {0}"
        Leftover  = "資料夾內還有檔案, 沒有動: {0} (例如 {1})"
        Failed    = "失敗: {0} ({1})"
        Summary   = "完成: 搬移 {0}、刪除 {1}、移除空資料夾 {2}、保留 {3}、失敗 {4}"
        FailNote  = "有 {0} 個項目沒有成功, 通常是檔案被其他程式占用。關閉相關程式後重新執行 .bat 即可。"
        NotNeeded = "資料夾結構已經是新版, 不需要整理。"
    }
    en = @{
        Title     = "Tidying folders: moving the program files into app\ (one time only)"
        Preview   = "[preview] "
        Moved     = "move: {0} -> {1}"
        KeepOld   = "already exists at the destination, left untouched: {0}"
        Deleted   = "delete (can be rebuilt): {0}"
        Emptied   = "remove empty folder: {0}"
        Leftover  = "folder still has files, left untouched: {0} (for example {1})"
        Failed    = "failed: {0} ({1})"
        Summary   = "done: moved {0}, deleted {1}, removed {2} empty folders, kept {3}, failed {4}"
        FailNote  = "{0} item(s) did not succeed, usually because another program is using the file. Close it and run the .bat file again."
        NotNeeded = "The folder layout is already up to date; nothing to do."
    }
}

$language = "zh"
foreach ($statePath in @((Join-Path $AppDir "logs\ui_state.json"), (Join-Path $Root "logs\ui_state.json"))) {
    try {
        if (Test-Path -LiteralPath $statePath) {
            $saved = [string](Get-Content -Raw -Encoding UTF8 -LiteralPath $statePath | ConvertFrom-Json).language
            if ($Messages.ContainsKey($saved)) { $language = $saved }
            break
        }
    } catch {
        # 語言設定讀不到不影響整理, 用預設語言即可
    }
}
$T = $Messages[$language]
$Prefix = if ($dry) { $T.Preview } else { "" }

$n = @{ Moved = 0; Deleted = 0; Emptied = 0; Kept = 0; Failed = 0 }
# 已搬走或已刪除的路徑; 預覽時也靠它判斷「做完之後哪些資料夾會是空的」
$gone = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$leftovers = [System.Collections.Generic.List[string]]::new()

function Get-Rel([string]$Path) {
    if ($Path.StartsWith($Root, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $Path.Substring($Root.Length).TrimStart("\")
    }
    return $Path
}

function Write-Step([string]$Text) { Write-Host ($Prefix + $Text) }

function Write-Failure([string]$Path, $ErrorRecord) {
    $n.Failed++
    Write-Host ($T.Failed -f (Get-Rel $Path), $ErrorRecord.Exception.Message) -ForegroundColor Red
}

function Move-Entry([string]$From, [string]$To) {
    try {
        if (-not $dry) {
            $parent = Split-Path -Parent $To
            if (-not (Test-Path -LiteralPath $parent)) {
                New-Item -ItemType Directory -Path $parent -ErrorAction Stop | Out-Null
            }
            Move-Item -LiteralPath $From -Destination $To -ErrorAction Stop
        }
        [void]$gone.Add($From)
        $n.Moved++
        Write-Step ($T.Moved -f (Get-Rel $From), (Get-Rel $To))
    } catch {
        Write-Failure $From $_
    }
}

function Move-IfAbsent([string]$From, [string]$To) {
    if (-not (Test-Path -LiteralPath $From)) { return }
    if (Test-Path -LiteralPath $To) {
        $n.Kept++
        Write-Step ($T.KeepOld -f (Get-Rel $From))
    } else {
        Move-Entry $From $To
    }
}

function Remove-Entry([string]$Path) {
    try {
        if (-not $dry) { Remove-Item -LiteralPath $Path -Recurse -Force -ErrorAction Stop }
        [void]$gone.Add($Path)
        $n.Deleted++
        Write-Step ($T.Deleted -f (Get-Rel $Path))
    } catch {
        Write-Failure $Path $_
    }
}

# 目的地不存在的項目才搬; 兩邊都是資料夾就往下一層處理, 同名檔案保留原檔
function Merge-Folder([string]$From, [string]$To) {
    if (-not (Test-Path -LiteralPath $To)) {
        Move-Entry $From $To
        return
    }
    foreach ($item in Get-ChildItem -LiteralPath $From -Force) {
        $dest = Join-Path $To $item.Name
        if (-not (Test-Path -LiteralPath $dest)) {
            Move-Entry $item.FullName $dest
        } elseif ($item.PSIsContainer -and (Get-Item -LiteralPath $dest -Force).PSIsContainer) {
            Merge-Folder $item.FullName $dest
        } else {
            $n.Kept++
            Write-Step ($T.KeepOld -f (Get-Rel $item.FullName))
        }
    }
}

# 由內而外只刪「已經空了」的資料夾; 回傳這個資料夾是否已移除 (或預覽時會被移除)
function Remove-EmptyTree([string]$Dir) {
    $left = 0
    foreach ($child in Get-ChildItem -LiteralPath $Dir -Force) {
        if ($gone.Contains($child.FullName)) { continue }
        if ($child.PSIsContainer -and (Remove-EmptyTree $child.FullName)) { continue }
        $left++
        $leftovers.Add((Get-Rel $child.FullName))
    }
    if ($left -gt 0) { return $false }
    try {
        if (-not $dry) { Remove-Item -LiteralPath $Dir -Force -ErrorAction Stop }
        [void]$gone.Add($Dir)
        $n.Emptied++
        Write-Step ($T.Emptied -f (Get-Rel $Dir))
        return $true
    } catch {
        Write-Failure $Dir $_
        return $false
    }
}

if (-not (Test-Path -LiteralPath (Join-Path $AppDir "pyproject.toml")) -or
    (Test-Path -LiteralPath (Join-Path $Root "pyproject.toml"))) {
    Write-Host $T.NotNeeded
    exit 0
}

Write-Host $T.Title

# 1. 搬移使用者機器上才有的東西 (下載的工具、設定與 log、補充表)
foreach ($name in @("vsearch", "blast+", ".download")) {
    Move-IfAbsent (Join-Path $Root "dependencies\$name") (Join-Path $AppDir "dependencies\$name")
}
if (Test-Path -LiteralPath (Join-Path $Root "logs")) {
    Merge-Folder (Join-Path $Root "logs") (Join-Path $AppDir "logs")
    # 逐檔搬完後來源若空了就一起移除 (它是這次搬移的來源, 不是別的東西)
    $oldLogs = Join-Path $Root "logs"
    if ((Test-Path -LiteralPath $oldLogs) -and -not $gone.Contains($oldLogs)) {
        [void](Remove-EmptyTree $oldLogs)
    }
}
Move-IfAbsent (Join-Path $Root "docs\custom_ref.xlsx") (Join-Path $Root "ref\custom_ref.xlsx")

# 2. 刪除可重建的東西
foreach ($name in @(".venv", ".pytest_cache", ".ruff_cache", "__pycache__")) {
    $path = Join-Path $Root $name
    if (Test-Path -LiteralPath $path) { Remove-Entry $path }
}
foreach ($name in @("src", "tests", "scripts")) {
    $dir = Join-Path $Root $name
    if (-not (Test-Path -LiteralPath $dir)) { continue }
    $caches = @(Get-ChildItem -LiteralPath $dir -Recurse -Force -Directory -Filter "__pycache__")
    foreach ($cache in $caches) {
        if (Test-Path -LiteralPath $cache.FullName) { Remove-Entry $cache.FullName }
    }
}

# 3. 舊資料夾搬空了就移除; 還有檔案的不動, 最後列出來
foreach ($name in @("src", "tests", "scripts", "static", "docs", "dependencies")) {
    $dir = Join-Path $Root $name
    if (-not (Test-Path -LiteralPath $dir)) { continue }
    $leftovers.Clear()
    if (-not (Remove-EmptyTree $dir) -and $leftovers.Count -gt 0) {
        $n.Kept++
        Write-Host ($T.Leftover -f (Get-Rel $dir), $leftovers[0]) -ForegroundColor Yellow
    }
}

Write-Host ($T.Summary -f $n.Moved, $n.Deleted, $n.Emptied, $n.Kept, $n.Failed)
if ($n.Failed -gt 0) {
    Write-Host ($T.FailNote -f $n.Failed) -ForegroundColor Yellow
    exit 1
}
exit 0
