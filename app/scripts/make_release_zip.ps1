<#
發布用: 從 GitHub 上已經 push 的分支, 做一份「含 .git 的 ZIP」給沒有用 git clone 的人下載。

為什麼 ZIP 要含 .git: 啟動檔每次啟動都用 git pull 更新程式。解壓縮後的資料夾若不是 git 倉庫,
每次啟動都會顯示「更新失敗, 啟動的是舊版」。含 .git 的 ZIP 等於幫使用者先 clone 好,
兩種取得方式 (ZIP、git clone) 拿到的資料夾完全相同, 之後都會自動更新。

為什麼不直接壓縮開發用的資料夾: 那裡有下載的工具、虛擬環境、紀錄檔與完整的版本歷史。
這支腳本另外做一次淺層 clone (只有最新一版), 所以 ZIP 很小, 內容也只有 git 追蹤的檔案。

為什麼不用 Compress-Archive: 它會略過隱藏的項目, 而 .git 在 Windows 是隱藏資料夾。

ZIP 只給 Windows 使用者: ZIP 不保存 Linux / macOS 的執行權限, 解壓縮後 execute.sh 與
execute.command 不能直接執行, git 也會把它們當成被修改過。macOS 與 Linux 請用 git clone。

用法 (在 Trim2Sort 資料夾底下):
    powershell -NoProfile -ExecutionPolicy Bypass -File app\scripts\make_release_zip.ps1
    powershell -NoProfile -ExecutionPolicy Bypass -File app\scripts\make_release_zip.ps1 -OutDir D:\release

參數:
    -OutDir  ZIP 放哪裡 (預設: 桌面)
    -Branch  要發布的分支 (預設: main)
    -Url     從哪裡 clone (預設: 這個倉庫的 origin)。只有測試時才需要指定;
             指定之後不檢查「本機與 origin 相同」, ZIP 裡記的更新來源也會是這個網址。

本檔必須以「UTF-8 with BOM」儲存, Windows PowerShell 5.1 才會把它當成 UTF-8 讀取。
結束碼: 0 = ZIP 已產生並通過檢查; 1 = 沒有產生 (原因會印出來)。
#>
[CmdletBinding()]
param(
    [string]$OutDir = [Environment]::GetFolderPath("Desktop"),
    [string]$Branch = "main",
    [string]$Url = ""
)

$ErrorActionPreference = "Stop"

function Stop-Release([string]$Message) {
    Write-Host ""
    Write-Host "沒有產生 ZIP：$Message" -ForegroundColor Red
    exit 1
}

function Invoke-Git {
    # 執行 git 並回傳輸出; 失敗時停止 (原生指令的結束碼不會自己變成例外)
    param([Parameter(ValueFromRemainingArguments = $true)][string[]]$GitArgs)
    $output = & git @GitArgs
    if ($LASTEXITCODE -ne 0) {
        Stop-Release ("git " + ($GitArgs -join " ") + " 失敗 (結束碼 $LASTEXITCODE)")
    }
    return $output
}

if (-not (Get-Command git -ErrorAction SilentlyContinue)) { Stop-Release "找不到 git" }

$Root = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
if (-not (Test-Path (Join-Path $Root ".git"))) { Stop-Release "$Root 不是 git 倉庫" }
if (-not (Test-Path $OutDir)) { Stop-Release "輸出資料夾不存在：$OutDir" }

$versionLine = Get-Content (Join-Path $Root "app\pyproject.toml") | Where-Object { $_ -match '^version\s*=\s*"(.+)"' } | Select-Object -First 1
if (-not $versionLine) { Stop-Release "app\pyproject.toml 裡找不到 version" }
$Version = [regex]::Match($versionLine, '"(.+)"').Groups[1].Value

$testing = $Url -ne ""
if (-not $testing) {
    $Url = (Invoke-Git -C $Root remote get-url origin | Select-Object -First 1)
    Write-Host "檢查 $Branch 是否已經 push 到 $Url ..."
    Invoke-Git -C $Root fetch --quiet origin $Branch | Out-Null
    $local = (Invoke-Git -C $Root rev-parse $Branch | Select-Object -First 1)
    $remote = (Invoke-Git -C $Root rev-parse "origin/$Branch" | Select-Object -First 1)
    if ($local -ne $remote) {
        Stop-Release "本機的 $Branch ($($local.Substring(0, 7))) 與 origin/$Branch ($($remote.Substring(0, 7))) 不同。先 push (或 pull) 再做 ZIP：ZIP 的內容來自 GitHub, 不是這個資料夾。"
    }
} else {
    Write-Host "測試模式：從 $Url clone, 不檢查是否已 push。" -ForegroundColor Yellow
}

$Work = Join-Path ([IO.Path]::GetTempPath()) ("trim2sort_release_" + [Guid]::NewGuid().ToString("N").Substring(0, 8))
$Zip = Join-Path $OutDir "Trim2Sort-$Version.zip"
$ok = $false
try {
    New-Item -ItemType Directory -Force (Join-Path $Work "pack") | Out-Null
    $Clone = Join-Path $Work "pack\Trim2Sort"
    Write-Host "從 $Url 取得 $Branch 的最新一版 ..."
    Invoke-Git clone --quiet --depth 1 --branch $Branch $Url $Clone | Out-Null
    $head = (Invoke-Git -C $Clone rev-parse HEAD | Select-Object -First 1)
    $tracked = @(Invoke-Git -C $Clone ls-files).Count
    $clonePyproject = Join-Path $Clone "app\pyproject.toml"
    if (-not (Test-Path $clonePyproject)) {
        Stop-Release "$Url 的 $Branch 沒有 app\pyproject.toml (還是 5.0 以前的資料夾結構)。要發布的版本還沒合併到 $Branch 並 push。"
    }
    $cloneVersionLine = Get-Content $clonePyproject | Where-Object { $_ -match '^version\s*=' } | Select-Object -First 1
    if ($cloneVersionLine -ne $versionLine) {
        Stop-Release "$Url 的 $Branch 版本號是 ($cloneVersionLine), 這個資料夾目前是 ($versionLine)。先切到 $Branch 並確認要發布的版本已經 push。"
    }

    Write-Host "壓縮 ..."
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    if (Test-Path $Zip) { Remove-Item -Force $Zip -Confirm:$false }
    [IO.Compression.ZipFile]::CreateFromDirectory($Clone, $Zip, [IO.Compression.CompressionLevel]::Optimal, $true)

    # 把關: 解壓縮到另一個位置, 確認使用者拿到的資料夾是完整、乾淨、可以更新的 git 倉庫
    Write-Host "解壓縮檢查 ..."
    $Check = Join-Path $Work "check"
    [IO.Compression.ZipFile]::ExtractToDirectory($Zip, $Check)
    $Unzipped = Join-Path $Check "Trim2Sort"
    foreach ($name in @(".git", "app", "ref", "README.md", "execute(開啟請按我).bat")) {
        if (-not (Test-Path -LiteralPath (Join-Path $Unzipped $name))) { Stop-Release "ZIP 裡少了 $name" }
    }
    $checkHead = (Invoke-Git -C $Unzipped rev-parse HEAD | Select-Object -First 1)
    if ($checkHead -ne $head) { Stop-Release "解壓縮後的版本 ($checkHead) 與 clone 的 ($head) 不同" }
    $dirty = @(Invoke-Git -C $Unzipped status --porcelain)
    if ($dirty.Count -ne 0) { Stop-Release ("解壓縮後 git 認為有檔案被改過：" + ($dirty -join "; ")) }
    $checkTracked = @(Invoke-Git -C $Unzipped ls-files).Count
    if ($checkTracked -ne $tracked) { Stop-Release "解壓縮後追蹤的檔案數 ($checkTracked) 與 clone 的 ($tracked) 不同" }
    $origin = (Invoke-Git -C $Unzipped remote get-url origin | Select-Object -First 1)
    if ($origin -ne $Url) { Stop-Release "解壓縮後的更新來源是 $origin, 不是 $Url" }
    $ok = $true
} finally {
    if (Test-Path $Work) { Remove-Item -Recurse -Force $Work -Confirm:$false -ErrorAction SilentlyContinue }
    if (-not $ok -and (Test-Path $Zip)) { Remove-Item -Force $Zip -Confirm:$false -ErrorAction SilentlyContinue }
}

$size = [math]::Round((Get-Item $Zip).Length / 1MB, 1)
$hash = (Get-FileHash -Algorithm SHA256 $Zip).Hash.ToLower()
Write-Host ""
Write-Host "ZIP 已產生並通過檢查" -ForegroundColor Green
Write-Host "  檔案      $Zip"
Write-Host "  大小      $size MB"
Write-Host "  版本      $Version ($($head.Substring(0, 7)), 分支 $Branch)"
Write-Host "  檔案數    $tracked"
Write-Host "  更新來源  $Url"
Write-Host "  SHA256    $hash"
if ($testing) { Write-Host "  這是測試用的 ZIP (更新來源不是 GitHub), 不要發布。" -ForegroundColor Yellow }
exit 0
