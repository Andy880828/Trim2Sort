<#
找不到 Git 時由「execute(開啟請按我).bat」呼叫: 說明原因、嘗試自動安裝, 不行就開啟下載頁面。

為什麼獨立成這支檔案: .bat 在繁體中文 Windows 的主控台 (CP950) 印 UTF-8 中文會變亂碼,
PowerShell 直接以 Unicode 寫到主控台就不會。本檔必須以「UTF-8 with BOM」儲存,
Windows PowerShell 5.1 才會把它當成 UTF-8 讀取。

語言跟著使用者在程式裡選的 (logs\ui_state.json 的 language); 讀不到就用中文。

結束碼: 0 = Git 已安裝完成 (需重新執行 .bat 讓 PATH 生效), 1 = 需要使用者手動安裝。
加上 -WhatIf 只顯示會做什麼, 不真的安裝或開啟瀏覽器 (測試用)。
#>
[CmdletBinding(SupportsShouldProcess)]
param()

$GitDownloadUrl = "https://git-scm.com/download/win"

$Messages = @{
    zh = @{
        Title        = " 這台電腦還沒有安裝 Git"
        Why1         = " Trim2Sort 靠 Git 取得更新, 沒有它就無法確定執行的是最新版本,"
        Why2         = " 所以在裝好之前不會啟動。"
        Installing   = "正在用 Windows 內建的 winget 自動安裝 Git (可能會跳出要求權限的視窗, 請按「是」)..."
        InstallFail  = "自動安裝沒有成功 (winget 結束碼 {0}), 請改用下面的方式手動安裝。"
        NoWinget     = "這台電腦沒有 winget, 無法自動安裝。"
        Done         = "Git 安裝完成。"
        Rerun        = "請關閉這個視窗, 再重新執行「execute(開啟請按我).bat」。"
        Manual       = "請手動安裝 Git:"
        Step1        = "  1. 到這個網址下載 (已經幫你打開瀏覽器): {0}"
        Step2        = "  2. 執行下載的安裝檔, 所有選項都用預設值, 一路按 Next 到結束"
        Step3        = "  3. 關閉這個視窗, 再重新執行「execute(開啟請按我).bat」"
    }
    en = @{
        Title        = " Git is not installed on this computer"
        Why1         = " Trim2Sort uses Git to get updates. Without it there is no way to be sure"
        Why2         = " you are running the latest version, so it will not start until Git is installed."
        Installing   = "Installing Git with winget (a permission prompt may appear - choose Yes)..."
        InstallFail  = "Automatic installation failed (winget exit code {0}). Please install it manually as described below."
        NoWinget     = "winget is not available on this computer, so Git cannot be installed automatically."
        Done         = "Git has been installed."
        Rerun        = "Close this window, then run the .bat file again."
        Manual       = "Please install Git manually:"
        Step1        = "  1. Download it from this page (already opened in your browser): {0}"
        Step2        = "  2. Run the installer and keep every default option (click Next until it finishes)"
        Step3        = "  3. Close this window, then run the .bat file again"
    }
}

$language = "zh"
try {
    $statePath = Join-Path $PSScriptRoot "..\logs\ui_state.json"
    if (Test-Path $statePath) {
        $saved = (Get-Content -Raw -Encoding UTF8 $statePath | ConvertFrom-Json).language
        if ($Messages.ContainsKey([string]$saved)) { $language = [string]$saved }
    }
} catch {
    # 語言設定讀不到不影響安裝引導, 用預設語言即可
}
$T = $Messages[$language]

Write-Host ""
Write-Host "============================================================" -ForegroundColor Yellow
Write-Host $T.Title -ForegroundColor Yellow
Write-Host $T.Why1 -ForegroundColor Yellow
Write-Host $T.Why2 -ForegroundColor Yellow
Write-Host "============================================================" -ForegroundColor Yellow
Write-Host ""

$installed = $false
if (Get-Command winget -ErrorAction SilentlyContinue) {
    Write-Host $T.Installing
    if ($PSCmdlet.ShouldProcess("Git.Git", "winget install")) {
        winget install --id Git.Git -e --source winget --accept-package-agreements --accept-source-agreements
        $installed = ($LASTEXITCODE -eq 0)
        if (-not $installed) {
            Write-Host ($T.InstallFail -f $LASTEXITCODE) -ForegroundColor Red
        }
    }
} else {
    Write-Host $T.NoWinget
}

Write-Host ""
if ($installed) {
    Write-Host $T.Done -ForegroundColor Green
    Write-Host $T.Rerun -ForegroundColor Green
    exit 0
}

Write-Host $T.Manual
Write-Host ($T.Step1 -f $GitDownloadUrl)
Write-Host $T.Step2
Write-Host $T.Step3
if ($PSCmdlet.ShouldProcess($GitDownloadUrl, "open browser")) {
    Start-Process $GitDownloadUrl
}
exit 1
