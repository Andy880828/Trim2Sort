<#
找不到 Git 時由「execute(開啟請按我).bat」呼叫: 說明原因、嘗試自動安裝, 不行就開啟下載頁面。

為什麼獨立成這支檔案: .bat 在繁體中文 Windows 的主控台 (CP950) 印 UTF-8 中文會變亂碼,
PowerShell 直接以 Unicode 寫到主控台就不會。本檔必須以「UTF-8 with BOM」儲存,
Windows PowerShell 5.1 才會把它當成 UTF-8 讀取。

結束碼: 0 = Git 已安裝完成 (需重新執行 .bat 讓 PATH 生效), 1 = 需要使用者手動安裝。
加上 -WhatIf 只顯示會做什麼, 不真的安裝或開啟瀏覽器 (測試用)。
#>
[CmdletBinding(SupportsShouldProcess)]
param()

$GitDownloadUrl = "https://git-scm.com/download/win"

Write-Host ""
Write-Host "============================================================" -ForegroundColor Yellow
Write-Host " 這台電腦還沒有安裝 Git" -ForegroundColor Yellow
Write-Host " Trim2Sort 靠 Git 取得更新, 沒有它就無法確定執行的是最新版本," -ForegroundColor Yellow
Write-Host " 所以在裝好之前不會啟動。" -ForegroundColor Yellow
Write-Host "============================================================" -ForegroundColor Yellow
Write-Host ""

$installed = $false
if (Get-Command winget -ErrorAction SilentlyContinue) {
    Write-Host "正在用 Windows 內建的 winget 自動安裝 Git (可能會跳出要求權限的視窗, 請按「是」)..."
    if ($PSCmdlet.ShouldProcess("Git.Git", "winget install")) {
        winget install --id Git.Git -e --source winget --accept-package-agreements --accept-source-agreements
        $installed = ($LASTEXITCODE -eq 0)
        if (-not $installed) {
            Write-Host "自動安裝沒有成功 (winget 結束碼 $LASTEXITCODE), 請改用下面的方式手動安裝。" -ForegroundColor Red
        }
    }
} else {
    Write-Host "這台電腦沒有 winget, 無法自動安裝。"
}

Write-Host ""
if ($installed) {
    Write-Host "Git 安裝完成。" -ForegroundColor Green
    Write-Host "請關閉這個視窗, 再重新執行「execute(開啟請按我).bat」。" -ForegroundColor Green
    exit 0
}

Write-Host "請手動安裝 Git:"
Write-Host "  1. 到這個網址下載 (已經幫你打開瀏覽器): $GitDownloadUrl"
Write-Host "  2. 執行下載的安裝檔, 所有選項都用預設值, 一路按 Next 到結束"
Write-Host "  3. 關閉這個視窗, 再重新執行「execute(開啟請按我).bat」"
if ($PSCmdlet.ShouldProcess($GitDownloadUrl, "開啟瀏覽器")) {
    Start-Process $GitDownloadUrl
}
exit 1
