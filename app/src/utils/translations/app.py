"""英文翻譯: src/ui/ 外殼 (主視窗、側邊欄、共用元件、Log 面板、背景工作)

同一個中文鍵只能出現在一個翻譯檔 (tests/test_i18n.py 會檢查)。
"""

APP: dict[str, str] = {
    "{mode} - {title}": "{mode} - {title}",
    "{mode} 分析進行中": "{mode} analysis running",
    "{percent}% · {mode} - {title}": "{percent}% · {mode} - {title}",
    "中文名對照表": "Chinese name table",
    "停止並關閉": "Stop and close",
    "分析進行中不能切換語言": "The language cannot be changed during an analysis",
    "只顯示最近 {count} 行，完整紀錄在 app/logs/trim2sort.log": "Showing the last {count} lines; the full log is in app/logs/trim2sort.log",
    "尚未選擇": "Not selected",
    "工具": "Tools",
    "工具檢查失敗：{names}": "Tool check failed: {names}",
    "工具自動下載失敗，使用中的版本可能與清單不同": "Automatic tool download failed; the version in use may differ from the list",
    "已 {days} 天未更新": "Not updated for {days} days",
    "已建立補充表": "Supplement table created",
    "已複製診斷資訊": "Diagnostics copied",
    "找不到對照表": "No table found",
    "結果不會有中文名": "Results will lack Chinese names",
    "收合": "Hide",
    "改用手動選擇的對照表：{path}": "Using the manually chosen table: {path}",
    "更換": "Change",
    "沒有產生日期": "No generation date",
    "無法建立：\n{path}\n\n{error}": "Cannot create:\n{path}\n\n{error}",
    "無法建立補充表": "Cannot create the supplement table",
    "無法建立補充表：{path}": "Cannot create the supplement table: {path}",
    "無法開啟 log 檔 {path}：{error}": "Cannot open the log file {path}: {error}",
    "產生於 {date}": "Generated {date}",
    "繼續分析": "Keep running",
    "背景工作的接收端已關閉，略過訊息：{kind}": "The background task's receiver is closed; message skipped: {kind}",
    "補充表": "Supplement",
    "複製": "Copy",
    "視窗已關閉，等待背景工作結束後才會結束程式": "Window closed; waiting for background work to finish before exiting",
    "詳細": "Details",
    "超過一年沒有重新產生，對不上的物種會變多。更新方式見使用說明。": "Over a year old; more species will go unmatched. See the guide to update it.",
    "這次不再顯示": "Hide for this session",
    "開啟 log 檔": "Open log file",
    "關閉視窗會在目前這一步結束後停止分析，輸出資料夾會留下未完成的檔案。": "Closing the window stops the analysis after the current step; the output folder will keep unfinished files.",
    "介面記錄的視窗位置不完整或型別不對，略過：{value!r}": "The saved window position is incomplete or has the wrong type, ignored: {value!r}",
    "未處理的例外": "Unhandled exception",
    "切換到 {mode}": "Switch to {mode}",
    "語言": "Language",
    "工具正常：{names}": "Tools OK: {names}",
    "Trim2Sort {label}": "Trim2Sort {label}",
    "顯示 Log": "Show Log",
    "工具：檢查中": "Tools: checking",
    "這個平台（{platform}）沒有提供 {name} 的自動下載，請自行安裝，並用環境變數 {env} 或系統 PATH 指定。": (
        "No automatic download is provided for {name} on this platform ({platform}). "
        "Install it yourself and point to it with the environment variable {env} or the system PATH."
    ),
    "{name}：這個平台（{platform}）沒有提供自動下載，請自行安裝並用環境變數或系統 PATH 指定": (
        "{name}: no automatic download is provided on this platform ({platform}); "
        "install it yourself and point to it with an environment variable or the system PATH"
    ),
    "{suffix} 啟動檔": "{suffix} launcher",
    "tools.toml：packages.{name}.platforms 不可為空": "tools.toml: packages.{name}.platforms must not be empty",
    'tools.toml：tools.{name} 的執行檔不在 packages.{package}.platforms.{platform}.files 內（要在該檔案加上 tool = "{name}"）': (
        "tools.toml: the executable of tools.{name} is not in packages.{package}.platforms.{platform}.files "
        '(add tool = "{name}" to that file entry)'
    ),
}
