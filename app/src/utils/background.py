"""分析執行的共用型別 (進度回報、取消、開始前的檢查失敗)

Shared types for running an analysis: progress reporting, cancellation, preflight failure.

NGS 與 Sanger 的流程都不依賴任何介面; 介面自己決定在哪個執行緒呼叫 run(), 並把進度轉回主執行緒。
"""

from typing import Protocol


class ProgressReporter(Protocol):
    """回報進度的函式: 文字說明, 以及完成比例 (0 到 1; None 表示這一步無法估計)"""

    def __call__(self, text: str, fraction: float | None = None) -> None: ...


class TaskCancelled(Exception):
    """工作被使用者取消"""


class PreflightError(Exception):
    """開始分析前的檢查沒過; 介面把 message 顯示在 field 對應的欄位下方

    field: "database" | "samples" | "outputs" | "tools" | "general"
    title: 短標題
    message: 完整說明 (可多行)
    """

    def __init__(self, field: str, title: str, message: str) -> None:
        super().__init__(message)
        self.field = field
        self.title = title
        self.message = message
