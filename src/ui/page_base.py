"""分析頁與外殼之間的介面

The contract between an analysis page and the main window (shell).

頁面 (NGS / Sanger) 繼承 AnalysisPageBase, 只透過 Shell 與外殼溝通; 外殼只透過下列訊號與方法
操作頁面, 不碰頁面內部的元件。
"""

from typing import ClassVar, Protocol

from PySide6.QtCore import Signal
from PySide6.QtWidgets import QWidget

from src.utils.tools import ToolStatus


class Shell(Protocol):
    """外殼提供給頁面的功能 (實作者是 MainWindow)"""

    def toast(self, text: str) -> None:
        """在狀態列右側顯示一則短暫提示 (text 呼叫端已翻譯)"""
        ...

    def show_log(self) -> None:
        """展開 Log 面板"""
        ...

    def copy_diagnostics(self) -> None:
        """複製診斷資訊到剪貼簿並提示 (失敗時外殼自己跳錯誤框)"""
        ...

    def current_ref_path(self) -> str:
        """目前使用的中文名對照表路徑 (自動選擇或使用者「更換」後的); 找不到時為空字串"""
        ...

    def tool_statuses(self) -> list[ToolStatus]:
        """啟動檢查取得的工具狀態 (不重新檢查)"""
        ...

    def open_guide(self) -> None:
        """開啟使用說明視窗"""
        ...


class AnalysisPageBase(QWidget):
    """分析頁基底類別

    子類別必須設定 mode_key 並實作 mode_title / is_running / request_stop /
    on_other_mode_running / on_ref_changed。

    訊號:
        running_changed(bool): 分析開始 (True) 或徹底結束 (False, 含取消與失敗)。
        progress_changed(object): 0 到 1 的完成比例, 或 None (無法估計); 只在執行中發送。
        finished(bool): 分析結束時發送一次; 引數為 True 代表使用者需要被提醒 (外殼會閃爍工作列),
            取消時用 False。
    """

    # 類型代碼 (與 ui_state 的 section 相同): "ngs" 或 "sanger"
    mode_key: ClassVar[str] = ""

    running_changed = Signal(bool)
    progress_changed = Signal(object)
    finished = Signal(bool)

    def __init__(self, shell: Shell, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.shell = shell

    def mode_title(self) -> str:
        """類型名稱 (已翻譯), 用於視窗標題與 tooltip"""
        raise NotImplementedError

    def is_running(self) -> bool:
        """這一頁是否正在分析 (含已要求取消但尚未結束)"""
        raise NotImplementedError

    def request_stop(self) -> None:
        """要求取消分析 (關視窗時由外殼呼叫); 不在分析中時不做事"""
        raise NotImplementedError

    def on_other_mode_running(self, mode_title: str | None) -> None:
        """另一頁開始 (給名稱) 或結束 (None) 分析; 頁面據此停用開始鍵並顯示原因"""
        raise NotImplementedError

    def on_ref_changed(self) -> None:
        """外殼的「目前對照表」變了 (更換或補充表重建); 頁面需要時自行重讀 shell.current_ref_path()"""
        raise NotImplementedError
