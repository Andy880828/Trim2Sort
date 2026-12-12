"""分析頁與外殼之間的介面

The contract between an analysis page and the main window (shell).

頁面 (NGS / Sanger) 繼承 AnalysisPageBase, 只透過 Shell 與外殼溝通; 外殼只透過下列訊號與方法
操作頁面, 不碰頁面內部的元件。

外殼擁有: 側邊欄 (導覽、蝦虎與泡泡、頁尾)、工作區標頭、橫幅區、可捲動的內容區、Log 面板、底部容器。
頁面擁有: 兩個分頁的內容、底部列 (動作列) 的內容、蝦虎此刻的神情與句子、標頭右側的事實文字。
頁面不放任何角色、插圖或泡泡 (蝦虎只住在側邊欄, 句子由 say() 提供)。
"""

from dataclasses import dataclass
from datetime import datetime
from enum import StrEnum
from pathlib import Path
from typing import ClassVar, Protocol

from PySide6.QtCore import Signal
from PySide6.QtWidgets import QLabel, QVBoxLayout, QWidget

from src.ui import tokens
from src.ui.fish_lines import Mood, Say, line_text
from src.utils.excel_utils import REF_STALE_AFTER_DAYS
from src.utils.i18n import tr
from src.utils.tools import ToolStatus

# 類型代碼 → 專有名詞 (標頭路徑的第一段; 兩種語言相同, 不翻譯)
MODE_NAMES = {"ngs": "NGS", "sanger": "Sanger"}

# 分頁代碼 (導覽項目與標頭路徑的第二段)
TAB_ANALYSIS = "analysis"
TAB_RESULTS = "results"


@dataclass(frozen=True)
class TabSpec:
    """側邊欄的一個導覽項目 (頁面的一個分頁); label 呼叫端已翻譯

    count 不是 None 時顯示在項目右側的灰字 (結果的樣本數); enabled=False 時項目停用
    (沒有結果、執行中)。
    """

    key: str
    label: str
    count: int | None = None
    enabled: bool = True


# --- 對照表狀態 (外殼判斷, 頁面顯示在「分析設定」的對照表列) ---


class RefState(StrEnum):
    """對照表狀態 (決定圓點顏色與文字)"""

    OK = "ok"
    STALE = "stale"
    UNDATED = "undated"
    MISSING = "missing"


@dataclass(frozen=True)
class RefStatus:
    """對照表列要顯示的內容 (已翻譯)

    text 是狀態短語 (例如「產生於 2026-12-09」「已 700 天未更新」「找不到對照表」),
    second_line 是可選的補充 (找不到時是後果說明), tooltip 是完整說明 (被省略時才顯示),
    filename 是檔名 (找不到時為空), manual 表示使用者手動更換過。
    """

    state: RefState
    text: str
    second_line: str | None
    tooltip: str | None
    filename: str = ""
    manual: bool = False


# 狀態 → 圓點顏色 (唯一決定點)
REF_DOT_COLORS: dict[RefState, str] = {
    RefState.OK: tokens.SUCCESS,
    RefState.STALE: tokens.WARNING,
    RefState.UNDATED: tokens.TEXT_FAINT,
    RefState.MISSING: tokens.ERROR,
}


def classify_ref(
    path: str, generated_at: datetime | None, today: datetime | None = None, manual: bool = False
) -> RefStatus:
    """判斷對照表狀態: 路徑空白或檔案不在 → 找不到; 沒有日期 → 無日期; 超過 REF_STALE_AFTER_DAYS → 過期"""
    if not path or not Path(path).is_file():
        return RefStatus(RefState.MISSING, tr("找不到對照表"), tr("結果不會有中文名"), None)
    name = Path(path).name
    if generated_at is None:
        return RefStatus(RefState.UNDATED, tr("沒有產生日期"), None, None, name, manual)
    date_text = tr("產生於 {date}", date=generated_at.strftime("%Y-%m-%d"))
    age = ((today or datetime.now()) - generated_at).days
    if age > REF_STALE_AFTER_DAYS:
        return RefStatus(
            RefState.STALE,
            tr("已 {days} 天未更新", days=age),
            date_text,
            tr("超過一年沒有重新產生, 對不上的物種會變多。更新方式見使用說明。"),
            name,
            manual,
        )
    return RefStatus(RefState.OK, date_text, None, None, name, manual)


class Shell(Protocol):
    """外殼提供給頁面的功能 (實作者是 MainWindow)"""

    def show_log(self) -> None:
        """開關 Log 面板 (已開就收合)"""
        ...

    def copy_diagnostics(self) -> None:
        """複製診斷資訊到剪貼簿並在目前頁面顯示提示 (失敗時外殼自己跳錯誤框)"""
        ...

    def current_ref_path(self) -> str:
        """目前使用的中文名對照表路徑 (自動選擇或使用者「更換」後的); 找不到時為空字串"""
        ...

    def ref_status(self) -> RefStatus:
        """目前對照表的狀態 (外殼判斷; 更換對照表後會變)"""
        ...

    def change_ref(self) -> None:
        """跳出檔案選擇框更換對照表; 選定後外殼會呼叫每一頁的 on_ref_changed()"""
        ...

    def open_supplement(self) -> None:
        """用預設程式開啟補充表 (不存在就先建立空表)"""
        ...

    def supplement_count(self) -> int | None:
        """補充表的筆數; None 代表查不到 (檔案不存在或讀不出來), 與 0 筆是不同的狀態"""
        ...

    def tool_statuses(self) -> list[ToolStatus]:
        """啟動檢查取得的工具狀態 (不重新檢查)"""
        ...

    def open_guide(self) -> None:
        """開啟使用說明視窗"""
        ...

    def is_compact(self) -> bool:
        """目前是否為緊湊模式 (內容可視高 < SIZE["compact_below"])"""
        ...


class AnalysisPageBase(QWidget):
    """分析頁基底類別

    子類別必須設定 mode_key 並實作下列方法; 方法的呼叫時機寫在各自的 docstring。

    訊號:
        running_changed(bool): 分析開始 (True) 或徹底結束 (False, 含取消與失敗)。
        progress_changed(object): 0 到 1 的完成比例, 或 None (無法估計); 只在執行中發送。
        finished(bool): 分析結束時發送一次; 引數為 True 代表使用者需要被提醒 (外殼會閃爍工作列),
            取消時用 False。
        tabs_changed(): tabs() 的內容或目前分頁改變 (結果出現、執行中停用結果、頁面自己切分頁)。
        header_changed(): header_fact() 的內容改變。
        say_changed(): say() 的內容改變 (蝦虎換神情或換句)。
    """

    # 類型代碼: "ngs" 或 "sanger"
    mode_key: ClassVar[str] = ""

    running_changed = Signal(bool)
    progress_changed = Signal(object)
    finished = Signal(bool)
    tabs_changed = Signal()
    header_changed = Signal()
    say_changed = Signal()

    def __init__(self, shell: Shell, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.shell = shell

    # --- 側邊欄與標頭 ---

    def mode_title(self) -> str:
        """類型名稱 (已翻譯, 例如「NGS 分析」): 側邊欄的模式標題、視窗標題"""
        raise NotImplementedError

    def tabs(self) -> list[TabSpec]:
        """側邊欄導覽項目 (依顯示順序); 標頭路徑的第二段取目前分頁的 label"""
        raise NotImplementedError

    def current_tab(self) -> str:
        """目前分頁的 key"""
        raise NotImplementedError

    def set_current_tab(self, key: str) -> None:
        """外殼在使用者點側邊欄項目時呼叫; 只會傳入 enabled 的分頁。頁面切換後要發 tabs_changed"""
        raise NotImplementedError

    def header_fact(self) -> str:
        """標頭右側的一項事實文字 (已翻譯: 參數摘要、已執行時間、用時); 沒有時回傳空字串"""
        raise NotImplementedError

    # --- 工作區 ---

    def content_width(self) -> int:
        """目前分頁的內容欄最寬值 (SIZE["col_form"] 或 SIZE["col_wide"]); 外殼取 min(它, 工作區寬 - 48)"""
        raise NotImplementedError

    def bottom_bar(self) -> QWidget:
        """要放進外殼底部容器的動作列元件 (只回傳同一個元件; 頁面自己依分頁與狀態切換內容)

        外殼給它的寬度是內容欄寬 (左右緣對齊內容欄), 高 SIZE["bar_h"] - 1。
        """
        raise NotImplementedError

    def say(self) -> Say:
        """蝦虎此刻的神情與句子 (fish_lines.Say); 改變時發 say_changed"""
        raise NotImplementedError

    def set_compact(self, compact: bool) -> None:
        """緊湊模式切換 (外殼在內容可視高跨過 SIZE["compact_below"] 時呼叫, 每頁都會收到)"""
        raise NotImplementedError

    def show_toast(self, text: str) -> None:
        """在動作列左側顯示短暫提示 (text 呼叫端已翻譯; 外殼的訊息也走這裡)"""
        raise NotImplementedError

    # --- 執行 ---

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
        """外殼的「目前對照表」變了 (更換或補充表重建); 頁面需要時自行重讀 shell.ref_status()"""
        raise NotImplementedError


class PlaceholderPage(AnalysisPageBase):
    """最小的頁面替身 (兩個分頁、一行標題、空的底部列、固定的 say()), 只給外殼的測試用

    tests/conftest.py 在外殼測試裡把它換進主視窗, 用 set_* 方法操作它的狀態; 它不做任何分析。
    真正的頁面是 ngs_page.NgsPage 與 sanger_page.SangerPage。
    """

    title_text: ClassVar[str] = "Placeholder page"
    mode_name: ClassVar[str] = ""  # 專有名詞 (NGS / Sanger)

    def __init__(self, shell: Shell, parent: QWidget | None = None) -> None:
        super().__init__(shell, parent)
        self._tab = TAB_ANALYSIS
        self._running = False
        self._result_count: int | None = None
        self._fact = ""
        self._say = Say(Mood.IDLE, "blank-1", line_text("blank-1"))
        self._compact = False
        self._width = tokens.SIZE["col_form"]
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, tokens.SPACE["xxl"], 0, tokens.SPACE["xxl"])
        self.title_label = QLabel(self.title_text)
        layout.addWidget(self.title_label)
        layout.addStretch(1)
        self._bar = QWidget()
        self.toasts: list[str] = []

    def mode_title(self) -> str:
        return tr("{mode} 分析", mode=self.mode_name)

    def tabs(self) -> list[TabSpec]:
        has_results = self._result_count is not None and not self._running
        return [
            TabSpec(TAB_ANALYSIS, tr("分析")),
            TabSpec(TAB_RESULTS, tr("結果"), self._result_count, has_results),
        ]

    def current_tab(self) -> str:
        return self._tab

    def set_current_tab(self, key: str) -> None:
        self._tab = key
        self._width = tokens.SIZE["col_wide" if key == TAB_RESULTS else "col_form"]
        self.tabs_changed.emit()

    def header_fact(self) -> str:
        return self._fact

    def content_width(self) -> int:
        return self._width

    def bottom_bar(self) -> QWidget:
        return self._bar

    def say(self) -> Say:
        return self._say

    def set_compact(self, compact: bool) -> None:
        self._compact = compact

    def show_toast(self, text: str) -> None:
        self.toasts.append(text)

    def is_running(self) -> bool:
        return self._running

    def request_stop(self) -> None:
        self.set_running(False)

    def on_other_mode_running(self, mode_title: str | None) -> None:
        pass

    def on_ref_changed(self) -> None:
        pass

    # --- 外殼測試與預覽用的狀態操作 ---

    def set_running(self, running: bool) -> None:
        self._running = running
        self.running_changed.emit(running)
        self.tabs_changed.emit()

    def set_result_count(self, count: int | None) -> None:
        self._result_count = count
        self.tabs_changed.emit()

    def set_fact(self, text: str) -> None:
        self._fact = text
        self.header_changed.emit()

    def set_say(self, say: Say) -> None:
        self._say = say
        self.say_changed.emit()
