"""在背景執行緒執行耗時工作, 讓 Tk 視窗保持回應

Run long work in a background thread so the Tk window stays responsive.

分析流程會連續呼叫外部工具好幾分鐘; 直接在按鈕的 callback 裡執行會讓視窗顯示「沒有回應」,
使用者看不到進度也無法取消。Tk 的元件只能在主執行緒操作, 所以背景執行緒只把訊息放進 queue,
由主執行緒以 after() 定時取出並呼叫 callback。
"""

from collections.abc import Callable
from dataclasses import dataclass
import queue
import threading
import tkinter as tk
from typing import Protocol

from src.utils.i18n import tr
from src.utils.logger_utils import get_logger

logger = get_logger(__name__)

# 主執行緒檢查背景訊息的間隔 (毫秒): 夠短讓進度看起來即時, 又不至於佔用 CPU
POLL_INTERVAL_MS = 100


class ProgressReporter(Protocol):
    """回報進度的函式: 文字說明, 以及完成比例 (0 到 1; None 表示這一步無法估計)"""

    def __call__(self, text: str, fraction: float | None = None) -> None: ...


@dataclass(frozen=True)
class _Progress:
    text: str
    fraction: float | None


@dataclass(frozen=True)
class _Done[T]:
    result: T


@dataclass(frozen=True)
class _Failed:
    error: BaseException


@dataclass(frozen=True)
class _Cancelled:
    pass


class TaskCancelled(Exception):
    """工作被使用者取消"""


# 還在執行的背景執行緒 (包含視窗已關閉、正在收尾的): 用來避免兩個分析同時讀寫同一個輸出資料夾
_live_threads: set[threading.Thread] = set()


class BackgroundTask[T]:
    """一次性的背景工作

    work 會在背景執行緒被呼叫, 收到兩個參數:
        report(text, fraction=None): 回報目前進度與完成比例 (可從背景執行緒安全呼叫)
        cancel_event: 使用者按下取消後會被 set; work 應在適當時機檢查並丟出 TaskCancelled
    四個 on_* callback 都在 Tk 主執行緒執行, 可以直接操作元件或跳對話框。
    """

    def __init__(
        self,
        widget: tk.Misc,
        work: Callable[[ProgressReporter, threading.Event], T],
        on_progress: Callable[[str, float | None], None],
        on_done: Callable[[T], None],
        on_error: Callable[[BaseException], None],
        on_cancelled: Callable[[], None],
    ) -> None:
        self._widget = widget
        self._work = work
        self._on_progress = on_progress
        self._on_done = on_done
        self._on_error = on_error
        self._on_cancelled = on_cancelled
        self._messages: queue.Queue[_Progress | _Done[T] | _Failed | _Cancelled] = queue.Queue()
        self._cancel_event = threading.Event()
        self._thread = threading.Thread(target=self._run, daemon=True)
        self.running = False

    @staticmethod
    def any_running() -> bool:
        """是否有任何背景工作的執行緒還沒結束 (包含視窗已關閉、正在收尾的)"""
        _live_threads.difference_update({t for t in _live_threads if not t.is_alive()})
        return bool(_live_threads)

    def start(self) -> None:
        """啟動背景工作 (只能呼叫一次)"""
        self.running = True
        _live_threads.add(self._thread)
        # 視窗被銷毀後它的 after() 排程不會再觸發, 所以不能靠輪詢發現視窗關了: 直接監聽 <Destroy>
        # 用 tk.Misc.bind 直接綁在元件本身: customtkinter 元件的 bind() 會改綁到內部的 canvas,
        # 事件的 widget 就不是這個元件, 無從判斷是不是視窗本身被關掉。
        tk.Misc.bind(self._widget, "<Destroy>", self._on_widget_destroyed, add="+")
        self._thread.start()
        self._widget.after(POLL_INTERVAL_MS, self._poll)

    def cancel(self) -> None:
        """要求取消; 實際停止的時間點由 work 何時檢查 cancel_event 決定"""
        self._cancel_event.set()

    def _run(self) -> None:
        def report(text: str, fraction: float | None = None) -> None:
            self._messages.put(_Progress(text, fraction))

        try:
            result = self._work(report, self._cancel_event)
        except TaskCancelled:
            self._messages.put(_Cancelled())
        except BaseException as e:
            # 背景執行緒的例外不會自己出現在畫面上: 先完整寫進 log, 再交給主執行緒顯示
            logger.exception(tr("背景工作發生未預期的錯誤"))
            self._messages.put(_Failed(e))
        else:
            self._messages.put(_Done(result))

    def _on_widget_destroyed(self, event: tk.Event) -> None:
        """視窗在工作途中被關閉: 元件已銷毀, 不能再呼叫任何 callback

        要求工作盡快停止; 正在執行的外部指令會跑完, 之後由 any_running() 得知是否已結束。
        子元件被銷毀時也會收到這個事件, 只處理視窗本身的。
        """
        if event.widget is not self._widget or not self.running:
            return
        self._cancel_event.set()
        self.running = False
        logger.warning(tr("視窗已關閉, 已要求背景工作停止"))

    def _poll(self) -> None:
        if not self.running:
            return
        while True:
            try:
                message = self._messages.get_nowait()
            except queue.Empty:
                break
            if isinstance(message, _Progress):
                self._on_progress(message.text, message.fraction)
                continue
            self.running = False
            if isinstance(message, _Done):
                self._on_done(message.result)
            elif isinstance(message, _Failed):
                self._on_error(message.error)
            else:
                self._on_cancelled()
            return
        self._widget.after(POLL_INTERVAL_MS, self._poll)
