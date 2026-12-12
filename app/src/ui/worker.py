"""在背景執行緒執行耗時工作, 結果以 Qt 訊號回到主執行緒

Run long work in a background thread and deliver the outcome as Qt signals.

需要處理的情況:
- 外部指令跑完才會結束: 視窗關閉後執行緒仍活著, any_running() 要看得到它 (避免下一個分析
  與還在收尾的分析同時讀寫同一個輸出資料夾)。
- 背景例外不會自己出現在畫面上: 先完整寫進 log (含 stack), 再交給主執行緒。
- 視窗 / runner 被銷毀後不可再對它發訊號 (會丟 RuntimeError 並殺掉執行緒)。
"""

from collections.abc import Callable
import threading

from PySide6.QtCore import QObject, Qt, Signal, Slot

from src.utils.background import ProgressReporter, TaskCancelled
from src.utils.i18n import tr
from src.utils.logger_utils import get_logger

logger = get_logger(__name__)

# 還在執行的背景執行緒 (含 runner 已被丟棄、正在收尾的)
_live_threads: set[threading.Thread] = set()
# 執行緒還活著時保持 runner 存活, 否則訊號會送給已銷毀的物件
_live_runners: set["TaskRunner"] = set()

Work = Callable[[ProgressReporter, threading.Event], object]


class _Reporter:
    """交給 work 的進度回報函式; accepts_position 讓流程知道可以多附「第幾個樣本」(不認得的回報者不會收到)"""

    accepts_position = True

    def __init__(self, post: Callable[[str, object], None]) -> None:
        self._post = post

    def __call__(
        self,
        text: str,
        fraction: float | None = None,
        position: tuple[int, int, int] | None = None,
    ) -> None:
        self._post("progress", (text, fraction, position))


class TaskRunner(QObject):
    """一次一個的背景工作執行器

    work(report, cancel) 在背景執行緒被呼叫; report(text, fraction=None) 回報進度,
    cancel 是 threading.Event, 使用者取消後會被 set, work 應檢查並丟出 TaskCancelled。
    四個訊號都在主執行緒送達。
    """

    progress = Signal(str, object)  # (文字, 0..1 比例或 None)
    # (步驟編號 1 起, 這一步已處理的樣本數, 這一步的樣本總數); 在對應的 progress 之前送達, 只有回報者附上時才有
    step_position = Signal(object)
    done = Signal(object)  # 回傳值
    failed = Signal(object)  # 例外物件
    cancelled = Signal()
    # 內部: 背景執行緒 -> 主執行緒 (排入佇列, 保證在 runner 所屬的執行緒處理)
    _message = Signal(str, object)

    def __init__(self, parent: QObject | None = None) -> None:
        super().__init__(parent)
        self._cancel_event = threading.Event()
        self._thread: threading.Thread | None = None
        self._running = False
        self._message.connect(self._dispatch, Qt.ConnectionType.QueuedConnection)

    @property
    def running(self) -> bool:
        """已開始且結果訊號尚未送出"""
        return self._running

    @property
    def cancelling(self) -> bool:
        """已要求取消, 但工作還沒結束"""
        return self._running and self._cancel_event.is_set()

    @staticmethod
    def any_running() -> bool:
        """整個程式有沒有背景執行緒還沒結束 (含已要求取消但外部指令還沒跑完的)"""
        _live_threads.difference_update({t for t in _live_threads if not t.is_alive()})
        return bool(_live_threads)

    def start(self, work: Work) -> None:
        """啟動背景工作 (一個 runner 只能啟動一次)"""
        if self._thread is not None:
            raise RuntimeError("TaskRunner can only be started once")
        self._running = True
        thread = threading.Thread(target=self._run, args=(work,), daemon=True)
        self._thread = thread
        _live_threads.add(thread)
        _live_runners.add(self)
        thread.start()

    def cancel(self) -> None:
        """要求取消; 實際停止的時間點由 work 何時檢查 cancel 決定"""
        self._cancel_event.set()

    def _post(self, kind: str, payload: object) -> None:
        try:
            self._message.emit(kind, payload)
        except RuntimeError:
            # runner 的 C++ 物件已被銷毀 (視窗關閉): 沒有人在等結果了
            logger.warning(tr("背景工作的接收端已關閉, 略過訊息: {kind}", kind=kind))

    def _run(self, work: Work) -> None:
        reporter = _Reporter(self._post)
        try:
            result = work(reporter, self._cancel_event)
        except TaskCancelled:
            self._post("cancelled", None)
        except BaseException as error:
            # 背景執行緒的例外不會自己出現在畫面上: 先完整寫進 log, 再交給主執行緒顯示
            logger.exception(tr("背景工作發生未預期的錯誤"))
            self._post("failed", error)
        else:
            self._post("done", result)

    @Slot(str, object)
    def _dispatch(self, kind: str, payload: object) -> None:
        if kind == "progress":
            assert isinstance(payload, tuple)
            text, fraction, position = payload
            if self._running:
                if position is not None:
                    self.step_position.emit(position)
                self.progress.emit(text, fraction)
            return
        self._running = False
        _live_runners.discard(self)
        if kind == "done":
            self.done.emit(payload)
        elif kind == "failed":
            self.failed.emit(payload)
        else:
            self.cancelled.emit()
