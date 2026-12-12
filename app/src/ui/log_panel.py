"""即時 Log 面板與把 logging 送到主執行緒的 handler

Live log panel, and the logging handler that delivers records to the main thread.
"""

from collections import deque
import logging
import os

from PySide6.QtCore import QObject, Qt, QVariantAnimation, Signal
from PySide6.QtGui import QClipboard, QColor, QGuiApplication, QTextCharFormat, QTextCursor
from PySide6.QtWidgets import QHBoxLayout, QPlainTextEdit, QVBoxLayout, QWidget

from src.ui import theme, tokens
from src.ui.tokens import SIZE, SPACE
from src.ui.widgets import label, text_button
from src.utils.i18n import tr
from src.utils.logger_utils import get_logger
from src.utils.path_utils import get_log_file

logger = get_logger(__name__)

# 面板最多保留的行數 (超過的舊行被丟掉, 完整紀錄在 log 檔)
MAX_LINES = 5000
LOG_FORMAT = "%(asctime)s | %(levelname)-8s | %(name)s | %(message)s"
LOG_DATE_FORMAT = "%H:%M:%S"

# 紀錄等級 → 文字顏色 (INFO 以下用一般文字色)
LEVEL_COLORS: dict[int, str] = {logging.WARNING: tokens.WARNING, logging.ERROR: tokens.ERROR}


def color_for_level(levelno: int) -> str:
    """紀錄等級對應的文字顏色: WARNING 用警告色, ERROR 以上用錯誤色, 其餘用一般文字色"""
    if levelno >= logging.ERROR:
        return LEVEL_COLORS[logging.ERROR]
    if levelno >= logging.WARNING:
        return LEVEL_COLORS[logging.WARNING]
    return tokens.INK


class _Bridge(QObject):
    """logging 的執行緒 → Qt 訊號: 從任何執行緒 emit, 接收端在主執行緒 (queued)"""

    record = Signal(int, str)


class QtLogHandler(logging.Handler):
    """把 logging 紀錄經 signal 送到主執行緒; 另外保留最近 MAX_LINES 行, 新面板可以補齊歷史"""

    _instance: "QtLogHandler | None" = None

    def __init__(self) -> None:
        super().__init__(level=logging.INFO)
        self.setFormatter(logging.Formatter(LOG_FORMAT, datefmt=LOG_DATE_FORMAT))
        self.bridge = _Bridge()
        self.history: deque[tuple[int, str]] = deque(maxlen=MAX_LINES)
        self.total = 0  # 累計收到的行數 (超過 MAX_LINES 代表有被截掉的)

    @classmethod
    def install(cls) -> "QtLogHandler":
        """掛到 root logger (只掛一次); 回傳全程式共用的 handler"""
        root = logging.getLogger()
        if cls._instance is None:
            cls._instance = cls()
        if cls._instance not in root.handlers:
            root.addHandler(cls._instance)
        return cls._instance

    def emit(self, record: logging.LogRecord) -> None:
        try:
            text = self.format(record)  # 含例外的完整 stack
            self.history.append((record.levelno, text))
            self.total += 1
            self.bridge.record.emit(record.levelno, text)
        except RuntimeError:
            pass  # 程式結束時 Qt 物件已銷毀
        except Exception:
            self.handleError(record)


class LogPanel(QWidget):
    """Log 面板: 標題列 (執行紀錄、截斷說明、開啟 log 檔、複製) 加唯讀文字區

    open_changed(bool): 展開或收合後發出。展開高度 SIZE["log_h"]; set_open 預設做高度動畫。
    """

    open_changed = Signal(bool)

    def __init__(self, handler: QtLogHandler, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._handler = handler
        self.setObjectName("LogPanel")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self._open = False
        self._lines = 0

        layout = QVBoxLayout(self)
        layout.setContentsMargins(SPACE["xxl"], SPACE["sm"], SPACE["xxl"], SPACE["sm"])
        layout.setSpacing(SPACE["xs"])
        header = QHBoxLayout()
        header.setSpacing(SPACE["sm"])
        self.title_label = label(tr("執行紀錄"), "section")
        self.note_label = label("", "small")
        self.open_button = text_button(tr("開啟 log 檔"), "folder")
        self.copy_button = text_button(tr("複製"), "copy")
        header.addWidget(self.title_label)
        header.addWidget(self.note_label, 1)
        header.addWidget(self.open_button)
        header.addWidget(self.copy_button)
        layout.addLayout(header)

        self.edit = QPlainTextEdit()
        self.edit.setReadOnly(True)
        self.edit.setMaximumBlockCount(MAX_LINES)
        self.edit.setFont(theme.mono_font())
        self.edit.setLineWrapMode(QPlainTextEdit.LineWrapMode.WidgetWidth)
        layout.addWidget(self.edit, 1)

        self.open_button.clicked.connect(self.open_log_file)
        self.copy_button.clicked.connect(self.copy_all)

        self._anim = QVariantAnimation(self)
        self._anim.setEasingCurve(theme.EASE_OUT)
        self._anim.valueChanged.connect(self._set_height)
        self._anim.finished.connect(self._on_anim_finished)

        for levelno, text in handler.history:
            self._append(levelno, text)
        self._update_note()
        handler.bridge.record.connect(self._on_record)
        self._set_height(0)
        self.hide()  # 收合時整個隱藏, 免得看不見的按鈕還能用 Tab 選到

    # --- 內容 ---

    def _append(self, levelno: int, text: str) -> None:
        bar = self.edit.verticalScrollBar()
        at_bottom = bar.value() >= bar.maximum() - 2
        fmt = QTextCharFormat()
        fmt.setForeground(QColor(color_for_level(levelno)))
        cursor = QTextCursor(self.edit.document())
        cursor.movePosition(QTextCursor.MoveOperation.End)
        if self._lines:
            cursor.insertBlock()
        cursor.insertText(text, fmt)
        self._lines += 1
        if at_bottom:
            bar.setValue(bar.maximum())

    def _on_record(self, levelno: int, text: str) -> None:
        self._append(levelno, text)
        self._update_note()

    def _update_note(self) -> None:
        if self._handler.total > MAX_LINES:
            self.note_label.setText(
                tr("只顯示最近 {count} 行, 完整紀錄在 app/logs/trim2sort.log", count=MAX_LINES)
            )
        else:
            self.note_label.setText("")

    def plain_text(self) -> str:
        return self.edit.toPlainText()

    def copy_all(self) -> None:
        """複製面板全部文字到剪貼簿"""
        QGuiApplication.clipboard().setText(self.plain_text(), QClipboard.Mode.Clipboard)

    def open_log_file(self) -> None:
        """用預設程式開啟完整的 log 檔; 失敗寫 log (面板本身會顯示這行)"""
        path = get_log_file()
        try:
            os.startfile(path)  # type: ignore[attr-defined]
        except OSError as e:
            logger.error(tr("無法開啟 log 檔 {path}: {error}", path=path, error=e))

    # --- 開合 ---

    def _on_anim_finished(self) -> None:
        self.setVisible(self._open)

    @property
    def is_open(self) -> bool:
        return self._open

    def _set_height(self, value: object) -> None:
        if isinstance(value, int):
            self.setMinimumHeight(value)
            self.setMaximumHeight(value)

    def set_open(self, open_: bool, animate: bool = True) -> None:
        """展開或收合; animate=False (鍵盤觸發) 時直接切換"""
        if open_ == self._open:
            return
        self._open = open_
        target = SIZE["log_h"] if open_ else 0
        ms = theme.motion_ms("log_open" if open_ else "log_close") if animate else 0
        self._anim.stop()
        if open_:
            self.show()
        if ms == 0:
            self._set_height(target)
            self.setVisible(open_)
        else:
            self._anim.setDuration(ms)
            self._anim.setStartValue(self.maximumHeight())
            self._anim.setEndValue(target)
            self._anim.start()
        self.open_changed.emit(open_)
