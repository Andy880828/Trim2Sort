"""Trim2Sort 主程式 (PySide6 介面)

Trim2Sort main application.
"""

import ctypes
import sys
from types import TracebackType

from PySide6.QtCore import Qt
from PySide6.QtGui import QGuiApplication, QIcon
from PySide6.QtWidgets import QApplication, QMessageBox

from src.ui.main_window import MainWindow
from src.ui.theme import apply_theme
from src.utils.i18n import tr
from src.utils.logger_utils import get_logger, init_logger
from src.utils.path_utils import get_log_file, get_window_icon_path
from src.utils.tools import ToolRegistryError, append_version, ensure_tools
from src.utils.ui_state import apply_saved_language

logger = get_logger(__name__)


def _log_unhandled(
    exc_type: type[BaseException], exc: BaseException, tb: TracebackType | None
) -> None:
    """Qt 的 slot 裡沒接住的例外: 完整寫進 log (否則只會出現在看不到的 console)"""
    logger.critical(tr("未處理的例外"), exc_info=(exc_type, exc, tb))


APP_USER_MODEL_ID = "Trim2Sort.Trim2Sort"


def _set_taskbar_identity() -> None:
    """Windows 以 AppUserModelID 分組工作列按鈕; 不設的話會顯示 Python 的圖示"""
    if sys.platform == "win32":
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_USER_MODEL_ID)


def main() -> None:
    """程式進入點

    Application entry point.
    """
    init_logger(level="INFO", log_file=get_log_file(), use_color=True)
    sys.excepthook = _log_unhandled
    # 先套用上次選的語言: 之後主控台與視窗的所有訊息都用它
    apply_saved_language()
    # 高 DPI: 125% 這類非整數縮放照實際比例繪製, 不取整 (取整會讓字與版面偏大或模糊)
    QGuiApplication.setHighDpiScaleFactorRoundingPolicy(
        Qt.HighDpiScaleFactorRoundingPolicy.PassThrough
    )
    _set_taskbar_identity()
    app = QApplication(sys.argv)
    app.setApplicationName("Trim2Sort")
    app.setWindowIcon(QIcon(str(get_window_icon_path())))
    apply_theme(app)

    # 缺少的工具在視窗出現前下載: 進度顯示在 console, 不會讓視窗凍住
    try:
        download_errors = ensure_tools()
    except ToolRegistryError as e:
        # 工具清單壞掉時所有工具都找不到, 主視窗開了也不能用: 說明原因後結束
        logger.error(str(e))
        QMessageBox.critical(None, tr("工具清單錯誤"), append_version(str(e)))
        return

    window = MainWindow(download_errors=download_errors)
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
