"""使用說明與更新日誌視窗 (Markdown)

Document viewer for the guide and changelog.
"""

from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QTextBrowser, QVBoxLayout, QWidget

from src.ui.tokens import SIZE
from src.utils.i18n import tr
from src.utils.logger_utils import get_logger
from src.utils.tools import get_window_title

logger = get_logger(__name__)


class DocViewer(QWidget):
    """顯示專案內的 Markdown 文件; 直接讀資料夾裡的檔案, 內容一定與執行中的版本相符、不需網路"""

    def __init__(
        self, title: str, text: str, base_dir: Path, parent: QWidget | None = None
    ) -> None:
        super().__init__(parent, Qt.WindowType.Window)
        self.setWindowTitle(get_window_title(f"{title} - Trim2Sort"))  # title 呼叫端已翻譯
        self.resize(SIZE["viewer_w"], SIZE["viewer_h"])
        layout = QVBoxLayout(self)
        self.browser = QTextBrowser()
        self.browser.setOpenExternalLinks(True)
        self.browser.setSearchPaths([str(base_dir)])  # README 內的相對圖片連結
        self.browser.setMarkdown(text)
        layout.addWidget(self.browser)


def read_document(path: Path) -> str:
    """讀文件; 失敗時寫 log 並丟出帶給使用者看的說明 (呼叫端顯示錯誤框)

    Raises:
        OSError: 讀不到檔案 (訊息已是給使用者看的中文)
    """
    try:
        return path.read_text(encoding="utf-8")
    except OSError as e:
        logger.error(tr("無法讀取 {path}: {error}", path=path, error=e))
        raise OSError(tr("無法讀取:\n{path}\n\n{error}", path=path, error=e)) from e
