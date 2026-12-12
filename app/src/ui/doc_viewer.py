"""使用說明與更新日誌視窗 (Markdown)

Document viewer for the guide and changelog.
"""

from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtGui import QResizeEvent
from PySide6.QtWidgets import QTextBrowser, QVBoxLayout, QWidget

from src.ui import tokens
from src.ui.tokens import SIZE
from src.utils.i18n import tr
from src.utils.logger_utils import get_logger
from src.utils.tools import get_window_title

logger = get_logger(__name__)

# 內文最寬 (像素) 與最小左右邊距: 一行 65 到 75 個字元最好讀
DOC_MAX_W = 640
DOC_MIN_MARGIN = 24


def document_style() -> str:
    """說明文件的排版 (標題字級、段落間距、行距、程式碼用等寬字); 顏色與字級只取自 tokens"""
    mono = ", ".join(f'"{name}"' for name in tokens.MONO_FAMILIES)
    space, type_ = tokens.SPACE, tokens.TYPE
    return (
        f"body {{ color: {tokens.INK}; font-size: {type_['body'].px}px; }}"
        f"h1 {{ font-size: {type_['doc_h1'].px}px; font-weight: 700;"
        f" margin-top: {space['xl']}px; margin-bottom: {space['sm']}px; }}"
        f"h2 {{ font-size: {type_['doc_h2'].px}px; font-weight: 700;"
        f" margin-top: {space['xl']}px; margin-bottom: {space['sm']}px; }}"
        f"h3 {{ font-size: {type_['doc_h3'].px}px; font-weight: 700;"
        f" margin-top: {space['lg']}px; margin-bottom: {space['xs']}px; }}"
        f"p, li {{ line-height: 150%; margin-top: {space['xs']}px; margin-bottom: {space['xs']}px; }}"
        f"code, pre {{ font-family: {mono}; font-size: {tokens.TYPE['mono'].px}px;"
        f" color: {tokens.TEXT_MUTED}; }}"
        f"a {{ color: {tokens.INK}; }}"
    )


class DocViewer(QWidget):
    """顯示專案內的 Markdown 文件; 直接讀資料夾裡的檔案, 內容一定與執行中的版本相符、不需網路"""

    def __init__(
        self, title: str, text: str, base_dir: Path, parent: QWidget | None = None
    ) -> None:
        super().__init__(parent, Qt.WindowType.Window)
        self.setWindowTitle(get_window_title(f"{title} - Trim2Sort"))  # title 呼叫端已翻譯
        self.resize(SIZE["viewer_w"], SIZE["viewer_h"])
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        self.browser = QTextBrowser()
        self.browser.setFrameShape(QTextBrowser.Shape.NoFrame)
        self.browser.document().setDefaultStyleSheet(document_style())
        self.browser.setOpenExternalLinks(True)
        self.browser.setSearchPaths([str(base_dir)])  # README 內的相對圖片連結
        self.browser.setMarkdown(text)
        layout.addWidget(self.browser)
        self._center_text()

    def _center_text(self) -> None:
        """內文最寬 DOC_MAX_W 並置中 (用左右邊距, 捲軸仍在視窗邊緣)"""
        margin = max(DOC_MIN_MARGIN, (self.width() - DOC_MAX_W) // 2)
        self.browser.setViewportMargins(margin, 0, margin, 0)

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self._center_text()


def read_document(path: Path) -> str:
    """讀文件; 失敗時寫 log 並丟出帶給使用者看的說明 (呼叫端顯示錯誤框)

    Raises:
        OSError: 讀不到檔案 (訊息已是給使用者看的中文)
    """
    try:
        return path.read_text(encoding="utf-8")
    except OSError as e:
        logger.error(tr("無法讀取 {path}：{error}", path=path, error=e))
        raise OSError(tr("無法讀取：\n{path}\n\n{error}", path=path, error=e)) from e
