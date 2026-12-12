"""說明視窗: 使用說明與更新日誌的閱讀器 (左側目錄、文內搜尋、連結處理)

Document viewer: the guide and the changelog in one window, with a table of contents,
in-document search and link handling.

文件直接讀資料夾裡的 Markdown (內容一定與執行中的版本相符、不需網路), 由 doc_markdown 轉成 HTML。
目錄由文件的標題產生, 捲動時依位置標示目前的章節; 正文限制行寬, 表格與程式碼用較寬的欄。
顏色、字級與尺寸只取自 tokens。
"""

from collections.abc import Callable, Sequence
from dataclasses import dataclass, field
from pathlib import Path
from urllib.parse import unquote

from PySide6.QtCore import QEvent, QObject, QPoint, QRect, QSize, Qt, QTimer, QUrl
from PySide6.QtGui import (
    QColor,
    QDesktopServices,
    QFontMetrics,
    QKeySequence,
    QPainter,
    QPaintEvent,
    QPen,
    QResizeEvent,
    QShortcut,
    QShowEvent,
    QTextBlock,
    QTextCharFormat,
    QTextCursor,
    QTextDocument,
)
from PySide6.QtWidgets import (
    QAbstractButton,
    QApplication,
    QFrame,
    QHBoxLayout,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QStyle,
    QStyledItemDelegate,
    QStyleOptionViewItem,
    QTextBrowser,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from src.ui import doc_markdown, icons, theme, tokens
from src.ui.doc_markdown import Heading
from src.ui.paint import text_width
from src.ui.tokens import RADIUS, SIZE, SPACE, TYPE
from src.ui.widgets import Button, ButtonKind, IconButton, label, set_prop, set_role
from src.utils.i18n import tr
from src.utils.logger_utils import get_logger
from src.utils.tools import get_window_title

logger = get_logger(__name__)

LEVEL_ROLE = Qt.ItemDataRole.UserRole  # 目錄項目的標題層級
INDEX_ROLE = Qt.ItemDataRole.UserRole + 1  # 目錄項目對應 DocEntry.headings 的第幾個
ACTIVE_ROLE = Qt.ItemDataRole.UserRole + 2  # 目前所在的章節
ANCESTOR_ROLE = Qt.ItemDataRole.UserRole + 3  # 目前章節所屬的上一層章節
EXTERNAL_SCHEMES = ("http", "https", "mailto", "ftp")


@dataclass(frozen=True)
class DocSource:
    """說明視窗的一份文件: 代號、已翻譯的標題、檔案、目錄要列出哪幾層標題"""

    key: str
    title: str
    path: Path
    toc_levels: tuple[int, ...]


def open_url(url: QUrl) -> bool:
    """用系統預設程式開啟網址或檔案 (測試會換掉這個函式, 不會真的開啟)"""
    return QDesktopServices.openUrl(url)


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


# --- 目錄 ---


class _TocDelegate(QStyledItemDelegate):
    """目錄項目: 與側邊欄導覽相同的圓角底 (目前章節 RAISED、hover NAV_HOVER), 長標題換行"""

    @staticmethod
    def text_width(level: int) -> int:
        return (
            SIZE["doc_toc_w"]
            - SIZE["border"]
            - SIZE["scrollbar_w"]
            - 2 * SIZE["nav_inset"]
            - SPACE["lg"]
            - SPACE["md"]
            - (SIZE["doc_toc_indent"] if level >= 3 else 0)
        )

    @staticmethod
    def style_of(level: int) -> tokens.TypeStyle:
        return TYPE["nav"] if level <= 2 else TYPE["nav_small"]

    def sizeHint(self, option: QStyleOptionViewItem, index) -> QSize:  # type: ignore[override]
        level = int(index.data(LEVEL_ROLE) or 2)
        style = self.style_of(level)
        metrics = QFontMetrics(theme.font_px(style.px, style.weight))
        rect = metrics.boundingRect(
            QRect(0, 0, self.text_width(level), 10_000),
            int(Qt.TextFlag.TextWordWrap),
            str(index.data(Qt.ItemDataRole.DisplayRole)),
        )
        return QSize(
            SIZE["doc_toc_w"],
            max(SIZE["nav_switch_h"], rect.height() + 2 * SIZE["doc_toc_item_pad"]),
        )

    def paint(self, painter: QPainter, option: QStyleOptionViewItem, index) -> None:  # type: ignore[override]
        level = int(index.data(LEVEL_ROLE) or 2)
        active = bool(index.data(ACTIVE_ROLE))
        ancestor = bool(index.data(ANCESTOR_ROLE))
        hovered = bool(option.state & QStyle.StateFlag.State_MouseOver)
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        box = QRect(option.rect).adjusted(SIZE["nav_inset"], 0, -SIZE["nav_inset"], 0)
        fill = tokens.RAISED if active else tokens.NAV_HOVER if hovered else ""
        if fill:
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(fill))
            painter.drawRoundedRect(box, RADIUS["nav"], RADIUS["nav"])
        style = self.style_of(level)
        if active or ancestor:
            color = tokens.INK
        else:
            color = tokens.TEXT_MUTED if level <= 2 else tokens.TEXT_FAINT
        painter.setFont(theme.font_px(style.px, style.weight))
        painter.setPen(QColor(color))
        indent = SIZE["doc_toc_indent"] if level >= 3 else 0
        text_box = QRect(
            box.left() + SPACE["lg"] + indent,
            box.top(),
            self.text_width(level),
            box.height(),
        )
        painter.drawText(
            text_box,
            int(
                Qt.TextFlag.TextWordWrap
                | Qt.AlignmentFlag.AlignLeft
                | Qt.AlignmentFlag.AlignVCenter
            ),
            str(index.data(Qt.ItemDataRole.DisplayRole)),
        )
        painter.restore()


class TocList(QListWidget):
    """左側目錄 (固定寬、可捲動); 點項目由 DocViewer 處理"""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("DocToc")
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setFixedWidth(SIZE["doc_toc_w"])
        self.setItemDelegate(_TocDelegate(self))
        self.setSelectionMode(QListWidget.SelectionMode.NoSelection)
        self.setVerticalScrollMode(QListWidget.ScrollMode.ScrollPerPixel)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setUniformItemSizes(False)
        self.setSpacing(SIZE["nav_gap"])
        self.setMouseTracking(True)
        self.viewport().setAttribute(Qt.WidgetAttribute.WA_Hover, True)
        self.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self.setContentsMargins(0, 0, 0, 0)

    def set_entries(self, headings: Sequence[tuple[int, str, int]]) -> None:
        """(層級, 文字, 在文件標題清單的序號); 重建全部項目"""
        self.clear()
        for level, text, index in headings:
            item = QListWidgetItem(text)
            item.setData(LEVEL_ROLE, level)
            item.setData(INDEX_ROLE, index)
            item.setData(ACTIVE_ROLE, False)
            item.setData(ANCESTOR_ROLE, False)
            self.addItem(item)

    def item_for_heading(self, index: int) -> QListWidgetItem | None:
        for row in range(self.count()):
            item = self.item(row)
            if item.data(INDEX_ROLE) == index:
                return item
        return None

    def set_active(self, index: int | None) -> None:
        """標示目前章節 (序號為 None 表示沒有); 三級標題時它所屬的二級標題字色一併轉亮"""
        active_row = -1
        for row in range(self.count()):
            if self.item(row).data(INDEX_ROLE) == index:
                active_row = row
        ancestor_row = -1
        if active_row >= 0 and int(self.item(active_row).data(LEVEL_ROLE)) >= 3:
            for row in range(active_row - 1, -1, -1):
                if int(self.item(row).data(LEVEL_ROLE)) < int(
                    self.item(active_row).data(LEVEL_ROLE)
                ):
                    ancestor_row = row
                    break
        for row in range(self.count()):
            item = self.item(row)
            item.setData(ACTIVE_ROLE, row == active_row)
            item.setData(ANCESTOR_ROLE, row == ancestor_row)
        if active_row >= 0:
            self.scrollToItem(self.item(active_row), QListWidget.ScrollHint.EnsureVisible)
        self.viewport().update()

    def active_text(self) -> str | None:
        for row in range(self.count()):
            if self.item(row).data(ACTIVE_ROLE):
                return self.item(row).text()
        return None


# --- 上方分段選項 ---


class _Segment(QAbstractButton):
    """分段選項的一格 (自繪): 選取 = RAISED 底 + INK 字, 其餘 TEXT_MUTED"""

    def __init__(self, text: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setText(text)
        self.setCheckable(True)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)
        style = TYPE["button_small"]
        self.setFixedSize(
            round(text_width(text, style.px, style.weight)) + 2 * SIZE["btn_pad"],
            SIZE["btn_small_h"],
        )

    def paintEvent(self, event: QPaintEvent) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = self.rect()
        fill = (
            tokens.RAISED if self.isChecked() else tokens.CONTROL_HOVER if self.underMouse() else ""
        )
        if fill:
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(fill))
            painter.drawRoundedRect(rect, RADIUS["small"], RADIUS["small"])
        style = TYPE["button_small"]
        painter.setFont(theme.font_px(style.px, style.weight))
        painter.setPen(QColor(tokens.INK if self.isChecked() else tokens.TEXT_MUTED))
        painter.drawText(rect, int(Qt.AlignmentFlag.AlignCenter), self.text())
        if self.hasFocus():
            half = SIZE["focus_border"] / 2
            painter.setPen(QPen(QColor(tokens.INK), SIZE["focus_border"]))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRoundedRect(
                rect.adjusted(round(half), round(half), -round(half), -round(half)),
                RADIUS["small"],
                RADIUS["small"],
            )


# --- 一份文件的狀態 ---


@dataclass
class DocEntry:
    """載入過的一份文件: 轉好的文件物件、標題與目錄、上次捲到哪、目前套用的正文右邊界"""

    source: DocSource
    document: QTextDocument
    headings: list[Heading]
    heading_blocks: list[int]  # 每個標題所在的區塊編號 (與 headings 同序)
    scroll: int = 0
    prose_margin: int | None = None
    toc: list[tuple[int, str, int]] = field(default_factory=list)


class DocViewer(QWidget):
    """說明視窗: 上方切換文件, 左側目錄, 右側正文與搜尋列

    sources 的順序就是分段選項的順序; open() 載入並顯示指定文件 (讀檔失敗時呼叫 on_error 並回傳 False)。
    視窗關閉後保留實例 (大小與已載入的文件都留著), 下次開啟直接重用。
    """

    def __init__(
        self,
        sources: Sequence[DocSource],
        on_error: Callable[[str, str], None],
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent, Qt.WindowType.Window)
        self.setObjectName("DocViewer")
        self._sources = {source.key: source for source in sources}
        self._on_error = on_error
        self._entries: dict[str, DocEntry] = {}
        self._current: str | None = None
        self._programmatic_scroll = False
        self._narrow = False
        self._toc_open = False
        self._matches: list[QTextCursor] = []
        self._match_index = -1
        self._active_heading: int | None = None

        self.resize(SIZE["viewer_w"], SIZE["viewer_h"])
        self.setMinimumSize(SIZE["viewer_min_w"], SIZE["viewer_min_h"])
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)
        root.addWidget(self._build_bar())

        self._body = QWidget()
        self._body_layout = QHBoxLayout(self._body)
        self._body_layout.setContentsMargins(0, 0, 0, 0)
        self._body_layout.setSpacing(0)
        self.toc = TocList()
        self.toc.itemClicked.connect(self._on_toc_clicked)
        self._body_layout.addWidget(self.toc)
        self._body_layout.addWidget(self._build_reader(), 1)
        root.addWidget(self._body, 1)

        self._reflow = QTimer(self)
        self._reflow.setSingleShot(True)
        self._reflow.setInterval(0)
        self._reflow.timeout.connect(self._relayout)
        self.browser.installEventFilter(self)
        self.browser.verticalScrollBar().valueChanged.connect(self._on_scrolled)
        self._add_shortcuts()
        self._apply_mode()

    # --- 建構 ---

    def _build_bar(self) -> QFrame:
        bar = QFrame()
        bar.setObjectName("DocBar")
        bar.setFixedHeight(SIZE["header_h"])
        layout = QHBoxLayout(bar)
        layout.setContentsMargins(SPACE["lg"], 0, SPACE["md"], 0)
        layout.setSpacing(SPACE["sm"])
        self._segments: dict[str, _Segment] = {}
        for source in self._sources.values():
            segment = _Segment(source.title)
            segment.clicked.connect(lambda _checked=False, key=source.key: self.show_document(key))
            self._segments[source.key] = segment
            layout.addWidget(segment)
        layout.addStretch(1)
        self.toc_button = Button(tr("目錄"), ButtonKind.GHOST, "log")
        self.toc_button.clicked.connect(self._toggle_toc)
        layout.addWidget(self.toc_button)
        self.search_button = IconButton("search", tr("搜尋（Ctrl+F）"))
        self.search_button.clicked.connect(self.open_search)
        layout.addWidget(self.search_button)
        return bar

    def _build_reader(self) -> QWidget:
        column = QWidget()
        layout = QVBoxLayout(column)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)
        layout.addWidget(self._build_search_bar())
        self.browser = QTextBrowser()
        self.browser.setObjectName("DocBody")
        self.browser.setFrameShape(QFrame.Shape.NoFrame)
        self.browser.setOpenLinks(False)
        self.browser.setOpenExternalLinks(False)
        self.browser.anchorClicked.connect(self._on_link)
        self.browser.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        layout.addWidget(self.browser, 1)
        return column

    def _build_search_bar(self) -> QFrame:
        bar = QFrame()
        bar.setObjectName("DocSearch")
        bar.setFixedHeight(SIZE["doc_search_h"])
        layout = QHBoxLayout(bar)
        layout.setContentsMargins(SPACE["lg"], 0, SPACE["md"], 0)
        layout.setSpacing(SPACE["sm"])
        layout.addStretch(1)
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText(tr("在文件中搜尋"))
        self.search_edit.setClearButtonEnabled(False)
        self.search_edit.setFixedWidth(SIZE["doc_search_w"])
        self.search_edit.textChanged.connect(self._on_search_text)
        self.search_edit.returnPressed.connect(self._on_search_enter)
        layout.addWidget(self.search_edit)
        self.search_count = label("", "meta")
        self.search_count.setMinimumWidth(round(text_width("000 / 000", TYPE["meta"].px, 400)))
        layout.addWidget(self.search_count)
        self.prev_button = IconButton("chev_u", tr("上一個"))
        self.prev_button.clicked.connect(self.find_previous)
        self.next_button = IconButton("chev_d", tr("下一個"))
        self.next_button.clicked.connect(self.find_next)
        self.close_search_button = IconButton("x", tr("關閉搜尋"))
        self.close_search_button.clicked.connect(self.close_search)
        for button in (self.prev_button, self.next_button, self.close_search_button):
            layout.addWidget(button)
        bar.hide()
        self.search_bar = bar
        return bar

    def _add_shortcuts(self) -> None:
        def add(keys: QKeySequence | QKeySequence.StandardKey, handler: Callable[[], None]) -> None:
            shortcut = QShortcut(QKeySequence(keys), self)
            shortcut.setContext(Qt.ShortcutContext.WindowShortcut)
            shortcut.activated.connect(handler)
            self._shortcuts.append(shortcut)

        self._shortcuts: list[QShortcut] = []
        add(QKeySequence.StandardKey.Find, self.open_search)
        add(QKeySequence(Qt.Key.Key_Escape), self._on_escape)
        add(QKeySequence(Qt.Key.Key_F3), self.find_next)
        add(QKeySequence(Qt.Modifier.SHIFT | Qt.Key.Key_F3), self.find_previous)

    # --- 開啟與切換 ---

    @property
    def current_key(self) -> str | None:
        return self._current

    def open(self, key: str, anchor: QWidget | None = None) -> bool:
        """顯示指定文件; 讀檔失敗時顯示錯誤並回傳 False (視窗保持原狀)

        視窗已經開著時只切文件並移到前面; 從隱藏開啟時置中於 anchor (主視窗)。
        """
        if not self.show_document(key):
            return False
        if not self.isVisible():
            self._center_on(anchor)
            self.show()
        self.raise_()
        self.activateWindow()
        self.browser.setFocus()
        return True

    def show_document(self, key: str) -> bool:
        """切到指定文件 (第一次要讀檔並轉換); 失敗時呼叫 on_error 並回傳 False"""
        if key == self._current and key in self._entries:
            return True
        entry = self._entries.get(key)
        if entry is None:
            entry = self._load(self._sources[key])
            if entry is None:
                self._sync_segments()
                return False
            self._entries[key] = entry
        if self._current is not None and self._current in self._entries:
            self._entries[self._current].scroll = self.browser.verticalScrollBar().value()
        self._current = key
        self.setWindowTitle(get_window_title(f"{entry.source.title} - Trim2Sort"))
        self.browser.setDocument(entry.document)
        self.toc.set_entries(entry.toc)
        self._sync_segments()
        self._relayout()
        self._programmatic_scroll = True
        self.browser.verticalScrollBar().setValue(entry.scroll)
        self._programmatic_scroll = False
        self._refresh_search()
        self._update_active()
        return True

    def _load(self, source: DocSource) -> DocEntry | None:
        try:
            text = read_document(source.path)
        except OSError as e:
            self._on_error(tr("無法開啟文件"), str(e))
            return None
        rendered = doc_markdown.render(text)
        document = QTextDocument(self)
        document.setUndoRedoEnabled(False)
        document.setDocumentMargin(0)
        document.setDefaultFont(theme.ui_font())
        document.setDefaultStyleSheet(doc_markdown.default_stylesheet())
        document.addResource(
            QTextDocument.ResourceType.ImageResource,
            QUrl(doc_markdown.QUOTE_ICON_RESOURCE),
            icons.pixmap("warn", tokens.WARNING, SIZE["icon"]),
        )
        document.setHtml(rendered.html)
        headings = list(rendered.headings)
        blocks = _heading_blocks(document)
        if len(blocks) != len(headings):  # 標題數對不上時目錄不可信: 寧可沒有目錄也不要指錯地方
            logger.error(
                tr(
                    "說明文件的標題數不一致：{path}（轉換 {expected}，排版 {actual}）",
                    path=source.path,
                    expected=len(headings),
                    actual=len(blocks),
                )
            )
            headings, blocks = [], []
        toc = [
            (heading.level, heading.text, index)
            for index, heading in enumerate(headings)
            if heading.level in source.toc_levels
        ]
        return DocEntry(source, document, headings, blocks, toc=toc)

    def _sync_segments(self) -> None:
        for key, segment in self._segments.items():
            segment.setChecked(key == self._current)

    def _center_on(self, anchor: QWidget | None) -> None:
        """置中於主視窗上方 (限制在該螢幕的可用範圍內); 沒有主視窗時置中於螢幕"""
        if anchor is not None:
            center = anchor.frameGeometry().center()
            screen = anchor.screen()
        else:
            screen = QApplication.primaryScreen()
            center = screen.availableGeometry().center() if screen else QPoint(0, 0)
        rect = QRect(QPoint(0, 0), self.size())
        rect.moveCenter(center)
        if screen is not None:
            area = screen.availableGeometry()
            rect.moveLeft(max(area.left(), min(rect.left(), area.right() - rect.width() + 1)))
            rect.moveTop(max(area.top(), min(rect.top(), area.bottom() - rect.height() + 1)))
        self.move(rect.topLeft())

    # --- 排版: 欄寬與正文行寬 ---

    def eventFilter(self, watched: QObject, event: QEvent) -> bool:
        if watched is self.browser and event.type() == QEvent.Type.Resize:
            self._reflow.start()
        return super().eventFilter(watched, event)

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self._apply_mode()
        self._reflow.start()

    def showEvent(self, event: QShowEvent) -> None:
        super().showEvent(event)
        self._apply_mode()
        self._relayout()

    def _relayout(self) -> None:
        """文件欄置中 (最寬 doc_col_w); 正文再限制在約 doc_prose_chars 個全形字, 表格與程式碼用整個欄"""
        entry = self._entries.get(self._current or "")
        available = self.browser.width() - self.browser.verticalScrollBar().sizeHint().width()
        margin = max(SPACE["xxl"], (available - SIZE["doc_col_w"]) // 2)
        self.browser.setViewportMargins(margin, SPACE["lg"], margin, SPACE["xxl"])
        if entry is None:
            return
        text_w = max(1, available - 2 * margin)
        prose_w = min(text_w, SIZE["doc_prose_chars"] * TYPE["doc_body"].px)
        _set_prose_margin(entry, text_w - prose_w)

    # --- 目錄 ---

    def _apply_mode(self) -> None:
        """視窗夠寬: 目錄固定在左側; 太窄: 目錄收起, 由「目錄」按鈕展開成浮在正文上的面板"""
        narrow = self.width() < SIZE["doc_narrow_below"]
        if narrow != self._narrow:
            self._narrow = narrow
            self._toc_open = False
            if narrow:
                self._body_layout.removeWidget(self.toc)
                self.toc.setParent(self._body)
                self.toc.hide()
            else:
                self._body_layout.insertWidget(0, self.toc)
                self.toc.show()
        self.toc_button.setVisible(narrow)
        if narrow and self._toc_open:
            self._place_toc_overlay()

    def _toggle_toc(self) -> None:
        if not self._narrow:
            return
        self._toc_open = not self._toc_open
        if self._toc_open:
            self._place_toc_overlay()
            self.toc.show()
            self.toc.raise_()
            self.toc.setFocus()
        else:
            self.toc.hide()

    def _place_toc_overlay(self) -> None:
        self.toc.setGeometry(0, 0, SIZE["doc_toc_w"], self._body.height())

    def _hide_toc_overlay(self) -> None:
        self._toc_open = False
        self.toc.hide()

    def _on_toc_clicked(self, item: QListWidgetItem) -> None:
        self.goto_heading(int(item.data(INDEX_ROLE)))
        if self._narrow:
            self._hide_toc_overlay()
        self.browser.setFocus()

    def goto_heading(self, index: int) -> None:
        """捲到第 index 個標題 (文件標題清單的序號), 目錄同步標示它"""
        entry = self._entries.get(self._current or "")
        if entry is None or not 0 <= index < len(entry.heading_blocks):
            return
        bar = self.browser.verticalScrollBar()
        top = self._heading_top(entry, index)
        self._programmatic_scroll = True
        bar.setValue(max(0, top - SPACE["lg"]))
        self._programmatic_scroll = False
        self._set_active(index)

    def _heading_top(self, entry: DocEntry, index: int) -> int:
        block = entry.document.findBlockByNumber(entry.heading_blocks[index])
        layout = entry.document.documentLayout()
        return int(layout.blockBoundingRect(block).top())

    def heading_top(self, index: int) -> int:
        """第 index 個標題在文件中的 y 座標 (測試與截圖用)"""
        entry = self._entries[self._current or ""]
        return self._heading_top(entry, index)

    def _on_scrolled(self, _value: int) -> None:
        if not self._programmatic_scroll:
            self._update_active()

    def _update_active(self) -> None:
        """依捲動位置找出目前章節: 最後一個頂端已經捲到畫面上緣以上的目錄標題; 捲到底時是最後一個"""
        entry = self._entries.get(self._current or "")
        if entry is None or not entry.toc:
            self._set_active(None)
            return
        bar = self.browser.verticalScrollBar()
        line = bar.value() + SPACE["lg"] + SPACE["xs"]
        found: int | None = entry.toc[0][2]  # 還沒捲到第一個標題 (文件開頭) 時標示第一節
        for _level, _text, index in entry.toc:
            if self._heading_top(entry, index) <= line:
                found = index
        if bar.maximum() > 0 and bar.value() >= bar.maximum():
            found = entry.toc[-1][2]
        self._set_active(found)

    def _set_active(self, index: int | None) -> None:
        self._active_heading = index
        self.toc.set_active(index)

    def headings(self) -> list[Heading]:
        """目前文件的所有標題 (依出現順序)"""
        entry = self._entries.get(self._current or "")
        return list(entry.headings) if entry is not None else []

    def active_heading_text(self) -> str | None:
        """目前標示的章節標題文字 (沒有時 None)"""
        return self.toc.active_text()

    # --- 連結 ---

    def _on_link(self, url: QUrl) -> None:
        """三種連結: 外部網址 → 系統瀏覽器; 文內錨點 → 捲到該節; 倉庫內的檔案 → 說明文件就切換, 其他用預設程式開"""
        scheme = url.scheme().lower()
        if scheme in EXTERNAL_SCHEMES:
            self._open_external(url)
            return
        if scheme == "" and url.path() == "" and url.hasFragment():
            self._scroll_to_slug(url.fragment())
            return
        entry = self._entries.get(self._current or "")
        base = entry.source.path.parent if entry is not None else Path.cwd()
        if url.isLocalFile():
            target = Path(url.toLocalFile())
        else:
            target = (base / unquote(url.path())).resolve()
        for source in self._sources.values():
            if _same_file(source.path, target):
                if self.show_document(source.key) and url.hasFragment():
                    self._scroll_to_slug(url.fragment())
                return
        if target.exists():
            self._open_external(QUrl.fromLocalFile(str(target)))
            return
        logger.error(tr("說明文件的連結指向不存在的檔案：{path}", path=target))
        self._on_error(tr("無法開啟文件"), tr("找不到檔案：\n{path}", path=target))

    def _open_external(self, url: QUrl) -> None:
        if not open_url(url):
            logger.error(tr("無法用預設程式開啟：{url}", url=url.toString()))
            self._on_error(
                tr("無法開啟文件"), tr("無法用預設程式開啟：\n{url}", url=url.toString())
            )

    def _scroll_to_slug(self, slug: str) -> None:
        entry = self._entries.get(self._current or "")
        if entry is None:
            return
        for index, heading in enumerate(entry.headings):
            if heading.slug == unquote(slug).lower() or heading.slug == slug:
                self.goto_heading(index)
                return

    # --- 搜尋 ---

    def open_search(self) -> None:
        """顯示搜尋列 (Ctrl+F): 游標進搜尋欄並選取原有的字, 已有關鍵字時立刻標示"""
        self.search_bar.show()
        self.search_edit.setFocus()
        self.search_edit.selectAll()
        self._refresh_search()

    def close_search(self) -> None:
        """關閉搜尋列並清掉標示, 焦點回到正文"""
        self.search_bar.hide()
        self._clear_matches()
        self.browser.setFocus()

    def search_is_open(self) -> bool:
        return not self.search_bar.isHidden()

    def _on_escape(self) -> None:
        """Esc: 先關搜尋列; 再按收起浮出的目錄; 再按關視窗"""
        if self.search_is_open():
            self.close_search()
        elif self._narrow and self._toc_open:
            self._hide_toc_overlay()
        else:
            self.close()

    def _on_search_text(self, _text: str) -> None:
        self._refresh_search()

    def _on_search_enter(self) -> None:
        if QApplication.keyboardModifiers() & Qt.KeyboardModifier.ShiftModifier:
            self.find_previous()
        else:
            self.find_next()

    def _refresh_search(self) -> None:
        """重新找出所有符合的位置 (關鍵字或文件變了): 全部標淡色, 從目前畫面上緣之後的第一個開始"""
        self._clear_matches()
        if not self.search_is_open():
            return
        query = self.search_edit.text()
        if not query:
            self._set_count("", failed=False)
            return
        document = self.browser.document()
        cursor = document.find(query)
        while not cursor.isNull():
            self._matches.append(QTextCursor(cursor))
            cursor = document.find(query, cursor)
        if not self._matches:
            self._set_count(tr("沒有符合的內容"), failed=True)
            return
        top = self.browser.verticalScrollBar().value()
        self._match_index = 0
        for index, match in enumerate(self._matches):
            if self._cursor_top(match) >= top:
                self._match_index = index
                break
        self._show_match(scroll=True)

    def _cursor_top(self, cursor: QTextCursor) -> int:
        layout = self.browser.document().documentLayout()
        block = cursor.block()
        line = block.layout().lineForTextPosition(cursor.position() - block.position())
        rect = layout.blockBoundingRect(block)
        offset = line.y() if line.isValid() else 0
        return int(rect.top() + offset)

    def find_next(self) -> None:
        self._step(1)

    def find_previous(self) -> None:
        self._step(-1)

    def _step(self, delta: int) -> None:
        if not self.search_is_open():
            self.open_search()
            return
        if not self._matches:
            return
        self._match_index = (self._match_index + delta) % len(self._matches)
        self._show_match(scroll=True)

    def _show_match(self, scroll: bool) -> None:
        selections = []
        for index, match in enumerate(self._matches):
            current = index == self._match_index
            format_ = QTextCharFormat()
            format_.setBackground(QColor(tokens.BRAND_YELLOW if current else tokens.YELLOW_TINT))
            format_.setForeground(QColor(tokens.ON_YELLOW if current else tokens.INK))
            selection = QTextEdit.ExtraSelection()
            selection.cursor = match
            selection.format = format_
            selections.append(selection)
        self.browser.setExtraSelections(selections)
        self._set_count(f"{self._match_index + 1} / {len(self._matches)}", failed=False)
        if scroll:
            self._scroll_to_match(self._matches[self._match_index])

    def _scroll_to_match(self, match: QTextCursor) -> None:
        """符合處不在畫面內時捲動, 讓它落在畫面上方三分之一"""
        bar = self.browser.verticalScrollBar()
        top = self._cursor_top(match)
        height = self.browser.viewport().height()
        if not bar.value() <= top <= bar.value() + height - TYPE["doc_body"].line:
            bar.setValue(max(0, top - height // 3))

    def _clear_matches(self) -> None:
        self._matches = []
        self._match_index = -1
        self.browser.setExtraSelections([])
        self._set_count("", failed=False)

    def _set_count(self, text: str, *, failed: bool) -> None:
        self.search_count.setText(text)
        set_role(self.search_count, "error" if failed else "meta")
        set_prop(self.search_edit, "error", failed)

    def search_status(self) -> tuple[int, int]:
        """(目前第幾個, 共幾個); 沒有符合時 (0, 0)"""
        if not self._matches:
            return 0, 0
        return self._match_index + 1, len(self._matches)


def _same_file(a: Path, b: Path) -> bool:
    try:
        return a.resolve() == b.resolve()
    except OSError:
        return False


def _heading_blocks(document: QTextDocument) -> list[int]:
    """文件裡所有標題區塊的編號 (依出現順序)"""
    numbers: list[int] = []
    block: QTextBlock = document.begin()
    while block.isValid():
        if block.blockFormat().headingLevel() > 0:
            numbers.append(block.blockNumber())
        block = block.next()
    return numbers


def _set_prose_margin(entry: DocEntry, margin: int) -> None:
    """表格以外的區塊 (段落、標題、清單項目) 設定右邊界, 讓正文比表格與程式碼區塊窄"""
    if entry.prose_margin == margin:
        return
    entry.prose_margin = margin
    document = entry.document
    cursor = QTextCursor(document)
    cursor.beginEditBlock()
    block = document.begin()
    while block.isValid():
        cursor.setPosition(block.position())
        if cursor.currentTable() is None:
            fmt = block.blockFormat()
            if fmt.rightMargin() != margin:
                fmt.setRightMargin(margin)
                cursor.setBlockFormat(fmt)
        block = block.next()
    cursor.endEditBlock()


__all__ = [
    "DocSource",
    "DocViewer",
    "TocList",
    "open_url",
    "read_document",
]
