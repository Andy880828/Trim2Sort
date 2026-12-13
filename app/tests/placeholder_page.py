"""外殼測試用的頁面替身 (測試程式, 不屬於產品)

兩個分頁、一行標題、空的底部列、固定的 say(); 用 set_* 方法操作狀態, 不做任何分析。
外殼測試 (test_ui_shell.py) 測的是外殼與頁面之間的介面; 要設定「執行中」「有結果」這類狀態,
真的頁面得開始分析, 所以用替身。真正的頁面由 test_ui_pages.py 測。
"""

from typing import ClassVar

from PySide6.QtWidgets import QLabel, QVBoxLayout, QWidget

from src.ui import tokens
from src.ui.fish_lines import Mood, Say, line_text
from src.ui.page_base import TAB_ANALYSIS, TAB_RESULTS, AnalysisPageBase, Shell, TabSpec
from src.utils.i18n import tr


class PlaceholderPage(AnalysisPageBase):
    """最小的頁面替身; tests/conftest.py 在外殼測試裡把它換進主視窗"""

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
        return tr(f"{self.mode_name} 分析")  # 與真頁面相同的鍵 ("NGS 分析" / "Sanger 分析")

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

    def setup_tab_order(self) -> None:
        pass  # 替身頁面沒有表單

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
