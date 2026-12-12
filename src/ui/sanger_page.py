"""Sanger 分析頁 (佔位: 之後整個換掉, 介面見 page_base.AnalysisPageBase)"""

from PySide6.QtWidgets import QLabel, QVBoxLayout

from src.ui.page_base import AnalysisPageBase, Shell
from src.ui.tokens import WORK_PAD_TOP, WORK_PAD_X
from src.ui.widgets import set_role


class SangerPage(AnalysisPageBase):
    mode_key = "sanger"

    def __init__(self, shell: Shell) -> None:
        super().__init__(shell)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(WORK_PAD_X, WORK_PAD_TOP, WORK_PAD_X, WORK_PAD_TOP)
        title = QLabel("Sanger")
        set_role(title, "page_title")
        layout.addWidget(title)
        layout.addWidget(QLabel("Not implemented yet"))
        layout.addStretch(1)

    def mode_title(self) -> str:
        return "Sanger"

    def is_running(self) -> bool:
        return False

    def request_stop(self) -> None:
        return None

    def on_other_mode_running(self, mode_title: str | None) -> None:
        return None

    def on_ref_changed(self) -> None:
        return None
