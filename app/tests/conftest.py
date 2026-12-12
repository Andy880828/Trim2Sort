"""測試共用設定

外殼測試 (test_ui_shell.py) 測的是外殼與頁面之間的介面, 不是分析流程, 所以它的主視窗用
placeholder_page.PlaceholderPage 當頁面; 真正的分析頁由 test_ui_pages.py 測。這裡只替外殼測試換掉頁面類別。
"""

from collections.abc import Iterator
from typing import ClassVar

from placeholder_page import PlaceholderPage
import pytest

from src.ui import main_window


class PlaceholderNgs(PlaceholderPage):
    mode_key: ClassVar[str] = "ngs"
    mode_name: ClassVar[str] = "NGS"
    title_text: ClassVar[str] = "NGS page (placeholder)"


class PlaceholderSanger(PlaceholderPage):
    mode_key: ClassVar[str] = "sanger"
    mode_name: ClassVar[str] = "Sanger"
    title_text: ClassVar[str] = "Sanger page (placeholder)"


@pytest.fixture(autouse=True)
def _placeholder_pages_for_shell_tests(
    request: pytest.FixtureRequest, monkeypatch: pytest.MonkeyPatch
) -> Iterator[None]:
    if request.module.__name__.endswith("test_ui_shell"):
        monkeypatch.setattr(main_window, "NgsPage", PlaceholderNgs)
        monkeypatch.setattr(main_window, "SangerPage", PlaceholderSanger)
    yield
