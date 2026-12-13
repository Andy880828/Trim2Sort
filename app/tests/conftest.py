"""測試共用設定

外殼測試 (test_ui_shell.py) 測的是外殼與頁面之間的介面, 不是分析流程, 所以它的主視窗用
placeholder_page.PlaceholderPage 當頁面; 真正的分析頁由 test_ui_pages.py 測。這裡只替外殼測試換掉頁面類別。
"""

from collections.abc import Iterator
from pathlib import Path
from typing import ClassVar

from placeholder_page import PlaceholderPage
import pytest

from src import primers, sanger
from src.ui import fish_lines, main_window
from src.utils.i18n import tr


class PlaceholderNgs(PlaceholderPage):
    mode_key: ClassVar[str] = "ngs"
    mode_name: ClassVar[str] = "NGS"
    title_text: ClassVar[str] = "NGS page (placeholder)"


class PlaceholderSanger(PlaceholderPage):
    mode_key: ClassVar[str] = "sanger"
    mode_name: ClassVar[str] = "Sanger"
    title_text: ClassVar[str] = "Sanger page (placeholder)"


class PlaceholderDatabase(PlaceholderPage):
    mode_key: ClassVar[str] = "database"
    mode_name: ClassVar[str] = "Database"
    title_text: ClassVar[str] = "Database page (placeholder)"

    def mode_title(self) -> str:
        return tr("資料庫")  # 與真頁面相同的鍵


class _FirstChoice:
    """蝦虎選句的預設亂數 (測試用): 一律挑候選的第一句、永遠不觸發彩蛋, 讓畫面測試的句子固定"""

    def random(self) -> float:
        return 0.99

    def randrange(self, stop: int, /) -> int:
        return 0


@pytest.fixture(autouse=True)
def custom_primers_file(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    """每個測試的自訂 Primer 檔都在暫存資料夾 (不可讀寫真的 ref/custom_primers.json)"""
    path = tmp_path / "ref" / "custom_primers.json"
    monkeypatch.setattr(primers, "CUSTOM_FILE", path)
    return path


@pytest.fixture(autouse=True)
def _no_legacy_sanger_database(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """Sanger 頁第一次開啟會帶入 Trim2Sort 資料夾底下的 db-12S / db-CO1: 測試不可受開發機上真的資料夾影響"""
    monkeypatch.setattr(sanger, "get_workspace_root", lambda: tmp_path / "workspace")


@pytest.fixture(autouse=True)
def _fixed_fish_rng(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(fish_lines, "_DEFAULT_RNG", _FirstChoice())


@pytest.fixture(autouse=True)
def _placeholder_pages_for_shell_tests(
    request: pytest.FixtureRequest, monkeypatch: pytest.MonkeyPatch
) -> Iterator[None]:
    if request.module.__name__.endswith("test_ui_shell"):
        monkeypatch.setattr(main_window, "NgsPage", PlaceholderNgs)
        monkeypatch.setattr(main_window, "SangerPage", PlaceholderSanger)
        monkeypatch.setattr(main_window, "DatabasePage", PlaceholderDatabase)
    yield
