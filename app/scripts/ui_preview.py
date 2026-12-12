"""開發用截圖工具: 建立主視窗、切到指定狀態, 存成 PNG (不開始任何分析)

Developer tool: build the main window in a given state and save a screenshot.

用法: uv run python scripts/ui_preview.py --lang en --size 900x540 --state banners --out shots
--help 會列出全部狀態。狀態寫在 STATES 對照表, 新增畫面狀態時加一列即可。
介面記錄 (ui_state) 指到暫存檔, 不會動到 logs/ui_state.json。
目前頁面是外殼的佔位頁 (page_base.PlaceholderPage); 真正的分析頁與結果頁改寫後再補它們的狀態。

tests/test_i18n.py 的英文模式稽核也用 STATES 逐一擺出畫面 (open_state), 所以這裡的狀態就是稽核的範圍。
"""

import argparse
from collections.abc import Callable
from dataclasses import dataclass
from datetime import datetime, timedelta
import logging
import os
from pathlib import Path
import sys
import tempfile
from unittest import mock

# Windows 的 offscreen 平台沒有系統字型 (字會變成方框), 所以預設用真實視窗平台 (截圖時會短暫出現視窗)
if "--offscreen" in sys.argv:
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from PySide6.QtCore import QCoreApplication, QPoint
from PySide6.QtGui import QColor, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import QApplication, QWidget

from src.ui import fish_lines, main_window
from src.ui.fish_lines import Say
from src.ui.main_window import BannerSpec, MainWindow, StartupInfo
from src.ui.page_base import PlaceholderPage
from src.ui.theme import apply_theme
from src.utils import ui_state
from src.utils.i18n import set_language, tr
from src.utils.path_utils import get_window_icon_path
from src.utils.tools import AppVersion, ToolStatus

PREVIEW_TOOLS = ("cutadapt", "vsearch", "blastn")
SETTLE_MS = 400  # 建好視窗後等動畫與排版穩定再截圖
COMPACT_SIZE = "1093x545"
DEFAULT_SIZE = "1040x660"


@dataclass(frozen=True)
class State:
    """一個畫面狀態

    prepare 在建立視窗前執行 (置換資料來源), apply 在視窗建好後執行; grab 指定要截圖的元件,
    render 自己產生圖 (選單這類獨立視窗、多張合成); size 是這個狀態預設的視窗大小。
    """

    prepare: Callable[["PreviewEnv"], None] | None = None
    apply: Callable[[MainWindow], None] | None = None
    startup: Callable[[], StartupInfo] | None = None
    grab: Callable[[MainWindow], QWidget] | None = None
    render: Callable[[MainWindow], QPixmap] | None = None
    size: str | None = None


@dataclass
class PreviewEnv:
    """預覽用的假資料: 對照表路徑與產生日期"""

    ref_path: str
    generated_at: datetime | None


def fake_startup(problem: str | None = None, behind: int = 0) -> StartupInfo:
    version = AppVersion("dd7dd60", "main", behind, ("src/ui/rail.py",) if behind else (), "5.0.0")
    statuses = [
        ToolStatus(name, Path(name), None, "1.0", problem if name == "vsearch" else None)
        for name in PREVIEW_TOOLS
    ]
    return StartupInfo(version, statuses, [])


def settle(milliseconds: int = SETTLE_MS) -> None:
    """處理事件一小段時間, 讓排版與動畫穩定"""
    deadline = datetime.now() + timedelta(milliseconds=milliseconds)
    while datetime.now() < deadline:
        QCoreApplication.processEvents()


def _page(window: MainWindow) -> PlaceholderPage:
    page = window.page
    assert isinstance(page, PlaceholderPage)
    return page


# --- 狀態 ---


def _banners(window: MainWindow) -> None:
    """三種橫幅 (不是最新、工具失敗、下載失敗) 同時出現"""
    detail = "\n".join(f"line {i}: example detail text" for i in range(1, 6))
    window.add_banner(
        BannerSpec(
            "outdated",
            "warning",
            tr("程式不是最新版本"),
            detail,
            fish_lines.notice_text("outdated"),
        )
    )
    window.add_banner(
        BannerSpec(
            "tools",
            "error",
            tr("工具檢查失敗: {names}", names="vsearch"),
            detail,
            fish_lines.notice_text("tools"),
        )
    )
    window.banners[0].toggle_detail()


def _log_open(window: MainWindow) -> None:
    logger = logging.getLogger("preview")
    logger.info("Sample info line: started")
    logger.warning("Sample warning line: reference table is old")
    logger.error("Sample error line: could not read file")
    window.log_panel.set_open(True, animate=False)


def _running(window: MainWindow) -> None:
    page = _page(window)
    page.set_fact("12:48")
    page.set_say(fish_lines.pick_running("ngs", "H", 20.0, 0.0, 0.0))
    page.set_running(True)
    window.bottom.set_progress(0.87, animate=False)


def _results_tab(window: MainWindow) -> None:
    page = _page(window)
    page.set_result_count(10)
    page.set_current_tab("results")


def _sanger(window: MainWindow) -> None:
    window.select_mode("sanger")


def _menu_pixmap(window: MainWindow, open_menu: Callable[[], None]) -> QPixmap:
    """打開選單後從螢幕截下整個視窗 (選單是獨立的彈出視窗, widget.grab 看不到)"""
    open_menu()
    settle(300)
    screen = window.screen()
    origin = window.mapToGlobal(QPoint(0, 0))
    return screen.grabWindow(0, origin.x(), origin.y(), window.width(), window.height())


class _NoEgg:
    """選句用的亂數: 固定不出彩蛋"""

    def random(self) -> float:
        return 0.99

    def randrange(self, stop: int, /) -> int:
        return 0


def mood_says() -> list[Say]:
    """七種神情與各自的預設句"""
    return [
        fish_lines.pick_form("ngs", ()),
        fish_lines.pick_running("ngs", "H", 20.0, 0.0, 0.0),
        fish_lines.pick_running("ngs", "H", 200.0, 100.0, 70.0),
        fish_lines.pick_cancelled(),
        fish_lines.pick_finished(10, 10, 0, _NoEgg()),
        fish_lines.pick_finished(10, 7, 3, _NoEgg()),
        fish_lines.pick_flow_error(),
    ]


def _fish_moods(window: MainWindow) -> QPixmap:
    """七種神情各一張側邊欄, 橫向合成一張圖 (每張都是真的畫面, 不是另外繪製)"""
    shots: list[QPixmap] = []
    for say in mood_says():
        _page(window).set_say(say)
        window.rail.companion.set_say(say, animate=False)
        settle(350)  # 等 200ms 交叉淡化結束
        shots.append(window.rail.grab())
    width = sum(shot.width() for shot in shots)
    sheet = QPixmap(width, max(shot.height() for shot in shots))
    sheet.fill(QColor("#000000"))
    painter = QPainter(sheet)
    x = 0
    for shot in shots:
        painter.drawPixmap(x, 0, shot)
        x += shot.width()
    painter.end()
    return sheet


# 狀態名稱 → 畫面狀態 (新增狀態時在這裡加一列)
STATES: dict[str, State] = {
    "default": State(),
    "banners": State(apply=_banners),
    "log-open": State(apply=_log_open),
    "menu-footer": State(render=lambda w: _menu_pixmap(w, w._show_version_menu)),
    "menu-language": State(render=lambda w: _menu_pixmap(w, w._show_language_menu)),
    "compact": State(size=COMPACT_SIZE, apply=_running),
    "running": State(apply=_running),
    "results-tab": State(apply=_results_tab),
    "sanger": State(apply=_sanger),
    "fish-moods": State(render=_fish_moods),
}


def parse_size(text: str) -> tuple[int, int]:
    width, _, height = text.lower().partition("x")
    return int(width), int(height)


def open_state(name: str, size: str | None = None) -> tuple[MainWindow, QWidget]:
    """建立主視窗並擺到指定狀態; 回傳 (主視窗, 要截圖或稽核的元件)

    呼叫前要先建好 QApplication、套用主題、設定語言並把 ui_state.STATE_FILE 指到暫存檔。
    對照表的資料來源會換成假資料 (換掉 main_window 模組內的名稱, 呼叫端不需還原)。
    render 型的狀態沒有單一元件, 此時回傳主視窗本身 (呼叫端用 render_state 取圖)。
    """
    temp = Path(tempfile.mkdtemp(prefix="trim2sort_preview_"))
    ref_file = temp / "ref_20261212.xlsx"
    ref_file.write_bytes(b"")
    env = PreviewEnv(str(ref_file), datetime.now() - timedelta(days=3))
    state = STATES[name]
    if state.prepare:
        state.prepare(env)
    mock.patch.object(main_window, "find_latest_ref_file", lambda: env.ref_path).start()
    mock.patch.object(main_window, "read_reference_date", lambda _path: env.generated_at).start()
    window = MainWindow(startup=state.startup() if state.startup else fake_startup())
    width, height = parse_size(size or state.size or DEFAULT_SIZE)
    window.setGeometry(20, 20, width, height)
    window.show()
    settle()
    if state.apply:
        state.apply(window)
    target: QWidget = window
    if state.grab:
        target = state.grab(window)
    return window, target


def render_state(name: str, window: MainWindow, target: QWidget) -> QPixmap:
    """取得該狀態的圖 (有 render 的狀態用它, 其餘截 target)"""
    render = STATES[name].render
    if render is not None:
        return render(window)
    settle()
    return target.grab()


def main() -> int:
    parser = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawTextHelpFormatter
    )
    parser.add_argument("--lang", choices=("zh", "en"), default="zh")
    parser.add_argument("--size", default=None, help="window size, e.g. 1040x660")
    parser.add_argument(
        "--state",
        choices=sorted(STATES),
        default="default",
        help="screen state (default: %(default)s)",
    )
    parser.add_argument("--out", default="ui_shots", help="output folder")
    parser.add_argument(
        "--offscreen",
        action="store_true",
        help="use the offscreen platform (no fonts; layout debugging only)",
    )
    args = parser.parse_args()

    set_language(args.lang)
    logging.getLogger().setLevel(logging.INFO)
    temp = Path(tempfile.mkdtemp(prefix="trim2sort_preview_"))
    ui_state.STATE_FILE = temp / "ui_state.json"  # 不可寫到專案的 logs/ui_state.json

    app = QApplication(sys.argv[:1])
    app.setWindowIcon(QIcon(str(get_window_icon_path())))
    apply_theme(app)
    window, target_widget = open_state(args.state, args.size)
    pixmap = render_state(args.state, window, target_widget)
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    size = args.size or STATES[args.state].size or DEFAULT_SIZE
    target = out / f"{args.state}_{args.lang}_{size}.png"
    if not pixmap.save(str(target)):
        print(f"cannot save {target}", file=sys.stderr)
        return 1
    print(target)
    return 0


if __name__ == "__main__":
    sys.exit(main())
