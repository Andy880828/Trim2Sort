"""開發用截圖工具: 建立主視窗、切到指定狀態, 存成 PNG (不開始任何分析)

Developer tool: build the main window in a given state and save a screenshot.

用法: uv run python scripts/ui_preview.py --lang en --mode sanger --size 900x540 --state banners --out shots
狀態寫在 STATES 對照表, 新增畫面狀態時加一列即可。介面記錄 (ui_state) 指到暫存檔,
不會動到 logs/ui_state.json。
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

from PySide6.QtCore import QCoreApplication
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import QApplication

from src.ui import main_window
from src.ui.main_window import BannerSpec, MainWindow, StartupInfo
from src.ui.theme import apply_theme
from src.utils import ui_state
from src.utils.i18n import set_language, tr
from src.utils.path_utils import get_window_icon_path
from src.utils.tools import AppVersion, ToolStatus

PREVIEW_TOOLS = ("cutadapt", "vsearch", "blastn")
SETTLE_MS = 400  # 建好視窗後等動畫與排版穩定再截圖


@dataclass(frozen=True)
class State:
    """一個畫面狀態: prepare 在建立視窗前執行 (置換資料來源), apply 在視窗建好後執行"""

    prepare: Callable[["PreviewEnv"], None] | None = None
    apply: Callable[[MainWindow], None] | None = None
    startup: Callable[[], StartupInfo] | None = None


@dataclass
class PreviewEnv:
    """預覽用的假資料: 對照表路徑與產生日期"""

    ref_path: str
    generated_at: datetime | None


def fake_startup(problem: str | None = None, behind: int = 0) -> StartupInfo:
    version = AppVersion("dd7dd60", "main", behind, ("src/ui/rail.py",) if behind else (), "4.5.0")
    statuses = [
        ToolStatus(name, Path(name), None, "1.0", problem if name == "vsearch" else None)
        for name in PREVIEW_TOOLS
    ]
    return StartupInfo(version, statuses, [])


def _banners(window: MainWindow) -> None:
    """三種橫幅 (不是最新、工具失敗、下載失敗) 同時出現"""
    detail = "\n".join(f"line {i}: example detail text" for i in range(1, 6))
    window.add_banner(BannerSpec("outdated", "warning", tr("程式不是最新版本"), detail))
    window.add_banner(
        BannerSpec("tools", "error", tr("工具檢查失敗: {names}", names="vsearch"), detail)
    )
    window.add_banner(
        BannerSpec(
            "download",
            "warning",
            tr("工具自動下載失敗, 使用中的版本可能與清單不同"),
            detail,
        )
    )
    window.banners[0].toggle_detail()


def _log_open(window: MainWindow) -> None:
    logger = logging.getLogger("preview")
    logger.info("Sample info line: started")
    logger.warning("Sample warning line: reference table is old")
    logger.error("Sample error line: could not read file")
    window.log_panel.set_open(True, animate=False)


def _ref_stale(env: PreviewEnv) -> None:
    env.generated_at = datetime.now() - timedelta(days=700)


def _ref_missing(env: PreviewEnv) -> None:
    env.ref_path = ""
    env.generated_at = None


# 狀態名稱 → 畫面狀態 (新增狀態時在這裡加一列)
STATES: dict[str, State] = {
    "default": State(),
    "banners": State(apply=_banners),
    "log-open": State(apply=_log_open),
    "ref-stale": State(prepare=_ref_stale),
    "ref-missing": State(prepare=_ref_missing),
}


def parse_size(text: str) -> tuple[int, int]:
    width, _, height = text.lower().partition("x")
    return int(width), int(height)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--lang", choices=("zh", "en"), default="zh")
    parser.add_argument("--mode", choices=("ngs", "sanger"), default="ngs")
    parser.add_argument("--size", default="1040x660", help="window size, e.g. 1040x660")
    parser.add_argument("--state", choices=sorted(STATES), default="default")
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
    ui_state.save_mode(args.mode)

    ref_file = temp / "ref_20261212.xlsx"
    ref_file.write_bytes(b"")
    env = PreviewEnv(str(ref_file), datetime.now() - timedelta(days=3))
    state = STATES[args.state]
    if state.prepare:
        state.prepare(env)
    # 把對照表的資料來源換成假資料 (換掉 main_window 模組內的名稱)
    mock.patch.object(main_window, "find_latest_ref_file", lambda: env.ref_path).start()
    mock.patch.object(main_window, "read_reference_date", lambda _path: env.generated_at).start()

    app = QApplication(sys.argv[:1])
    app.setWindowIcon(QIcon(str(get_window_icon_path())))
    apply_theme(app)
    window = MainWindow(startup=state.startup() if state.startup else fake_startup())
    width, height = parse_size(args.size)
    window.setGeometry(20, 20, width, height)
    window.show()
    if state.apply:
        state.apply(window)
    # 等排版與動畫穩定
    deadline = datetime.now() + timedelta(milliseconds=SETTLE_MS)
    while datetime.now() < deadline:
        QCoreApplication.processEvents()
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    target = out / f"{args.state}_{args.mode}_{args.lang}_{width}x{height}.png"
    if not window.grab().save(str(target)):
        print(f"cannot save {target}", file=sys.stderr)
        return 1
    print(target)
    return 0


if __name__ == "__main__":
    sys.exit(main())
