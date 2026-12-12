"""開發用截圖工具: 建立主視窗、切到指定狀態, 存成 PNG (不開始任何分析)

Developer tool: build the main window in a given state and save a screenshot.

用法: uv run python scripts/ui_preview.py --lang en --mode sanger --size 900x540 --state banners --out shots
--help 會列出全部狀態 (含結果分頁、對話框與說明視窗)。狀態寫在 STATES 對照表, 新增畫面狀態時加一列即可。
介面記錄 (ui_state) 指到暫存檔, 不會動到 logs/ui_state.json。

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

from PySide6.QtCore import QCoreApplication, Qt
from PySide6.QtGui import QIcon
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QWidget

from src.ngs import NGS_STEPS, AnalysisReport, SampleOutcome, SampleStatus
from src.sanger import SangerReport
from src.ui import main_window, results_view
from src.ui.analysis import AnalysisPage, BarMode, StripMode, _Sticky
from src.ui.main_window import BannerSpec, MainWindow, StartupInfo
from src.ui.ngs_page import NgsPage
from src.ui.sanger_page import SangerPage
from src.ui.theme import apply_theme
from src.utils import ui_state
from src.utils.background import PreflightError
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
    # 要截圖的元件 (預設是主視窗); 設定對話框這類獨立視窗用它
    grab: Callable[[MainWindow], QWidget] | None = None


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


# --- 分析頁的假資料 (空檔案與假資料庫檔放在暫存資料夾; 不呼叫 prepare_*_run, 不做任何分析) ---


def _make_ngs_folders(
    pairing_problem: bool = False, previous_outputs: bool = True, sample_count: int = 12
) -> dict[str, str]:
    root = Path(tempfile.mkdtemp(prefix="trim2sort_preview_data_"))
    database = root / "db" / "12S"
    database.mkdir(parents=True)
    for name in ("12S_fish_v3.nal", "12S_fish_v3.ndb", "taxdb.btd", "taxdb.bti"):
        (database / name).write_bytes(b"")
    samples = root / "run_1203"
    samples.mkdir()
    for i in range(1, sample_count + 1):
        for mate in ("R1", "R2"):
            (samples / f"site{i}_{mate}.fastq").write_bytes(b"")
    if pairing_problem:
        (samples / "site3_R2.fastq").unlink()
        (samples / "site9_R1.fastq").unlink()
        (samples / "notes.fastq").write_bytes(b"")
    outputs = root / "out_1203"
    outputs.mkdir()
    if previous_outputs:
        (outputs / "A_primer_trimming").mkdir()
    return {
        "database_dir": str(database),
        "database": "(Combined) 12S_fish_v3",
        "samples": str(samples),
        "outputs": str(outputs),
    }


def _ngs(window: MainWindow) -> NgsPage:
    window.select_mode("ngs", remember=False)
    page = window.pages["ngs"]
    assert isinstance(page, NgsPage)
    return page


def _sanger(window: MainWindow) -> SangerPage:
    window.select_mode("sanger", remember=False)
    page = window.pages["sanger"]
    assert isinstance(page, SangerPage)
    return page


def _ngs_empty(window: MainWindow) -> None:
    _ngs(window)


def _ngs_partial(window: MainWindow) -> None:
    folders = _make_ngs_folders()
    _ngs(window).fill(database_dir=folders["database_dir"], database=folders["database"])


def _ngs_ready(window: MainWindow) -> None:
    _ngs(window).fill(**_make_ngs_folders())


def _ngs_pairing(window: MainWindow) -> None:
    page = _ngs(window)
    page.fill(**_make_ngs_folders(pairing_problem=True))
    page.samples_row.toggle_list()


def _ngs_preflight(window: MainWindow) -> None:
    page = _ngs(window)
    page.fill(**_make_ngs_folders())
    message = tr(
        "以下檔案無法刪除, 請先關閉使用中的程式 (如 Excel) 再試:\n\n{files}",
        files="D:\\out_1203\\I_sorted_blasts\\site1.xlsx\nD:\\out_1203\\I_sorted_blasts\\site2.xlsx",
    )
    page._show_preflight(PreflightError("outputs", tr("輸出資料夾有檔案被占用"), message))
    page.outputs_row.toggle_list()


def _show_running(page: AnalysisPage, text: str, fraction: float, cancelling: bool = False) -> None:
    """直接把元件擺成執行中 (只設定畫面, 沒有真的分析)"""
    steps = len(page.action.strip._steps)
    mode = StripMode.CANCELLING if cancelling else StripMode.RUNNING
    page._set_form_locked(True)
    page.on_running_ui(True)
    page.action.strip.set_progress(mode, min(int(fraction * steps), steps - 1))
    if cancelling:
        page.action.set_mode(BarMode.CANCELLING, tr("取消中: 本步驟結束後停止"), "warning")
    else:
        page.action.set_mode(BarMode.RUNNING, text, "muted")
    page.action.set_progress(fraction, animate=False)
    page.action.start_clock(252)


def _ngs_running(window: MainWindow) -> None:
    page = _ngs(window)
    page.fill(**_make_ngs_folders())
    label = tr(NGS_STEPS[2].label)
    _show_running(
        page,
        tr("步驟 {number}/{total} {label}: {name}", number=3, total=9, label=label, name="site2"),
        0.3,
    )


def _ngs_cancelling(window: MainWindow) -> None:
    page = _ngs(window)
    page.fill(**_make_ngs_folders())
    _show_running(page, "", 0.3, cancelling=True)


def _show_cancelled(page: AnalysisPage, stopped_at: int) -> None:
    """取消後的畫面: 已完成的色塊保留, 停止的那一格標警告框"""
    page.action.strip.set_progress(StripMode.CANCELLED, stopped_at)
    page._sticky = _Sticky(
        BarMode.CANCELLED, tr("已取消。輸出資料夾內是未完成的中間檔, 請勿使用。"), "warning"
    )
    page._refresh_action()


def _ngs_cancelled(window: MainWindow) -> None:
    page = _ngs(window)
    page.fill(**_make_ngs_folders())
    _show_cancelled(page, 3)


def _make_sanger_folders() -> dict[str, str]:
    root = Path(tempfile.mkdtemp(prefix="trim2sort_preview_data_"))
    samples = root / "ab1"
    samples.mkdir()
    for i in range(1, 25):
        (samples / f"S{i:02d}.ab1").write_bytes(b"")
    outputs = root / "out"
    outputs.mkdir()
    return {"samples": str(samples), "outputs": str(outputs), "database": "Teleostei-12S"}


def _sanger_ready(window: MainWindow) -> None:
    _sanger(window).fill(**_make_sanger_folders())


def _sanger_running(window: MainWindow) -> None:
    page = _sanger(window)
    page.fill(**_make_sanger_folders())
    _show_running(
        page, tr("步驟 {step}/{total} {name}", step=3, total=4, name=tr("BLAST 比對")), 0.55
    )


def _settings_dialog(window: MainWindow) -> QWidget:
    dialog = _ngs(window).make_settings_dialog()
    dialog.show()
    return dialog


def _settings_error_dialog(window: MainWindow) -> QWidget:
    dialog = _ngs(window).make_settings_dialog()
    dialog.mode_combo.setCurrentIndex(1)
    dialog.forward_edit.setText("GTCGGTAAAACTCGTGCCAGC!X")
    dialog.quality_edit.setText("abc")
    dialog.show()
    dialog.accept()
    return dialog


def _sanger_empty(window: MainWindow) -> None:
    _sanger(window)


def _sanger_preflight(window: MainWindow) -> None:
    page = _sanger(window)
    page.fill(**_make_sanger_folders())
    message = tr(
        "找不到資料庫 {name}。\nSanger 分析的資料庫需放在專案資料夾下的 {folder}\\ :\n{path}",
        name="Teleostei-12S",
        folder="db-12S",
        path="D:\\Trim2Sort\\db-12S\\12S_Osteichthyes_db",
    )
    page._show_preflight(PreflightError("database", tr("找不到資料庫"), message))


def _sanger_cancelled(window: MainWindow) -> None:
    page = _sanger(window)
    page.fill(**_make_sanger_folders())
    _show_cancelled(page, 2)


def _guide(window: MainWindow) -> QWidget:
    window.open_guide()
    return window._viewers["README.md"]


def _changelog(window: MainWindow) -> QWidget:
    window.open_changelog()
    return window._viewers["docs/CHANGELOG.md"]


# --- 結果分頁 (假的報告; 不開檔、不分析) ---

RESULT_DIR = Path(r"D:\eDNA_Data\out_1203\I_sorted_blasts")  # 假路徑: 不會被開啟
LONG_ERROR = (
    "Command 'blastn -query site7.fasta -db 12S_fish_v3' returned non-zero exit status 1\n"
    "BLAST Database error: No alias or index file found for nucleotide database "
    "[D:\\eDNA_Data\\db\\12S_fish_v3] in search path\n"
    + "\n".join(f"  traceback line {i}: example frame" for i in range(1, 25))
)


def _ok(name: str, otus: int | None, species: int | None, reads: int | None) -> SampleOutcome:
    return SampleOutcome(
        name, SampleStatus.OK, "", otus, species, reads, RESULT_DIR / f"{name}_zh_added.xlsx"
    )


def _ngs_ok_rows(with_counts: bool) -> list[SampleOutcome]:
    counts = [(69, 39, 48210), (12, 8, 9_876), (101, 55, 120_345), (3, 2, 410), (47, 30, 22_001)]
    names = ["site1", "site2", "site10", "site4", "site5", "site6", "site8", "site9"]
    return [
        _ok(name, *(counts[i % len(counts)] if with_counts else (None, None, None)))
        for i, name in enumerate(names)
    ]


def ngs_report(state: str) -> AnalysisReport:
    """NGS 結果分頁的假報告; state 是 results-ngs-* 的狀態名稱"""
    if state == "results-ngs-all-failed":
        outcomes = tuple(
            SampleOutcome(f"site{i}", SampleStatus.FAILED, "BLAST step: exit status 1")
            for i in range(1, 5)
        )
        return AnalysisReport(outcomes, (), RESULT_DIR.parent)
    ok = _ngs_ok_rows(with_counts=state != "results-ngs-no-counts")
    if state == "results-ngs-all-ok":
        return AnalysisReport(tuple(ok), (), RESULT_DIR)
    outcomes = [
        *ok,
        SampleOutcome("site7", SampleStatus.FAILED, "BLAST step: " + LONG_ERROR.splitlines()[0]),
        SampleOutcome("site3", SampleStatus.EMPTY, "No read pair merged"),
    ]
    if state == "results-ngs-no-counts":
        return AnalysisReport(tuple(outcomes), (), RESULT_DIR)
    stale = (datetime.now() - timedelta(days=437)).date().isoformat()
    warnings = (
        ("No Chinese-name version was produced: reference table not found",)
        if state == "results-ngs-partial"
        else ()
    )
    notes = (f"Reference table generated {stale}, 437 days old",)
    return AnalysisReport(tuple(outcomes), warnings, RESULT_DIR, notes)


def sanger_report(state: str) -> SangerReport:
    """Sanger 結果分頁的假報告; state 是 results-sanger-* 的狀態名稱"""
    unmatched = () if state == "results-sanger-all-matched" else ("A03", "B12", "C07")
    return SangerReport(
        total=24,
        matched=24 - len(unmatched),
        unmatched=unmatched,
        result_file=RESULT_DIR.parent / "12.12_N=24.xlsx",
        zh_file=RESULT_DIR.parent / "12.12_N=24_zh.xlsx",
        warnings=(),
    )


def _results(mode: str, show: Callable[[AnalysisPage], None]) -> Callable[[MainWindow], None]:
    """在完整主視窗的「結果」分頁擺出結果 (與分析結束後使用者看到的相同)"""

    def apply(window: MainWindow) -> None:
        page = _ngs(window) if mode == "ngs" else _sanger(window)
        show(page)
        page._show_results_tab()

    return apply


def _show_ngs(state: str) -> Callable[[AnalysisPage], None]:
    return lambda page: page.results.show_ngs_report(ngs_report(state))


def _show_sanger(state: str) -> Callable[[AnalysisPage], None]:
    return lambda page: page.results.show_sanger_report(sanger_report(state))


def _tab_focus(window: MainWindow) -> None:
    """「結果」分頁開著, 鍵盤焦點停在分頁列 (確認焦點框看得到)"""
    _results("ngs", _show_ngs("results-ngs-all-ok"))(window)
    page = _ngs(window)
    window.activateWindow()
    page.tabs.setFocus(Qt.FocusReason.TabFocusReason)


def _clicked_button(window: MainWindow) -> None:
    """滑鼠點過次要按鈕後: 不可留下焦點框 (開資料夾的動作已換成只記錄)"""
    _results("ngs", _show_ngs("results-ngs-all-ok"))(window)
    window.setGeometry(20, 20, 1040, 660)  # 先放到最終位置, 點擊座標才準
    window.activateWindow()
    settle(400)
    # 視窗啟用時 Qt 會把焦點給第一個可 Tab 的元件; 先清掉, 才看得出「點一下」有沒有留下焦點框
    focused = QApplication.focusWidget()
    if focused is not None:
        focused.clearFocus()
    button = _ngs(window).results.open_folder_button
    # 開檔換成只記錄 (不真的開資料夾), 用來確認這一下真的點到按鈕
    opened: list[Path] = []
    with mock.patch.object(results_view, "open_path", opened.append):
        QTest.mouseClick(button, Qt.MouseButton.LeftButton)  # 與真的點擊相同的路徑 (含給焦點的判斷)
    print(
        f"clicked-button: open_path called {len(opened)} time(s), focus on button: {button.hasFocus()}"
    )


# 狀態名稱 → 畫面狀態 (新增狀態時在這裡加一列)
STATES: dict[str, State] = {
    "default": State(),
    "banners": State(apply=_banners),
    "log-open": State(apply=_log_open),
    "ref-stale": State(prepare=_ref_stale),
    "ref-missing": State(prepare=_ref_missing),
    "ngs-empty": State(apply=_ngs_empty),
    "ngs-partial": State(apply=_ngs_partial),
    "ngs-ready": State(apply=_ngs_ready),
    "ngs-pairing-error": State(apply=_ngs_pairing),
    "ngs-preflight-error": State(apply=_ngs_preflight),
    "ngs-running": State(apply=_ngs_running),
    "ngs-cancelling": State(apply=_ngs_cancelling),
    "ngs-cancelled": State(apply=_ngs_cancelled),
    "sanger-empty": State(apply=_sanger_empty),
    "sanger-ready": State(apply=_sanger_ready),
    "sanger-preflight-error": State(apply=_sanger_preflight),
    "sanger-running": State(apply=_sanger_running),
    "sanger-cancelled": State(apply=_sanger_cancelled),
    "results-ngs-all-ok": State(apply=_results("ngs", _show_ngs("results-ngs-all-ok"))),
    "results-ngs-partial": State(apply=_results("ngs", _show_ngs("results-ngs-partial"))),
    "results-ngs-no-counts": State(apply=_results("ngs", _show_ngs("results-ngs-no-counts"))),
    "results-ngs-all-failed": State(apply=_results("ngs", _show_ngs("results-ngs-all-failed"))),
    "results-sanger-partial": State(
        apply=_results("sanger", _show_sanger("results-sanger-partial"))
    ),
    "results-sanger-all-matched": State(
        apply=_results("sanger", _show_sanger("results-sanger-all-matched"))
    ),
    "results-error": State(apply=_results("ngs", lambda page: page.results.show_error(LONG_ERROR))),
    "guide": State(grab=_guide),
    "changelog": State(grab=_changelog),
    "tab-focus": State(apply=_tab_focus),
    "clicked-button": State(apply=_clicked_button),
    "settings": State(apply=_ngs_empty, grab=_settings_dialog),
    "settings-error": State(apply=_ngs_empty, grab=_settings_error_dialog),
}


def parse_size(text: str) -> tuple[int, int]:
    width, _, height = text.lower().partition("x")
    return int(width), int(height)


def open_state(name: str) -> tuple[MainWindow, QWidget]:
    """建立主視窗並擺到指定狀態; 回傳 (主視窗, 要截圖或稽核的元件)

    呼叫前要先建好 QApplication、套用主題、設定語言並把 ui_state.STATE_FILE 指到暫存檔。
    對照表的資料來源會換成假資料 (換掉 main_window 模組內的名稱, 呼叫端不需還原)。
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
    window.show()
    target: QWidget = window
    if state.apply:
        state.apply(window)
    if state.grab:
        target = state.grab(window)
    return window, target


def settle(milliseconds: int = SETTLE_MS) -> None:
    """處理事件一小段時間, 讓排版與動畫穩定"""
    deadline = datetime.now() + timedelta(milliseconds=milliseconds)
    while datetime.now() < deadline:
        QCoreApplication.processEvents()


def main() -> int:
    parser = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawTextHelpFormatter
    )
    parser.add_argument("--lang", choices=("zh", "en"), default="zh")
    parser.add_argument("--mode", choices=("ngs", "sanger"), default="ngs")
    parser.add_argument("--size", default="1040x660", help="window size, e.g. 1040x660")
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
    ui_state.save_mode(args.mode)

    app = QApplication(sys.argv[:1])
    app.setWindowIcon(QIcon(str(get_window_icon_path())))
    apply_theme(app)
    width, height = parse_size(args.size)
    window, target_widget = open_state(args.state)
    window.setGeometry(20, 20, width, height)
    settle()
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    target = out / f"{args.state}_{args.mode}_{args.lang}_{width}x{height}.png"
    if not target_widget.grab().save(str(target)):
        print(f"cannot save {target}", file=sys.stderr)
        return 1
    print(target)
    return 0


if __name__ == "__main__":
    sys.exit(main())
