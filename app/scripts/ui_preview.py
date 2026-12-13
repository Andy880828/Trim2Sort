"""開發用截圖工具: 建立主視窗、切到指定狀態, 存成 PNG (不開始任何分析)

Developer tool: build the main window in a given state and save a screenshot.

用法: uv run python scripts/ui_preview.py --lang en --size 900x540 --state banners --out shots
--help 會列出全部狀態。狀態寫在 STATES 對照表, 新增畫面狀態時加一列即可。
介面紀錄 (ui_state) 指到暫存檔, 不會動到 logs/ui_state.json。
分析頁的狀態用暫存資料夾裡的假檔案與直接設定頁面元件來擺 (不呼叫 prepare_*_run、不開始分析、不預讀資料庫);
結果分頁的狀態直接把假的報告交給頁面 (deliver_report), 和真的分析結束走同一條路。

tests/test_i18n.py 的英文模式稽核也用 STATES 逐一擺出畫面 (open_state), 所以這裡的狀態就是稽核的範圍。
"""

import argparse
from collections.abc import Callable
from dataclasses import dataclass
from datetime import datetime, timedelta, tzinfo
import json
import logging
import os
from pathlib import Path
import sys
import tempfile
from typing import cast
from unittest import mock

# Windows 的 offscreen 平台沒有系統字型 (字會變成方框), 所以預設用真實視窗平台 (截圖時會短暫出現視窗)
if "--offscreen" in sys.argv:
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from PySide6.QtCore import QCoreApplication, QPoint
from PySide6.QtGui import QColor, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import QApplication, QScrollArea, QWidget

from src import primers
from src.blastdb import (
    BuildResult,
    BuildRun,
    BuildSummary,
    DatabaseJobError,
    DatabasePreflightError,
    FieldProblem,
    MergeResult,
    MergeRun,
    MergeSummary,
    SourceInfo,
    TableEntry,
)
from src.ngs import REPORT_HTML, AnalysisReport, SampleOutcome, SampleStatus, SpeciesShare
from src.primers import PrimerSet
from src.run_config import RecordedSample, RunSettings, write_run_file
from src.sanger import SangerReport
from src.ui import analysis, fish_lines, main_window, ngs_page, sanger_page, tokens
from src.ui.analysis import AnalysisPage, BarMode, _RunInfo
from src.ui.database_page import (
    BUILD_STEP_STARTS,
    MERGE_STEP_STARTS,
    DatabasePage,
    step_for_fraction,
)
from src.ui.doc_viewer import DocViewer
from src.ui.fish_lines import Say
from src.ui.main_window import MainWindow, StartupInfo
from src.ui.ngs_page import NgsPage
from src.ui.page_base import TAB_RESULTS
from src.ui.sanger_page import SangerPage
from src.ui.settings_dialog import SettingsDialog
from src.ui.theme import apply_theme
from src.ui.widgets import HelpButton
from src.utils import ui_state
from src.utils.background import PreflightError
from src.utils.i18n import set_language, tr
from src.utils.path_utils import get_window_icon_path
from src.utils.tools import AppVersion, ToolStatus

PREVIEW_TOOLS = ("cutadapt", "vsearch", "blastn")
PREVIEW_TOOL_DIR = Path(r"D:\Trim2Sort\app\dependencies\bin")  # 設定對話框顯示的工具位置 (示意)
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
    """預覽用的假資料: 對照表路徑與產生日期, 暫存資料夾 (假的資料庫、樣本與輸出)"""

    ref_path: str
    generated_at: datetime | None
    root: Path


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


def _page(window: MainWindow) -> AnalysisPage:
    page = window.page
    assert isinstance(page, AnalysisPage)
    return page


# --- 假資料: 測站代碼當樣本名, 資料夾放在暫存資料夾; 畫面上的路徑另外換成像真的 ---

STATIONS = (
    "SXT-3aL-1", "SXT-3aL-2", "SXT-3aU-1", "SXT-3aU-2", "SXT-3bL-1",
    "SXT-3bU-1", "ZB-3aU-1", "ZB-3aU-2", "ZB-3aL-1", "ZB-3bU-1",
)  # fmt: skip
LONG_SUFFIX = "_BXA66618-1231_L1"  # 定序批號加 lane
# 畫面上顯示的路徑 (實際欄位指向暫存資料夾, 顯示時才換掉; 換掉後不再驗證)
SHOWN_PATHS = {
    "database": r"D:\eDNA_Data\db\12S",
    "samples": r"D:\eDNA_Data\run_1203",
    "outputs": r"D:\eDNA_Data\out_1203",
}
SANGER_SHOWN_PATHS = {
    "database": SHOWN_PATHS["database"],  # 與 NGS 共用同一個 BLAST 資料庫資料夾
    "samples": r"D:\Sanger\ab1_1213",
    "outputs": r"D:\Sanger\out",
}
DB_NAME = "12S_fish_v3"
# 示意資料的日期與規模: 對照表、Sanger 準備／執行／結果都用同一組, 連著看才對得上
PREVIEW_REF_NAME = "ref_20261213.xlsx"
PREVIEW_REF_DATE = datetime(2026, 12, 13, 9, 0)
SANGER_SAMPLES = tuple(
    f"{station}_{strand}"
    for station in ("SXT-3aL-1", "SXT-3aL-2", "SXT-3aU-1", "ZB-3aU-1", "ZB-3aU-2", "ZB-3aL-1")
    for strand in ("F", "R")
)  # 正反向各一個 ab1; 結果頁沒有結果的樣本從這裡挑
SANGER_COUNT = len(SANGER_SAMPLES)
SANGER_REPORT_NAME = "12.13_N=12"  # 月.日_N=樣本數 (與 sanger.py 的結果檔命名同格式)


def _make_database(root: Path) -> Path:
    """假的 BLAST 資料庫資料夾 (3 個選項, 含 taxdb); NGS 與 Sanger 共用"""
    database = root / "db" / "12S"
    database.mkdir(parents=True, exist_ok=True)
    for name in (DB_NAME, "12S_teleo_v2"):
        (database / f"{name}.nin").write_bytes(b"")
        (database / f"{name}.ndb").write_bytes(b"")
    (database / f"{DB_NAME}.nal").write_text(f"TITLE x\nDBLIST {DB_NAME}\n", encoding="utf-8")
    for name in ("taxdb.btd", "taxdb.bti"):
        (database / name).write_bytes(b"")
    return database


def _make_ngs_folders(root: Path, suffix: str = "", broken: bool = False) -> dict[str, str]:
    """假的 NGS 資料夾: 資料庫 (3 個選項)、10 個配對樣本、已有上次結果的輸出"""
    database = _make_database(root)
    samples = root / "run_1203"
    samples.mkdir(parents=True, exist_ok=True)
    for station in STATIONS:
        for mate in ("R1", "R2"):
            (samples / f"{station}{suffix}_{mate}.fastq").write_bytes(b"")
    if broken:
        (samples / f"ZB-3aU-2{suffix}_R2.fastq").unlink()
    outputs = root / "out_1203"
    (outputs / "C_quality").mkdir(parents=True, exist_ok=True)
    return {
        "database_dir": str(database),
        "database": f"(Combined) {DB_NAME}",
        "samples": str(samples),
        "outputs": str(outputs),
    }


def _make_sanger_folders(root: Path) -> dict[str, str]:
    """假的 Sanger 資料夾: 與 NGS 同一種 BLAST 資料庫、12 個 ab1、輸出"""
    database = _make_database(root)
    samples = root / "ab1_1213"
    samples.mkdir(parents=True, exist_ok=True)
    for name in SANGER_SAMPLES:
        (samples / f"{name}.ab1").write_bytes(b"")
    outputs = root / "out"
    outputs.mkdir(parents=True, exist_ok=True)
    return {
        "database_dir": str(database),
        "database": f"(Combined) {DB_NAME}",
        "samples": str(samples),
        "outputs": str(outputs),
    }


def _show_paths(page: AnalysisPage, shown: dict[str, str]) -> None:
    """把路徑欄的顯示換成像真的路徑 (只改畫面文字, 不重新驗證)"""
    for key, text in shown.items():
        field = page.rows()[key].path_field
        if field is not None and field.text():  # 沒填的欄位維持空白 (不假裝有路徑)
            field.setText(text)
    page.params_row.update()
    page.update()


def _ngs(window: MainWindow) -> NgsPage:
    page = window.pages["ngs"]
    assert isinstance(page, NgsPage)
    return page


def _fill_ngs(
    window: MainWindow, *, samples: bool = True, outputs: bool = True, **kinds: object
) -> NgsPage:
    page = _ngs(window)
    root = Path(tempfile.mkdtemp(prefix="trim2sort_preview_data_"))
    folders = _make_ngs_folders(
        root, suffix=str(kinds.get("suffix", "")), broken=bool(kinds.get("broken", False))
    )
    page.fill(
        samples=folders["samples"] if samples else None,
        outputs=folders["outputs"] if outputs else None,
        database_dir=folders["database_dir"],
        database=folders["database"],
    )
    _show_paths(page, SHOWN_PATHS)
    return page


def _ngs_empty(window: MainWindow) -> None:
    page = _ngs(window)
    page.fill()


def _ngs_partial(window: MainWindow) -> None:
    _fill_ngs(window, outputs=False, broken=True)


def _ngs_ready(window: MainWindow) -> None:
    _fill_ngs(window)


def _ngs_run_json(window: MainWindow, *, load: bool = False, expand: bool = False) -> None:
    """輸出資料夾裡有 run.json: 只顯示連結; load 時按下連結 (資料庫、Primer、樣本都對不上); expand 是剛載入 (清單自動展開)"""
    page = _ngs(window)
    root = Path(tempfile.mkdtemp(prefix="trim2sort_preview_data_"))
    folders = _make_ngs_folders(root)
    recorded = [RecordedSample(n, f"{n}_R1.fastq", f"{n}_R2.fastq") for n in STATIONS]
    settings = RunSettings(
        database_dir=folders["database_dir"],
        database_selector="(Combined) 12S_old_v1" if load else folders["database"],
        samples_dir=folders["samples"],
        outputs_dir=folders["outputs"],
        primer_set=PrimerSet("MiFish-U", "ACGTACGTAC", "TTGGCCAATT") if load else primers.MIFISH_U,
        quality_threshold=25,
        length_threshold=120,
        ref_path=window.current_ref_path() or None,
        samples=(*recorded[:-1], RecordedSample("ZB-9", "ZB-9_R1.fastq", "ZB-9_R2.fastq"))
        if load
        else tuple(recorded),
    )
    write_run_file(settings)
    page.fill(outputs=folders["outputs"])
    if load:
        page.outputs_row.action_button.click()
        # 載入會記住欄位 (和使用者改欄位一樣); 預覽不可把它留給之後的狀態
        ui_state.STATE_FILE.unlink(missing_ok=True)
    if load and not expand:
        page.outputs_row.toggle_list()  # 有項目對不上時載入後自動展開; 這個狀態是使用者收合之後
    _show_paths(page, SHOWN_PATHS)


def _ngs_info(window: MainWindow, kind: str) -> None:
    """樣本資訊表: ok 全部對上、warning 有兩種對不上的樣本、error 有格式錯誤 (清單自動展開)"""
    from openpyxl import Workbook

    page = _fill_ngs(window)
    names = list(page._sample_names)
    rows: list[list[object]] = [["sample", "station", "date", "latitude", "depth_m"]]
    rows += [[n, f"st{i}", "2024-05-03", 25.0478 + i, 3.5] for i, n in enumerate(names)]
    if kind == "warning":
        rows = [rows[0], *rows[1:-1], ["ZB-9", "st9", "2024-05-03", 24.0, 2]]
    if kind == "error":
        rows[1][3] = 95
        rows[2][2] = "2024/5/3"
        rows[3][4] = None
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    for row in rows:
        sheet.append(row)
    path = Path(tempfile.mkdtemp(prefix="trim2sort_preview_info_")) / "sample_info.xlsx"
    workbook.save(path)
    page._use_sample_info(str(path))
    _show_paths(page, SHOWN_PATHS)


def _ngs_pairing_error(window: MainWindow) -> None:
    page = _fill_ngs(window, outputs=False, broken=True)
    page.samples_row.toggle_list()


def _ngs_preflight_error(window: MainWindow) -> None:
    page = _fill_ngs(window)
    page._show_preflight(
        PreflightError(
            "outputs",
            tr("輸出資料夾不可用"),
            tr(
                "輸出資料夾不可用，請改選其他資料夾\n"
                "輸出資料夾與樣本資料夾相同，或樣本位於會被清除的子資料夾內。"
                "分析開始時會清除輸出資料夾內的步驟資料夾（A 到 I）：{path}",
                path=SHOWN_PATHS["outputs"],
            ),
        )
    )


def _ngs_long_names(window: MainWindow) -> None:
    page = _fill_ngs(window, suffix=LONG_SUFFIX)
    page.samples_row.toggle_list()


class _FakeRun:
    """畫面用的假分析 (只有樣本數, 不會執行任何東西)"""

    def __init__(self, count: int) -> None:
        self.samples = list(range(count))
        self.sample_count = count


def _enter_running(
    window: MainWindow,
    step: int = 7,
    sample: tuple[int, int] | None = (7, 10),
    elapsed: float = 768.0,
    cancelling: bool = False,
    warming: bool = False,
) -> AnalysisPage:
    """直接把頁面擺成分析中 (不開始分析): 設定進行狀況後走和真的分析一樣的畫面更新"""
    page = window.page
    assert isinstance(page, AnalysisPage)
    base = 1000.0
    now = base + elapsed
    page._now = lambda: now
    count = SANGER_COUNT if isinstance(page, SangerPage) else len(STATIONS)
    page._run = _FakeRun(count)
    page._info = _RunInfo(
        count=count,
        steps_total=len(page._steps),
        started=base,
        step=step,
        step_started=now - 10,
        last_progress=now,
        sample=sample,
        cancel_requested_at=now - 5 if cancelling else None,
    )
    page._running = True
    if warming and isinstance(page, NgsPage):
        page._warm_state = ngs_page.WarmState.WARMING
        page._warm_key = None  # 填欄位時啟動的假預讀執行緒回報完成時不要把狀態改回 DONE
    items, short = page.run_summary_items()
    page.run_summary.set_items(items, short)
    page.on_running_ui(True)
    page._update_running()
    page._sync_views()
    page.running_changed.emit(True)
    fraction = (step + ((sample[0] - 1) / sample[1] if sample else 0.5)) / len(page._steps)
    page.progress_changed.emit(fraction)
    page.tabs_changed.emit()
    page._publish()
    window.bottom.set_progress(fraction, animate=False)
    return page


def _ngs_running(window: MainWindow) -> None:
    _fill_ngs(window)
    _enter_running(window)


def _ngs_warming(window: MainWindow) -> None:
    _fill_ngs(window)
    _enter_running(window, sample=(1, 10), elapsed=95.0, warming=True)


def _ngs_cancelling(window: MainWindow) -> None:
    _fill_ngs(window)
    _enter_running(window, cancelling=True)


def _ngs_cancelled(window: MainWindow) -> None:
    page = _fill_ngs(window)
    _enter_running(window)
    page._on_cancelled()


def _sanger_page(window: MainWindow) -> SangerPage:
    window.select_mode("sanger")
    page = window.pages["sanger"]
    assert isinstance(page, SangerPage)
    return page


def _sanger_ready(window: MainWindow) -> None:
    page = _sanger_page(window)
    root = Path(tempfile.mkdtemp(prefix="trim2sort_preview_data_"))
    page.fill(**_make_sanger_folders(root))
    _show_paths(page, SANGER_SHOWN_PATHS)


def _sanger_running(window: MainWindow) -> None:
    _sanger_ready(window)
    _enter_running(window, step=2, sample=None, elapsed=95.0)


def _dialog_pixmap(
    window: MainWindow,
    errors: bool,
    setup: Callable[[SettingsDialog], None] | None = None,
    mode: str = "ngs",
) -> QPixmap:
    """設定對話框 (含遮罩; mode 是 ngs 或 sanger): 主視窗截圖 (遮罩是它的子元件) 加上對話框截圖,
    不從螢幕擷取 (不受其他視窗遮住影響)"""
    page = window.pages[mode]
    assert isinstance(page, AnalysisPage)
    dialog = page.make_settings_dialog()
    dialog.show()
    if errors:
        # 打錯一個字: NGS 示範長度門檻, Sanger 沒有長度門檻, 示範品質修剪門檻
        edit = dialog.length_edit if dialog.length_edit is not None else dialog.quality_edit
        edit.setText("15o")
    if setup is not None:
        setup(dialog)
    settle(300)
    shot = window.grab()
    offset = dialog.mapToGlobal(QPoint(0, 0)) - window.mapToGlobal(QPoint(0, 0))
    painter = QPainter(shot)
    painter.drawPixmap(offset, dialog.grab())
    painter.end()
    dialog.close()
    return shot


# --- NGS 設定對話框的 Primer 組合 ---
# 示意的自訂組合: MiFish-E (Miya 等 2015 的板鰓類版本) 只當使用者自己存的組合, 不是內建
PREVIEW_PRIMER = {
    "name": "MiFish-E",
    "forward": "GTTGGTAAATCTCGTGCCAGC",
    "reverse": "CATAGTGGGGTATCTAATCCTAGTTTG",
}


def _write_custom_primers(entries: list[object]) -> None:
    """寫一份示意的 ref/custom_primers.json (open_state 已把 primers.CUSTOM_FILE 指到暫存資料夾)"""
    primers.CUSTOM_FILE.parent.mkdir(parents=True, exist_ok=True)
    primers.CUSTOM_FILE.write_text(
        json.dumps({"version": 1, "primer_sets": entries}, ensure_ascii=False), encoding="utf-8"
    )


def _primers_saved(_env: "PreviewEnv") -> None:
    _write_custom_primers([PREVIEW_PRIMER])


def _primers_broken(_env: "PreviewEnv") -> None:
    """檔案有問題: 一筆序列含非 IUPAC 字元、一筆與內建同名, 能用的那筆照常載入"""
    _write_custom_primers(
        [
            PREVIEW_PRIMER,
            {
                "name": "Typo",
                "forward": "GTCGGTAAAACTCGTGCCAGC",
                "reverse": "CATAGTGGGGTATCTAAT-CCCAG",
            },
            {"name": "MiFish-U", "forward": "GTCGGTAAAACTCGTGCCAGC", "reverse": "CATAG"},
        ]
    )


def _select_custom(dialog: SettingsDialog) -> None:
    dialog.mode_combo.setCurrentIndex(dialog.mode_combo.findText(PREVIEW_PRIMER["name"]))


def _mark_delete(dialog: SettingsDialog) -> None:
    """已儲存的組合按了「刪除」: 清單裡不見, 訊息旁有「復原」, 按「確定」才真的刪"""
    _select_custom(dialog)
    dialog.delete_button.click()


def _new_custom(dialog: SettingsDialog) -> None:
    """新增自訂: 名稱與既有的相同 (會先提醒取代), 序列照訂購方向填"""
    dialog.mode_combo.setCurrentIndex(dialog.mode_combo.count() - 1)
    dialog.name_edit.setText("mifish-e")
    dialog.forward_edit.setText(PREVIEW_PRIMER["forward"])
    dialog.reverse_edit.setText(PREVIEW_PRIMER["reverse"])


def _missing_primer(window: MainWindow) -> None:
    """上次記住的組合已不在檔案裡: 改用預設並在參數列明講"""
    _ngs(window)._restore_primer("MiFish-X")


# --- 結果分頁: 假的報告 (樣本名與物種是示意用, 物種用學名對應中文名) ---

SCI = {
    "長鰭鰤": "Seriola rivoliana", "大鱗鮻": "Planiliza macrolepis", "眼眶魚": "Mene maculata",
    "褐臭肚魚": "Siganus fuscescens", "渡瀨眶燈魚": "Diaphus watasei", "杜氏鰤": "Seriola dumerili",
    "壯體美銀漢魚": "Atherinomorus pinguis", "大斑裸胸鯙": "Gymnothorax favagineus",
    "厚唇光唇魚": "Acrossocheilus wuyiensis", "何氏棘䰾": "Spinibarbus hollandi",
    "高身白甲魚": "Onychostoma alticorpus",
}  # fmt: skip
# (樣本, 讀數, OTU 數, 物種數, [(中文名, 佔讀數 %)], NO HIT %)
RESULT_ROWS = [
    ("SXT-3aL-1", 48210, 69, 39, [("大鱗鮻", 41), ("褐臭肚魚", 18), ("壯體美銀漢魚", 9)], 6),
    ("SXT-3aL-2", 39876, 58, 33, [("大鱗鮻", 36), ("眼眶魚", 14), ("褐臭肚魚", 11)], 7),
    ("SXT-3aU-1", 31220, 40, 26, [("長鰭鰤", 27), ("杜氏鰤", 19), ("大鱗鮻", 12)], 9),
    ("SXT-3aU-2", 22001, 47, 30, [("褐臭肚魚", 33), ("大斑裸胸鯙", 15), ("壯體美銀漢魚", 10)], 5),
    ("SXT-3bL-1", 18604, 33, 21, [("渡瀨眶燈魚", 22), ("眼眶魚", 17), ("長鰭鰤", 8)], 31),
    ("SXT-3bU-1", 51340, 72, 41, [("杜氏鰤", 30), ("長鰭鰤", 21), ("褐臭肚魚", 9)], 4),
    ("ZB-3aU-1", 120345, 64, 18, [("厚唇光唇魚", 46), ("高身白甲魚", 22), ("何氏棘䰾", 13)], 3),
    ("ZB-3aU-2", 98760, 51, 15, [("厚唇光唇魚", 39), ("何氏棘䰾", 25), ("高身白甲魚", 11)], 4),
    ("ZB-3aL-1", 10442, 22, 9, [("高身白甲魚", 34), ("厚唇光唇魚", 28), ("大鱗鮻", 6)], 8),
    ("ZB-3bU-1", 4410, 9, 4, [("何氏棘䰾", 41), ("厚唇光唇魚", 30)], 2),
]  # fmt: skip
OTHER_BATCH = "_BXB77001-0108_L2"
RESULT_OUT = Path(SHOWN_PATHS["outputs"]) / "I_sorted_blasts"
RESULT_ERROR = (
    "BLAST Database error: No alias or index file found for nucleotide database\n"
    "[12S_fish_v3] in search path [D:\\eDNA_Data\\db\\12S::]\n"
    "Command: blastn -query SXT-3aL-1_ZOTU.fasta -db 12S_fish_v3 -outfmt 6 -max_target_seqs 3\n"
    "Exit code: 2"
)


def _ok(row: tuple, suffix: str = "", summary: bool = True, zh_names: bool = True) -> SampleOutcome:
    name, reads, otus, species, top, nohit = row
    shares = tuple(
        SpeciesShare(SCI[n], n if zh_names else None, round(reads * pct / 100)) for n, pct in top
    )
    return SampleOutcome(
        name + suffix, SampleStatus.OK, "", otus, species, reads,
        RESULT_OUT / f"{name}{suffix}.xlsx",
        round(reads * nohit / 100) if summary else None, shares if summary else None,
    )  # fmt: skip


def _failed(name: str, suffix: str = LONG_SUFFIX) -> SampleOutcome:
    reason = tr("步驟「{label}」：{error}", label="H · BLAST", error="blastn exit code 2")
    return SampleOutcome(name + suffix, SampleStatus.FAILED, reason)


def _ngs_report(
    outcomes: list[SampleOutcome], warnings: tuple[str, ...] = (), notes: tuple[str, ...] = ()
) -> AnalysisReport:
    # 示意的報告路徑 (底部列的「報告」入口要看得到; 不會真的開啟)
    report_html = Path(SHOWN_PATHS["outputs"]) / REPORT_HTML
    return AnalysisReport(tuple(outcomes), warnings, RESULT_OUT, notes, report_html=report_html)


def _ngs_report_of(kind: str) -> AnalysisReport:
    rows = RESULT_ROWS
    if kind == "all-ok":
        return _ngs_report([_ok(r) for r in rows])
    if kind == "long":
        return _ngs_report([_ok(r, LONG_SUFFIX) for r in rows])
    if kind == "partial":
        kept = [r for r in rows if r[0] not in ("ZB-3bU-1", "SXT-3bL-1")]
        bad = [
            _failed("ZB-3bU-1"),
            SampleOutcome(
                "SXT-3bL-1" + LONG_SUFFIX,
                SampleStatus.EMPTY,
                tr("修剪後沒有 read：找不到 Primer"),
            ),
        ]
        return _ngs_report(
            bad + [_ok(r, LONG_SUFFIX) for r in kept], notes=(tr("補充表套用 {count} 筆", count=3),)
        )
    if kind == "no-summary":
        return _ngs_report([_ok(r, LONG_SUFFIX, summary=False) for r in rows[:6]])
    if kind == "mixed-batches":
        mixed = [_ok(r, LONG_SUFFIX, zh_names=False) for r in rows[:5]]
        mixed += [_ok(r, OTHER_BATCH, zh_names=False) for r in rows[5:]]  # 沒有對照表: 只有學名
        return _ngs_report(
            mixed, warnings=(tr("沒有設定中文名對照表（ref），這次不會產生含中文名的版本"),)
        )
    assert kind == "all-failed", kind
    return _ngs_report([_failed(r[0]) for r in rows[:4]])


def _sanger_report_of(kind: str) -> SangerReport:
    unmatched = ("SXT-3aL-1_F", "SXT-3aL-1_R", "ZB-3aU-2_F") if kind == "partial" else ()
    assert set(unmatched) <= set(SANGER_SAMPLES)
    total = SANGER_COUNT
    outputs = Path(SANGER_SHOWN_PATHS["outputs"])
    # 結果的提醒: 幾條序列找到 Primer (sanger.primer_found_note 的格式); 沒有結果的樣本中一條沒找到
    found = total - 1 if kind == "partial" else total
    note = tr(
        "{total} 條序列中 {found} 條找到 Primer（{name}）",
        total=total,
        found=found,
        name="MiFish-U",
    )
    return SangerReport(
        total, total - len(unmatched), unmatched, outputs / f"{SANGER_REPORT_NAME}.xlsx",
        outputs / f"{SANGER_REPORT_NAME}_zh.xlsx", (), (note,),
    )  # fmt: skip


def _show_results(window: MainWindow, page: AnalysisPage) -> None:
    """切到結果分頁 (和真的分析結束一樣: 分頁換成結果、側邊欄項目啟用並顯示樣本數)"""
    page._tab = TAB_RESULTS
    page._finish(False)
    window._relayout_chrome()


def _results_ngs(kind: str) -> Callable[[MainWindow], None]:
    def apply(window: MainWindow) -> None:
        page = _fill_ngs(window)
        page.deliver_report(_ngs_report_of(kind), 1112.0)
        _show_results(window, page)

    return apply


def _results_sanger(kind: str) -> Callable[[MainWindow], None]:
    def apply(window: MainWindow) -> None:
        _sanger_ready(window)
        page = _page(window)
        page.deliver_report(_sanger_report_of(kind), 61.0)
        _show_results(window, page)

    return apply


def _results_error(window: MainWindow) -> None:
    page = _fill_ngs(window)
    page._flow_failed = True
    page.results.show_error(RESULT_ERROR, page._step_title(7))  # 第 8 步 H: BLAST 比對
    _show_results(window, page)


def _doc_pixmap(
    window: MainWindow, name: str, setup: Callable[[DocViewer], None] | None = None
) -> QPixmap:
    """說明視窗 (使用說明或更新日誌, 獨立視窗); setup 在開啟後調整視窗 (搜尋、縮窄、捲動)"""
    getattr(window, f"open_{name}")()
    viewer = next(iter(window._viewers.values()))
    settle(300)
    if setup is not None:
        setup(viewer)
        settle(300)
    return viewer.grab()


def _doc_search(viewer: DocViewer) -> None:
    """搜尋列開著並標示「OTU」的所有出現處"""
    viewer.open_search()
    viewer.search_edit.setText("OTU")


def _doc_narrow(viewer: DocViewer) -> None:
    """窄視窗: 目錄收起, 只剩上方的「目錄」按鈕"""
    viewer.resize(tokens.SIZE["viewer_min_w"] + 40, tokens.SIZE["viewer_h"] - 80)


def _doc_cite(viewer: DocViewer) -> None:
    """捲到最後一個二級標題 (「引用」一節, 文獻清單很長的那段)"""
    viewer.goto_heading(max(i for i, h in enumerate(viewer.headings()) if h.level == 2))


def _results_tab(window: MainWindow) -> None:
    """結果分頁 (沒有內容時分頁停用, 這個狀態只是確認停用的樣子)"""
    window.page.set_current_tab("results")


def _sanger(window: MainWindow) -> None:
    window.select_mode("sanger")


def _banners(window: MainWindow) -> None:
    """橫幅 (不是最新、工具失敗) 由啟動檢查的結果產生, 頁尾的狀態點與它出自同一份資料"""
    window.banners[0].toggle_detail()


def _fish_clicked(window: MainWindow) -> None:
    """蝦虎被點的那一刻: 張嘴回望的神情, 整隻往上彈到最高 (固定在最高點, 方便審查)"""
    zone = window.rail.companion
    zone.react()
    zone._react_hold.stop()
    zone._bounce_anim.stop()
    zone._bounce = 1.0
    settle(300)  # 神情淡入結束


def _log_open(window: MainWindow) -> None:
    """Log 面板展開: 換成固定的示意紀錄 (不帶出本機路徑與真實 log), 內容與預設畫面一致"""
    panel = window.log_panel
    version = fake_startup().app_version
    lines = [
        ("src.ui.main_window", tr(
            "Trim2Sort 版本：{label} branch={branch} behind={behind} 本機修改={modified}",
            label=version.label, branch=version.branch, behind=version.behind, modified=[],
        )),
        ("src.utils.tools", tr("工具全部就緒（{count} 個）", count=len(PREVIEW_TOOLS))),
        ("src.utils.path_utils", tr(
            "找到最新的 ref 檔案：{path}", path=rf"D:\Trim2Sort\ref\{PREVIEW_REF_NAME}"
        )),
    ]  # fmt: skip
    panel.edit.clear()
    panel._lines = 0
    for second, (name, message) in enumerate(lines):
        record = logging.makeLogRecord(
            {"name": name, "levelno": logging.INFO, "levelname": "INFO", "msg": message}
        )
        record.created = (PREVIEW_REF_DATE + timedelta(minutes=41, seconds=2 + second)).timestamp()
        panel._append(logging.INFO, panel._handler.format(record))
    panel.set_open(True, animate=False)


def _menu_pixmap(window: MainWindow, open_menu: Callable[[], None]) -> QPixmap:
    """打開選單後合成: 主視窗截圖加上選單截圖 (選單是獨立的彈出視窗)

    不從螢幕擷取: 螢幕上被其他視窗蓋住或視窗不在前景時, 擷取到的是別人的畫面。
    """
    open_menu()
    settle(300)
    menu = window._menus[-1]
    shot = window.grab()
    offset = menu.mapToGlobal(QPoint(0, 0)) - window.mapToGlobal(QPoint(0, 0))
    painter = QPainter(shot)
    painter.drawPixmap(offset, menu.grab())
    painter.end()
    menu.close()
    return shot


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


# --- 資料庫頁: 假資料 (路徑與數字是示意; 不呼叫後端) ---

DB_SHOWN = {
    "fasta": r"D:\eDNA_Data\add_on_species_1127.fasta",
    "accession2taxid": r"D:\eDNA_Data\nucl_gb.accession2taxid.gz",
    "seq_table": r"D:\eDNA_Data\liaolab_table.tsv",
    "taxdb": r"D:\eDNA_Data\taxdb.tar.gz",
    "title": "12S_fish_v4",
    "output": r"D:\eDNA_Data\db\12S_fish_v4",
}
DB_MERGE_SHOWN = {
    "source1": r"D:\eDNA_Data\mix\12S_Osteichthyes.nal",
    "source2": r"D:\eDNA_Data\db\12S_fish_v4\12S_fish_v4.ndb",
    "name": "Mix_12S_v2",
    "output": r"D:\eDNA_Data\db\Mix_12S_v2",
}
DB_TABLE = (
    ("LiaoLab1", "1916782", "Rhinogobius nantaiensis"),
    ("LiaoLab2", "1544531", "Rhinogobius leavelli"),
    ("LiaoLab3", "63458", "Rhinogobius maculafasciatus"),
    ("LiaoLab4", "241458", "Hemimyzon formosanus"),
    ("LiaoLab5", "414585", "Tachysurus brevianalis"),
    ("LiaoLab6", "143401", "Cobitis sinensis"),
    ("LiaoLab7", "414586", "Tachysurus adiposalis"),
)


def _db_page(window: MainWindow) -> DatabasePage:
    window.select_mode("database")
    page = window.pages["database"]
    assert isinstance(page, DatabasePage)
    return page


def _db_set(page: DatabasePage, op: str, keys: tuple[str, ...]) -> None:
    """切到操作並只填指定欄位 (顯示用的路徑; 不觸發檢查)"""
    page.set_op(op)
    shown = DB_SHOWN if op == "build" else DB_MERGE_SHOWN
    for key in keys:
        field = page._rows()[key].path_field
        assert field is not None
        field.set_path(shown[key])
    page._refresh()


def _build_summary(with_table: bool = False, **overrides: object) -> BuildSummary:
    """示意的檢查結果: 預設只用 accession2taxid (32 條都靠它); with_table 時 7 條由序列對照表指定"""
    values: dict[str, object] = {
        "fasta_sequences": 32,
        "from_table": 7 if with_table else 0,
        "from_accession": 25 if with_table else 32,
        "multi_header_sequences": 0,
        "table_entries": tuple(TableEntry(*row) for row in DB_TABLE) if with_table else (),
        "table_header": ("seq_id", "taxid") if with_table else (),
        "accession2taxid_path": Path(DB_SHOWN["accession2taxid"]),
        "accession2taxid_bytes": 2_300_000_000,
        "planned_files": (
            "12S_fish_v4.ndb", "12S_fish_v4.nhr", "12S_fish_v4.nin", "12S_fish_v4.nog",
            "12S_fish_v4.nsq", "12S_fish_v4_build_record.txt", "taxdb.btd", "taxdb.bti",
        ),
        "estimated_bytes": 640_000_000,
        "free_bytes": 180_000_000_000,
        "will_overwrite": (),
    }  # fmt: skip
    values.update(overrides)
    return BuildSummary(**values)  # type: ignore[arg-type]


def _merge_summary(**overrides: object) -> MergeSummary:
    # 兩個來源的檔案數與大小加總 = 下方「要複製」的 14 個檔案、約 4.4 GB
    mix, v4 = Path(r"D:\eDNA_Data\mix"), Path(r"D:\eDNA_Data\db\12S_fish_v4")
    sources = (
        SourceInfo(
            "12S_Osteichthyes",
            mix,
            "database",
            tuple(mix / f"12S_Osteichthyes.{i:02d}.nsq" for i in range(9)),
            4_500_000_000,
            True,
        ),
        SourceInfo(
            "12S_fish_v4",
            v4,
            "database",
            tuple(v4 / f"12S_fish_v4.{i:02d}.nsq" for i in range(5)),
            200_000_000,
            True,
        ),
    )
    values: dict[str, object] = {
        "sources": sources,
        "copy_files": 14,
        "copy_bytes": 4_700_000_000,  # = 4_500_000_000 + 200_000_000
        "taxdb_copied_from": None,
        "free_bytes": 180_000_000_000,
        "planned_files": ("Mix_12S_v2.nal", "Mix_12S_v2_merge_record.txt"),
        "will_overwrite": (),
    }
    values.update(overrides)
    return MergeSummary(**values)  # type: ignore[arg-type]


def _db_build_ready(window: MainWindow, with_table: bool = False) -> DatabasePage:
    """建庫檢查通過的畫面; 預設不用序列對照表 (收起), with_table 時填對照表 (展開)"""
    page = _db_page(window)
    _db_set(page, "build", tuple(k for k in DB_SHOWN if with_table or k != "seq_table"))
    summary = _build_summary(with_table)
    page._prepared = cast("BuildRun", _FakeBuildRun(summary))
    page.apply_build_summary(summary)
    return page


def _db_merge_ready(window: MainWindow) -> DatabasePage:
    page = _db_page(window)
    _db_set(page, "merge", tuple(DB_MERGE_SHOWN))
    page._prepared = cast("MergeRun", _FakeBuildRun(_merge_summary()))
    page.apply_merge_summary(_merge_summary())
    return page


class _FakeBuildRun:
    """畫面用的假檢查結果 (只有摘要)"""

    def __init__(self, summary: object) -> None:
        self.summary = summary

    def discard(self) -> None:
        return None


def _db_empty(window: MainWindow) -> None:
    _db_page(window).set_op("build")


def _db_partial(window: MainWindow) -> None:
    _db_set(_db_page(window), "build", ("fasta", "taxdb"))


def _problem(
    field: str, code: str, title: str, message: str, items: tuple[str, ...] = ()
) -> FieldProblem:
    return FieldProblem(field, code, title, message, items)


def _db_errors(window: MainWindow) -> None:
    page = _db_page(window)
    _db_set(page, "build", tuple(DB_SHOWN))
    error = DatabasePreflightError(
        (
            _problem(
                "seq_table",
                "invalid",
                tr("序列對照表有問題"),
                tr("序列對照表的 taxid 在 taxdb 查不到：2 筆"),
                ("LiaoLab5 (999999999)", "LiaoLab6 (0)"),
            ),
            _problem("taxdb", "invalid", tr("taxdb 不完整"), tr("taxdb.tar.gz 裡缺少 taxdb.bti")),
        )
    )
    page._apply_problems(error)
    page._refresh()
    page._rows()["seq_table"].toggle_list()


def _db_unmapped(window: MainWindow) -> None:
    page = _db_page(window)
    _db_set(page, "build", tuple(k for k in DB_SHOWN if k != "seq_table"))
    items = tuple(f"LiaoLab{i}" for i in range(1, 8))
    error = DatabasePreflightError(
        (
            _problem(
                "fasta",
                "unmapped",
                tr("有序列對不到 taxid"),
                "\n".join(  # 與後端 (src/blastdb.py) 的訊息同一個字串與格式
                    [
                        tr(
                            "有 {count} 條序列對不到 taxid，未建庫。若是自己定序的序列，"
                            "請展開「有自己定序的序列（沒有 accession）」，在序列對照表補上這些編號；"
                            "否則請確認它們是正確的 accession：",
                            count=7,
                        ),
                        *(f"  {item}" for item in items),
                    ]
                ),
                items,
            ),
        )
    )
    page._apply_problems(error)
    page._sticky = (BarMode.BLOCKED, [("error", error.title)], False)
    page._refresh()
    page._rows()["fasta"].toggle_list()


def _db_exists(window: MainWindow) -> None:
    page = _db_page(window)
    _db_set(page, "build", tuple(k for k in DB_SHOWN if k != "seq_table"))
    error = DatabasePreflightError(
        (
            _problem(
                "output",
                "exists",
                tr("已有同名 BLAST 資料庫"),
                tr("輸出資料夾已有名為 12S_fish_v4 的 BLAST 資料庫，會被覆蓋："),
                ("12S_fish_v4.ndb", "12S_fish_v4.nin", "12S_fish_v4.nsq"),
            ),
        )
    )
    page._apply_problems(error)
    page._refresh()


def _db_checking(window: MainWindow) -> None:
    page = _db_page(window)
    _db_set(page, "build", tuple(k for k in DB_SHOWN if k != "seq_table"))
    page._preparing = True
    page._refresh()


def _db_ready(window: MainWindow) -> None:
    _db_build_ready(window)


def _db_ready_own(window: MainWindow) -> None:
    """用了序列對照表的就緒畫面, 停在「將要做什麼」(接在 db-unmapped、db-ready-table 之後的那一步)"""
    _db_build_ready(window, with_table=True)


def _db_own_open(window: MainWindow) -> None:
    """點開「有自己定序的序列」但還沒填 (展開區塊的空白樣子)"""
    page = _db_page(window)
    _db_set(page, "build", ("fasta", "accession2taxid"))
    page.set_own_sequences_open(True)


def _db_ready_table(window: MainWindow) -> None:
    page = _db_build_ready(window, with_table=True)
    row = page._rows()["seq_table"]
    row.toggle_list()
    settle(100)  # 就緒時頁面已把「將要做什麼」捲進視野; 這張要看展開的對照表, 捲回那一列
    parent = page.parentWidget()
    while parent is not None and not isinstance(parent, QScrollArea):
        parent = parent.parentWidget()
    if isinstance(parent, QScrollArea):
        parent.ensureWidgetVisible(row)
        parent.ensureWidgetVisible(page.own_header)  # 放不下時以標題為準, 說明與標題都在視野內


def _db_merge_empty(window: MainWindow) -> None:
    _db_page(window).set_op("merge")


def _db_merge_partial(window: MainWindow) -> None:
    _db_set(_db_page(window), "merge", ("source1",))


def _db_merge_ready_state(window: MainWindow) -> None:
    _db_merge_ready(window)


def _db_merge_error(window: MainWindow) -> None:
    page = _db_page(window)
    _db_set(page, "merge", tuple(DB_MERGE_SHOWN))
    error = DatabasePreflightError(
        (
            _problem(
                "sources",
                "invalid",
                tr("來源 BLAST 資料庫不可用"),
                tr("來源 12S_fish_v4 不可用：\n12S_fish_v4 缺少 .nsq 檔案，BLAST 資料庫不完整"),
            ),
            _problem(
                "name",
                "taken",
                tr("名稱已被 BLAST 資料庫使用"),
                tr(
                    "輸出資料夾已有名為 {name} 的 BLAST 資料庫檔案，不能覆蓋，請換一個名稱：",
                    name="Mix_12S_v2",
                ),
            ),
        )
    )
    page._apply_problems(error)
    page._refresh()


def _db_enter_running(
    window: MainWindow,
    op: str = "build",
    fraction: float = 0.4,
    text: str = "",
    elapsed: float = 185.0,
    cancelling: bool = False,
) -> DatabasePage:
    """直接把頁面擺成執行中 (不開始流程): 設定進行狀況後走和真的一樣的畫面更新"""
    page = _db_ready_for(window, op)
    base = 1000.0
    now = base + elapsed
    page._now = lambda: now
    starts = BUILD_STEP_STARTS if op == "build" else MERGE_STEP_STARTS
    page.set_run_steps(op)
    page._started, page._last_progress = base, now
    page._fraction, page._text = fraction, text
    page._step = step_for_fraction(fraction, starts)
    page._cancel_requested_at = now - 5 if cancelling else None
    page._prepared = None
    page._running = True
    page._view = "run"
    page.run_summary.set_items(*page._run_summary_items())
    page._update_running()
    page._sync_views()
    page.running_changed.emit(True)
    page.progress_changed.emit(fraction)
    page.tabs_changed.emit()
    page._publish()
    window.bottom.set_progress(fraction, animate=False)
    return page


def _db_ready_for(window: MainWindow, op: str) -> DatabasePage:
    return _db_build_ready(window) if op == "build" else _db_merge_ready(window)


def _db_running(window: MainWindow) -> None:
    _db_enter_running(window, text=tr("已讀取 {size}", size="1.1 GB"))


def _db_cancelling(window: MainWindow) -> None:
    _db_enter_running(window, cancelling=True)


def _db_cancelled(window: MainWindow) -> None:
    page = _db_enter_running(window)
    page._on_cancelled()
    # 取消後頁面會重新檢查; 這裡直接給「檢查完成」的結果 (不呼叫後端), 呈現的是重新檢查結束後的畫面
    page._cancel_prepare()
    page._prepared = cast("BuildRun", _FakeBuildRun(_build_summary()))
    page.apply_build_summary(_build_summary())


def _db_merge_running(window: MainWindow) -> None:
    _db_enter_running(
        window, op="merge", fraction=0.45, text=tr("複製 {name}", name="12S_Osteichthyes.nsq")
    )


def _db_done(window: MainWindow) -> None:
    page = _db_build_ready(window)
    out = Path(DB_SHOWN["output"])
    result = BuildResult(
        database_name="12S_fish_v4", output_dir=out, sequences=32, from_table=0, from_accession=32,
        unmapped=0, taxid_count=29, taxid_without_name=0, multi_taxid_count=2,
        multi_taxid_report=out / "12S_fish_v4_multi_taxid.tsv",
        no_taxid_report=None, record_file=out / "12S_fish_v4_build_record.txt", files=(),
    )  # fmt: skip
    page._run_op = "build"
    page._on_done(result)


def _db_merge_done(window: MainWindow) -> None:
    page = _db_merge_ready(window)
    out = Path(DB_MERGE_SHOWN["output"])
    result = MergeResult(
        name="Mix_12S_v2", selector="(Combined) Mix_12S_v2", output_dir=out,
        alias_file=out / "Mix_12S_v2.nal", members=("12S_Osteichthyes", "12S_fish_v4"),
        copied_files=tuple(out / f"f{i}" for i in range(14)), copied_bytes=4_700_000_000,
        record_file=out / "Mix_12S_v2_merge_record.txt", sequences=41234,
    )  # fmt: skip
    page._run_op = "merge"
    page._on_done(result)


def _db_failed(window: MainWindow) -> None:
    page = _db_build_ready(window)
    page._run_op = "build"
    page._step = 2  # 建庫 (makeblastdb) 那一步失敗
    cause = RuntimeError("makeblastdb: BLAST Database creation error")
    error = DatabaseJobError(
        tr(
            "建庫失敗（步驟：{step}）\n輸入：FASTA {fasta}，BLAST 資料庫名稱 {title}，輸出資料夾 {output}\n原因：{error}",
            step=tr("建立 BLAST 資料庫"),
            fasta=DB_SHOWN["fasta"],
            title="12S_fish_v4",
            output=DB_SHOWN["output"],
            error=str(cause),
        )
    )
    error.__cause__ = cause  # 與後端 raise ... from e 相同
    page._on_failed(error)


# --- 說明卡片 (區塊標題旁的「?」): 每一則一個狀態, 卡片保持開啟 (i18n 稽核要掃到卡片上的字) ---


def _help_pixmap(
    window: MainWindow, card_id: str, base: QPixmap | None = None, scope: QWidget | None = None
) -> QPixmap:
    """點開 card_id 的「?」, 回傳主視窗 (或 base) 加上卡片的合成圖; 卡片留著不關"""
    settle()  # 畫面擺好後版面還會動一下 (顯示計畫、動畫): 等穩定再點, 卡片才會放在「?」現在的位置
    root = scope or window
    buttons = [b for b in root.findChildren(HelpButton) if b.card_id == card_id and b.isVisible()]
    assert len(buttons) == 1, (
        f"{card_id}: expected exactly one visible HelpButton, found {len(buttons)}"
    )
    button = buttons[0]
    parent = button.parentWidget()
    while parent is not None:  # 頁面可捲動時, 先把「?」捲進可見範圍 (和使用者用 Tab 走到它一樣)
        if isinstance(parent, QScrollArea):
            parent.ensureWidgetVisible(button)
            settle(100)
            break
        parent = parent.parentWidget()
    button.click()  # 開卡時 HelpButton 自己會把被捲出視野的「?」捲進來
    settle(300)
    popup = button.popup
    if popup is None or not popup.isVisible():
        # 彈出視窗在別的視窗搶走焦點時會被關掉 (同時有其他截圖在跑): 等過「剛關閉不重開」的時間再點一次
        settle(500)
        button.click()
        settle(300)
        popup = button.popup
    assert popup is not None and popup.isVisible()
    shot = base if base is not None else window.grab()
    offset = popup.mapToGlobal(QPoint(0, 0)) - window.mapToGlobal(QPoint(0, 0))
    painter = QPainter(shot)
    painter.drawPixmap(offset, popup.grab())
    painter.end()
    return shot


def _help_dialog_pixmap(window: MainWindow, card_id: str) -> QPixmap:
    """設定對話框裡的「?」: 主視窗加對話框加卡片 (對話框與卡片都留著不關); sanger- 開頭的用 Sanger 頁的"""
    page: AnalysisPage = _sanger_page(window) if card_id.startswith("sanger-") else _ngs(window)
    dialog = page.make_settings_dialog()
    dialog.show()
    settle(300)
    shot = window.grab()
    offset = dialog.mapToGlobal(QPoint(0, 0)) - window.mapToGlobal(QPoint(0, 0))
    painter = QPainter(shot)
    painter.drawPixmap(offset, dialog.grab())
    painter.end()
    return _help_pixmap(window, card_id, shot, dialog)


# 卡片編號 → 開卡片前要先擺好的畫面 (None: 設定對話框)
HELP_SCREENS: dict[str, Callable[[MainWindow], None] | None] = {
    "ngs-samples": _ngs_ready,
    "ngs-settings": _ngs_ready,
    "ngs-primer": None,
    "ngs-tools": None,
    "ngs-flow": _ngs_running,
    "results-ngs-table": _results_ngs("all-ok"),
    "results-ngs-file": _results_ngs("all-ok"),
    "sanger-samples": _sanger_ready,
    "sanger-settings": _sanger_ready,
    "sanger-primer": None,
    "sanger-tools": None,
    "sanger-flow": _sanger_running,
    "results-sanger-table": _results_sanger("partial"),
    "results-sanger-file": _results_sanger("partial"),
    "db-sequences": _db_ready,
    "db-fasta": _db_ready,
    "db-accession2taxid": _db_ready,
    "db-own-sequences": _db_ready_table,
    "db-taxdb": _db_ready,
    "db-output": _db_ready,
    "db-plan": _db_ready,
    "db-merge-sources": _db_merge_ready_state,
    "db-build-flow": _db_running,
    "db-merge-flow": _db_merge_running,
}


def _help_state(card_id: str) -> State:
    screen = HELP_SCREENS[card_id]
    if screen is None:
        return State(render=lambda w: _help_dialog_pixmap(w, card_id))
    return State(apply=screen, render=lambda w: _help_pixmap(w, card_id))


# 狀態名稱 → 畫面狀態 (新增狀態時在這裡加一列)
STATES: dict[str, State] = {
    "default": State(),
    "banners": State(apply=_banners, startup=lambda: fake_startup("vsearch: not found", behind=2)),
    "log-open": State(apply=_log_open),
    "fish-clicked": State(apply=_fish_clicked),
    "menu-footer": State(render=lambda w: _menu_pixmap(w, w._show_version_menu)),
    "menu-language": State(render=lambda w: _menu_pixmap(w, w._show_language_menu)),
    "compact": State(size=COMPACT_SIZE, apply=_ngs_running),
    "running": State(apply=_ngs_running),
    "results-tab": State(apply=_results_tab),
    "sanger": State(apply=_sanger),
    "fish-moods": State(render=_fish_moods),
    "ngs-empty": State(apply=_ngs_empty),
    "ngs-partial": State(apply=_ngs_partial),
    "ngs-ready": State(apply=_ngs_ready),
    "ngs-ready-compact": State(size=COMPACT_SIZE, apply=_ngs_ready),
    "ngs-run-json": State(apply=_ngs_run_json),
    "ngs-run-json-loaded": State(apply=lambda w: _ngs_run_json(w, load=True)),
    "ngs-run-json-detail": State(apply=lambda w: _ngs_run_json(w, load=True, expand=True)),
    "ngs-info-ok": State(apply=lambda w: _ngs_info(w, "ok")),
    "ngs-info-warning": State(apply=lambda w: _ngs_info(w, "warning")),
    "ngs-info-error": State(apply=lambda w: _ngs_info(w, "error")),
    "ngs-pairing-error": State(apply=_ngs_pairing_error),
    "ngs-preflight-error": State(apply=_ngs_preflight_error),
    "ngs-long-names": State(apply=_ngs_long_names),
    "ngs-running": State(apply=_ngs_running),
    "ngs-warming": State(apply=_ngs_warming),
    "ngs-cancelling": State(apply=_ngs_cancelling),
    "ngs-cancelled": State(apply=_ngs_cancelled),
    "sanger-ready": State(apply=_sanger_ready),
    "db-empty": State(apply=_db_empty),
    "db-partial": State(apply=_db_partial),
    "db-errors": State(apply=_db_errors),
    "db-unmapped": State(apply=_db_unmapped),
    "db-exists": State(apply=_db_exists),
    "db-checking": State(apply=_db_checking),
    "db-ready": State(apply=_db_ready),
    "db-ready-compact": State(size=COMPACT_SIZE, apply=_db_ready),
    "db-ready-table": State(apply=_db_ready_table),
    "db-ready-own": State(apply=_db_ready_own),
    "db-own-open": State(apply=_db_own_open),
    "db-running": State(apply=_db_running),
    "db-cancelling": State(apply=_db_cancelling),
    "db-cancelled": State(apply=_db_cancelled),
    "db-done": State(apply=_db_done),
    "db-failed": State(apply=_db_failed),
    "db-merge-empty": State(apply=_db_merge_empty),
    "db-merge-partial": State(apply=_db_merge_partial),
    "db-merge-error": State(apply=_db_merge_error),
    "db-merge-ready": State(apply=_db_merge_ready_state),
    "db-merge-running": State(apply=_db_merge_running),
    "db-merge-done": State(apply=_db_merge_done),
    "sanger-running": State(apply=_sanger_running),
    "results-ngs-all-ok": State(apply=_results_ngs("all-ok")),
    "results-ngs-long": State(apply=_results_ngs("long")),
    "results-ngs-partial": State(apply=_results_ngs("partial")),
    "results-ngs-no-summary": State(apply=_results_ngs("no-summary")),
    "results-ngs-mixed-batches": State(apply=_results_ngs("mixed-batches")),
    "results-ngs-all-failed": State(apply=_results_ngs("all-failed")),
    "results-sanger-partial": State(apply=_results_sanger("partial")),
    "results-sanger-all-matched": State(apply=_results_sanger("all-matched")),
    "results-error": State(apply=_results_error),
    "guide": State(render=lambda w: _doc_pixmap(w, "guide")),
    "guide-search": State(render=lambda w: _doc_pixmap(w, "guide", _doc_search)),
    "guide-narrow": State(render=lambda w: _doc_pixmap(w, "guide", _doc_narrow)),
    "guide-cite": State(render=lambda w: _doc_pixmap(w, "guide", _doc_cite)),
    "changelog": State(render=lambda w: _doc_pixmap(w, "changelog")),
    # 背景是欄位已填好的分析頁: 使用者填好才會去開「參數」, 側邊欄蝦虎的句子也才對得上
    "settings": State(apply=_ngs_ready, render=lambda w: _dialog_pixmap(w, errors=False)),
    "settings-error": State(apply=_ngs_ready, render=lambda w: _dialog_pixmap(w, errors=True)),
    "settings-custom": State(
        apply=_ngs_ready,
        prepare=_primers_saved,
        render=lambda w: _dialog_pixmap(w, False, _select_custom),
    ),
    "settings-delete": State(
        apply=_ngs_ready,
        prepare=_primers_saved,
        render=lambda w: _dialog_pixmap(w, False, _mark_delete),
    ),
    "settings-new": State(
        apply=_ngs_ready,
        prepare=_primers_saved,
        render=lambda w: _dialog_pixmap(w, False, _new_custom),
    ),
    "settings-file-problem": State(
        apply=_ngs_ready,
        prepare=_primers_broken,
        render=lambda w: _dialog_pixmap(w, errors=False),
    ),
    "settings-missing": State(
        apply=_missing_primer, render=lambda w: _dialog_pixmap(w, errors=False)
    ),
    "ngs-primer-missing": State(apply=lambda w: (_ngs_ready(w), _missing_primer(w))[0]),
    "sanger-settings": State(
        apply=_sanger_ready, render=lambda w: _dialog_pixmap(w, errors=False, mode="sanger")
    ),
    "sanger-settings-error": State(
        apply=_sanger_ready, render=lambda w: _dialog_pixmap(w, errors=True, mode="sanger")
    ),
    **{f"help-{card_id}": _help_state(card_id) for card_id in HELP_SCREENS},
}


def parse_size(text: str) -> tuple[int, int]:
    width, _, height = text.lower().partition("x")
    return int(width), int(height)


class _PreviewClock(datetime):
    """Sanger 頁算結果檔名用的時鐘: 固定在示意資料的日期"""

    @classmethod
    def now(cls, tz: tzinfo | None = None) -> "_PreviewClock":
        return cls.fromtimestamp(PREVIEW_REF_DATE.timestamp(), tz)


def open_state(name: str, size: str | None = None) -> tuple[MainWindow, QWidget]:
    """建立主視窗並擺到指定狀態; 回傳 (主視窗, 要截圖或稽核的元件)

    呼叫前要先建好 QApplication、套用主題、設定語言並把 ui_state.STATE_FILE 指到暫存檔。
    對照表的資料來源會換成假資料 (換掉 main_window 模組內的名稱, 呼叫端不需還原)。
    render 型的狀態沒有單一元件, 此時回傳主視窗本身 (呼叫端用 render_state 取圖)。
    """
    temp = Path(tempfile.mkdtemp(prefix="trim2sort_preview_"))
    primers.CUSTOM_FILE = temp / "ref" / "custom_primers.json"  # 不讀寫真的 ref/
    ref_file = temp / PREVIEW_REF_NAME
    ref_file.write_bytes(b"")
    env = PreviewEnv(str(ref_file), PREVIEW_REF_DATE, temp)
    state = STATES[name]
    if state.prepare:
        state.prepare(env)
    mock.patch.object(main_window, "find_latest_ref_file", lambda: env.ref_path).start()
    # 資料庫預讀換成假的: 預覽不讀任何大檔
    mock.patch.object(ngs_page, "database_files", lambda *_a, **_k: []).start()
    mock.patch.object(ngs_page, "warm_database", lambda *_a, **_k: 0).start()
    mock.patch.object(main_window, "read_reference_date", lambda _path: env.generated_at).start()
    mock.patch.object(main_window, "count_supplement_rows", lambda _path: 1).start()
    mock.patch.object(sanger_page, "datetime", _PreviewClock).start()  # 結果檔名的「月.日」固定
    # 設定對話框的工具路徑: 示意路徑 (不帶出本機的真實資料夾)
    mock.patch.object(analysis, "find_tool", lambda name: PREVIEW_TOOL_DIR / f"{name}.exe").start()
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
