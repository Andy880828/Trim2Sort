"""開發用截圖工具: 單獨把結果分頁 (ResultsView) 畫成 PNG, 使用假的報告 (不開檔、不分析)

Developer tool: render the ResultsView alone with fake reports and save a PNG.

用法: uv run python scripts/ui_preview_results.py --lang en --state ngs-partial --size 808x520 --out shots
狀態寫在 STATES 對照表, 新增畫面狀態時加一列即可。
"""

import argparse
from collections.abc import Callable
from datetime import datetime, timedelta
import os
from pathlib import Path
import sys

# Windows 的 offscreen 平台沒有系統字型 (字會變成方框), 所以預設用真實視窗平台 (截圖時會短暫出現視窗)
if "--offscreen" in sys.argv:
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from PySide6.QtCore import QCoreApplication
from PySide6.QtWidgets import QApplication, QVBoxLayout, QWidget

from src.ngs import AnalysisReport, SampleOutcome, SampleStatus
from src.sanger import SangerReport
from src.ui.results_view import ResultsView
from src.ui.theme import apply_theme
from src.utils.i18n import set_language

SETTLE_MS = 300  # 建好後等排版穩定再截圖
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
    if state == "ngs-all-failed":
        outcomes = tuple(
            SampleOutcome(f"site{i}", SampleStatus.FAILED, "BLAST step: exit status 1")
            for i in range(1, 5)
        )
        return AnalysisReport(outcomes, (), RESULT_DIR.parent)
    ok = _ngs_ok_rows(with_counts=state != "ngs-no-counts")
    if state == "ngs-all-ok":
        return AnalysisReport(tuple(ok), (), RESULT_DIR)
    outcomes = [
        *ok,
        SampleOutcome("site7", SampleStatus.FAILED, "BLAST step: " + LONG_ERROR.splitlines()[0]),
        SampleOutcome("site3", SampleStatus.EMPTY, "No read pair merged"),
    ]
    stale = (datetime.now() - timedelta(days=437)).date().isoformat()
    warnings = (
        ("No Chinese-name version was produced: reference table not found",)
        if state == "ngs-partial"
        else ()
    )
    notes = (f"Reference table generated {stale}, 437 days old",)
    if state == "ngs-no-counts":
        return AnalysisReport(tuple(outcomes), (), RESULT_DIR)
    return AnalysisReport(tuple(outcomes), warnings, RESULT_DIR, notes)


def sanger_report(state: str) -> SangerReport:
    unmatched = () if state == "sanger-all-matched" else ("A03", "B12", "C07")
    return SangerReport(
        total=24,
        matched=24 - len(unmatched),
        unmatched=unmatched,
        result_file=RESULT_DIR.parent / "12.12_N=24.xlsx",
        zh_file=RESULT_DIR.parent / "12.12_N=24_zh.xlsx",
        warnings=(),
    )


def _error(view: ResultsView) -> None:
    view.show_error(LONG_ERROR)


# 狀態名稱 → (結果頁種類, 填入內容的函式)
STATES: dict[str, tuple[str, Callable[[ResultsView, str], None]]] = {
    "ngs-all-ok": ("ngs", lambda v, s: v.show_ngs_report(ngs_report(s))),
    "ngs-partial": ("ngs", lambda v, s: v.show_ngs_report(ngs_report(s))),
    "ngs-no-counts": ("ngs", lambda v, s: v.show_ngs_report(ngs_report(s))),
    "ngs-all-failed": ("ngs", lambda v, s: v.show_ngs_report(ngs_report(s))),
    "sanger-partial": ("sanger", lambda v, s: v.show_sanger_report(sanger_report(s))),
    "sanger-all-matched": ("sanger", lambda v, s: v.show_sanger_report(sanger_report(s))),
    "error": ("ngs", lambda v, _s: _error(v)),
}


def parse_size(text: str) -> tuple[int, int]:
    width, _, height = text.lower().partition("x")
    return int(width), int(height)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--lang", choices=("zh", "en"), default="zh")
    parser.add_argument("--size", default="808x520", help="size of the work area, e.g. 808x520")
    parser.add_argument("--state", choices=sorted(STATES), default="ngs-partial")
    parser.add_argument("--out", default="ui_shots", help="output folder")
    parser.add_argument(
        "--offscreen",
        action="store_true",
        help="use the offscreen platform (no fonts; layout debugging only)",
    )
    args = parser.parse_args()

    set_language(args.lang)
    app = QApplication(sys.argv[:1])
    apply_theme(app)
    kind, fill = STATES[args.state]
    host = QWidget()
    host.setObjectName("WorkArea")
    layout = QVBoxLayout(host)
    layout.setContentsMargins(0, 0, 0, 0)
    view = ResultsView(kind)
    layout.addWidget(view)
    fill(view, args.state)
    width, height = parse_size(args.size)
    host.setGeometry(20, 20, width, height)
    host.show()
    deadline = datetime.now() + timedelta(milliseconds=SETTLE_MS)
    while datetime.now() < deadline:
        QCoreApplication.processEvents()
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    target = out / f"{args.state}_{args.lang}_{width}x{height}.png"
    if not host.grab().save(str(target)):
        print(f"cannot save {target}", file=sys.stderr)
        return 1
    print(target)
    return 0


if __name__ == "__main__":
    sys.exit(main())
