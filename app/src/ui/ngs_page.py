"""NGS 分析頁: 資料庫資料夾與下拉、樣本資料夾、輸出資料夾, 與 NGS 設定

NGS analysis page. The shared skeleton is in analysis.py (database folder and dropdown, primer sets
and the settings dialog are shared with Sanger); this file holds what only NGS has:
sample pairing feedback, previous-output warning, thresholds, database warm-up and the run request.
"""

from collections.abc import Callable
import contextlib
from enum import StrEnum
from pathlib import Path
import threading
from typing import cast

from PySide6.QtCore import QObject, Signal, Slot
from PySide6.QtGui import QCloseEvent
from PySide6.QtWidgets import QWidget

from src.ngs import (
    NGS_STEPS,
    WARM_MEMORY_RATIO,
    AnalysisReport,
    NGSConfig,
    NGSRequest,
    NGSRun,
    SamplePairingError,
    database_files,
    find_previous_outputs,
    list_sequence_files,
    pair_samples,
    prepare_ngs_run,
    should_warm,
    total_physical_memory,
    warm_database,
)
from src.ui.analysis import (
    NO_FEEDBACK,
    AnalysisPage,
    Feedback,
    FeedbackKind,
    SampleScan,
    StepInfo,
)
from src.ui.fish_lines import Mood, Say, line_text
from src.ui.page_base import Shell
from src.ui.results_view import common_suffix
from src.ui.settings_dialog import NGS_PROFILE, SettingsValues, values_from_config
from src.utils import ui_state
from src.utils.i18n import N_, tr
from src.utils.logger_utils import get_logger

logger = get_logger(__name__)

SUMMARY_FORMAT = "{primer} · Q{quality} · ≥{length} bp"  # 參數列與標頭的設定摘要 (純格式字串)
# 里程碑的標籤: 步驟字母 → 短名稱; 完整名稱取自 NGS_STEPS
SHORT_LABELS = {
    "A": N_("Primer"),
    "B": N_("合併"),
    "C": N_("品質"),
    "D": N_("長度"),
    "E": N_("去重"),
    "F": N_("ZOTU"),
    "G": N_("OTU 表"),
    "H": N_("BLAST"),
    "I": N_("整理"),
}
BLAST_LETTER = "H"  # 預讀要等的步驟 (BLAST 比對)


def _after_name(filename: str, sample: str) -> str:
    """檔名中樣本名稱之後的部分 (例如 _R1_001.fastq.gz); 檔名不是以樣本名稱開頭時用完整檔名"""
    return filename[len(sample) :] if filename.startswith(sample) else filename


class WarmState(StrEnum):
    """BLAST 資料庫預讀的狀態"""

    IDLE = "idle"  # 沒有可預讀的資料庫 (還沒選好)
    WARMING = "warming"
    DONE = "done"  # 讀完、被取消或失敗 (失敗只記 log, 不影響分析)
    SKIPPED = "skipped"  # 資料庫比記憶體大, 預讀沒有意義而略過 (第一次比對仍會久一點)


class _WarmSignals(QObject):
    """預讀執行緒回報結束用的訊號 (從背景執行緒發, 在主執行緒收)"""

    done = Signal(object)


class NgsPage(AnalysisPage):
    """NGS 分析頁"""

    mode_key = "ngs"
    results_kind = "ngs"
    help_samples = "ngs-samples"
    help_settings = "ngs-settings"
    help_flow = "ngs-flow"
    per_sample = True
    settings_profile = NGS_PROFILE
    # 資料庫列沿用 5.0 的文字 (版面逐像素不變); 「BLAST 資料庫」正名由 NGS 頁的工作包處理,
    # 合併後兩頁文字一致時刪掉這四行, 改用 AnalysisPage 的共用預設

    def __init__(self, shell: Shell, parent: QWidget | None = None) -> None:
        self.config = NGSConfig()
        self._warm_key: tuple[str, str] | None = None
        self._warm_state = WarmState.IDLE
        self._warm_cancel: threading.Event | None = None
        self._warm_thread: threading.Thread | None = None
        self._warm_signals = _WarmSignals()
        super().__init__(shell, parent)
        self._warm_signals.done.connect(self._on_warm_done)
        self.finish_init()
        saved = self.restore_state(ui_state.NGS_FOLDER_KEYS, ui_state.NGS_TEXT_KEYS)
        self._restore_primer(saved.get("primer_set", ""))
        if saved:
            self.fill(
                samples=saved.get("samples_path"),
                outputs=saved.get("outputs_path"),
                database_dir=saved.get("database_path", ""),
                database=saved.get("database_selector", ""),
            )

    # --- 基本資訊 ---

    def mode_title(self) -> str:
        return tr("NGS 分析")

    def step_definitions(self) -> list[StepInfo]:
        return [
            StepInfo(step.letter, tr(SHORT_LABELS[step.letter]), tr(step.label))
            for step in NGS_STEPS
        ]

    def samples_hint(self) -> str:
        return tr("成對的 R1、R2 FASTQ")

    # --- 資料庫預讀 ---

    def on_database_evaluated(self) -> None:
        self._maybe_warm()

    def _current_warm_key(self) -> tuple[str, str] | None:
        field_ = self.database_row.path_field
        if field_ is None or not self._database_ready or not Path(field_.path()).is_dir():
            return None
        return field_.path(), self.db_combo.currentText()

    def _maybe_warm(self) -> None:
        """資料庫資料夾與資料庫都選好時, 在背景把資料庫讀進檔案快取; 換資料庫就取消前一個

        預讀不用 TaskRunner (它的執行緒會讓「上一個分析停止中」誤判), 分析不等它; 前一個預讀的
        執行緒還沒結束時, 新的先等它結束再開始, 所以同時只會有一個在讀。失敗只記 log。
        """
        key = self._current_warm_key()
        if key == self._warm_key:
            return
        self.cancel_warm()
        self._warm_key = key
        if key is None:
            self._warm_state = WarmState.IDLE
            return
        self._warm_state = WarmState.WARMING
        cancel = threading.Event()
        previous = self._warm_thread
        thread = threading.Thread(
            target=self._warm_worker, args=(key, cancel, previous), daemon=True
        )
        self._warm_cancel, self._warm_thread = cancel, thread
        thread.start()

    def _warm_worker(
        self,
        key: tuple[str, str],
        cancel: threading.Event,
        previous: threading.Thread | None,
    ) -> None:
        if previous is not None:
            previous.join()
        skipped = False
        try:
            files = database_files(Path(key[0]), key[1])
            if files and not cancel.is_set():
                skipped = not self._worth_warming(files, key[1])
                if not skipped:
                    warm_database(files, cancel)
        except Exception:
            logger.exception(tr("BLAST 資料庫預讀失敗（不影響分析）：{name}", name=key[1]))
        try:
            self._warm_signals.done.emit((key, skipped))
        except RuntimeError:
            return  # 頁面已銷毀

    @staticmethod
    def _worth_warming(files: list[Path], name: str) -> bool:
        """資料庫比實體記憶體的一定比例還大就不預讀 (判斷見 should_warm); 結果寫一行 log"""
        size = 0
        for path in files:
            with contextlib.suppress(OSError):
                size += path.stat().st_size
        memory = total_physical_memory()
        worth = should_warm(size, memory)
        gib = 1024**3
        if memory is None:
            logger.info(tr("取不到實體記憶體大小，照常預讀 BLAST 資料庫：{name}", name=name))
        elif not worth:
            logger.info(
                tr(
                    "BLAST 資料庫 {name} 共 {size:.1f} GB，超過實體記憶體 {memory:.1f} GB 的 {percent}%，略過預讀",
                    name=name,
                    size=size / gib,
                    memory=memory / gib,
                    percent=round(WARM_MEMORY_RATIO * 100),
                )
            )
        return worth

    @Slot(object)
    def _on_warm_done(self, payload: object) -> None:
        key, skipped = cast("tuple[tuple[str, str], bool]", payload)
        if key == self._warm_key and self._warm_state is WarmState.WARMING:
            self._warm_state = WarmState.SKIPPED if skipped else WarmState.DONE
            self._publish()

    def cancel_warm(self) -> None:
        """取消目前的預讀 (換資料庫與關閉視窗時呼叫); 資料庫沒變就不重做"""
        if self._warm_cancel is not None:
            self._warm_cancel.set()
        self._warm_key = None

    def closeEvent(self, event: QCloseEvent) -> None:
        self.cancel_warm()
        super().closeEvent(event)

    def say_context(self) -> Say | None:
        """BLAST 步驟且預讀還沒完成: 蝦虎先講第一次比對要讀資料庫 (H-2)"""
        info = self._info
        if info is None or self._warm_state not in (WarmState.WARMING, WarmState.SKIPPED):
            return None
        if self._steps[min(info.step, len(self._steps) - 1)].letter != BLAST_LETTER:
            return None
        return Say(Mood.WORK, "H-2", line_text("H-2"))

    # --- 樣本與輸出 ---

    def scan_samples(self, folder: Path) -> SampleScan:
        try:
            samples = pair_samples(list_sequence_files(folder))
        except SamplePairingError as error:
            problems = error.problems
            text = problems[0]
            if len(problems) > 1:
                text += tr("，另有 {extra} 個問題", extra=len(problems) - 1)
            return SampleScan(
                None,
                Feedback(
                    FeedbackKind.ERROR,
                    text,
                    # 只有一筆時展開後是同一句話, 不放連結
                    tuple((problem,) for problem in problems) if len(problems) > 1 else (),
                    toggle_text=tr("查看全部"),
                ),
                tr("樣本檔案無法配對"),
            )
        except OSError as error:
            text = tr("無法讀取樣本資料夾：{error}", error=error)
            return SampleScan(None, Feedback(FeedbackKind.ERROR, text), tr("無法讀取樣本資料夾"))
        suffix = common_suffix([s.name for s in samples])  # 與結果頁同一套規則
        rows = tuple(
            (
                s.name[: -len(suffix)] if suffix else s.name,
                _after_name(s.r1.name, s.name),
                _after_name(s.r2.name, s.name),
            )
            for s in samples
        )
        return SampleScan(
            len(samples),
            Feedback(
                FeedbackKind.OK,
                tr("找到 {count} 個樣本", count=len(samples)),
                rows,
                (tr("樣本"), "R1", "R2"),
                detail_note=tr("樣本名稱共同後綴 {suffix}", suffix=suffix) if suffix else "",
            ),
        )

    def outputs_note(self, folder: Path, sample_count: int | None) -> Feedback:
        try:
            if find_previous_outputs(folder):
                return Feedback(FeedbackKind.WARNING, tr("已有上次的結果，開始分析時會清除"))
            if not any(folder.iterdir()):
                return Feedback(FeedbackKind.MUTED, tr("資料夾是空的"))
        except OSError as error:
            return Feedback(FeedbackKind.ERROR, tr("無法讀取資料夾：{error}", error=error))
        return NO_FEEDBACK

    # --- 設定 ---

    def primer_config(self) -> NGSConfig:
        return self.config

    def settings_values(self) -> SettingsValues:
        return values_from_config(self.config, self.tool_overrides)

    def apply_config(self, values: SettingsValues) -> None:
        assert values.length_threshold is not None  # NGS 的設定對話框一定有長度門檻
        self.config.quality_threshold = values.quality_threshold
        self.config.length_threshold = values.length_threshold

    def summary_text(self) -> str:
        return self.mark_modified(
            SUMMARY_FORMAT.format(
                primer=self.primer_summary(),
                quality=self.config.quality_threshold,
                length=self.config.length_threshold,
            )
        )

    # --- 開始 ---

    def prepare_run(self) -> object:
        database_dir = self.database_row.path_field
        samples, outputs = self.samples_row.path_field, self.outputs_row.path_field
        assert database_dir is not None and samples is not None and outputs is not None
        self.config.ref_path = self.shell.current_ref_path()
        request = NGSRequest(
            database_dir=Path(database_dir.path()),
            database_selector=self.db_combo.currentText(),
            samples_dir=Path(samples.path()),
            outputs_dir=Path(outputs.path()),
            config=self.config,
            tool_overrides=dict(self.tool_overrides),
        )
        return prepare_ngs_run(request)

    def run_sample_count(self, run: object) -> int:
        return len(cast("NGSRun", run).samples)

    def run_work(self, run: object) -> Callable[..., object]:
        return cast("NGSRun", run).run

    def deliver_report(self, report: object, elapsed: float) -> None:
        assert isinstance(report, AnalysisReport)
        self.results.show_ngs_report(report, elapsed)

    def run_summary_items(self) -> tuple[list[tuple[str, str]], str]:
        samples = self.samples_row.path_field
        assert samples is not None
        sample_name = Path(samples.path()).name
        count = len(cast("NGSRun", self._run).samples) if self._run is not None else 0
        items = [
            (tr("BLAST 資料庫"), self.db_combo.currentText()),
            (tr("樣本"), tr("{name} · {count} 個", name=sample_name, count=count)),
            (tr("輸出"), self._output_name()),
            (tr("參數"), self.summary_text()),
        ]
        short = " · ".join(
            [self.db_combo.currentText(), sample_name, self._output_name(), self.summary_text()]
        )
        return items, short
