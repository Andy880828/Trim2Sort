"""NGS 分析頁: 資料庫資料夾與下拉、樣本資料夾、輸出資料夾, 與 NGS 設定

NGS analysis page. The shared skeleton is in analysis.py (database folder and dropdown, primer sets
and the settings dialog are shared with Sanger); this file holds what only NGS has:
sample pairing feedback, previous-output warning, thresholds, database warm-up and the run request.
"""

from collections.abc import Callable
import contextlib
from dataclasses import dataclass, replace
from enum import StrEnum
import os
from pathlib import Path
import threading
from typing import cast

from PySide6.QtCore import QObject, Qt, Signal, Slot
from PySide6.QtGui import QCloseEvent, QGuiApplication
from PySide6.QtWidgets import QFileDialog, QWidget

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
from src.primers import BUILTIN_SETS, PrimerSet, load_custom_primers, name_key
from src.run_config import (
    RecordedSample,
    RunFile,
    RunFileError,
    RunSettings,
    absolute,
    compare_samples,
    read_run_file,
    run_file_path,
)
from src.sample_info import TEMPLATE_FILENAME, SampleInfo, load_sample_info, write_template
from src.ui.analysis import (
    NO_FEEDBACK,
    AnalysisPage,
    Feedback,
    FeedbackKind,
    SampleInfoRow,
    SampleScan,
    StepInfo,
)
from src.ui.fish_lines import Mood, Say, line_text
from src.ui.page_base import Shell
from src.ui.results_view import common_suffix
from src.ui.settings_dialog import NGS_PROFILE, SettingsValues, values_from_config
from src.utils import ui_state
from src.utils.background import PreflightError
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


@dataclass(frozen=True)
class _LoadNotice:
    """載入 run.json 的結果 (顯示在輸出資料夾列; 使用者改輸出資料夾後清掉)

    rows 是逐項的 (項目, 狀況); problems 是沒有套用或對不上的項數; failed 時 text 是原因, rows 為空。
    """

    folder: str
    text: str
    rows: tuple[tuple[str], ...] = ()
    problems: int = 0
    failed: bool = False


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
        self._load_notice: _LoadNotice | None = None
        self._sample_info: SampleInfo | None = None  # 目前使用的樣本資訊表的檢查結果
        self._sample_info_note = ""  # 沒有使用時多說的一句 (上次的檔案找不到)
        self._sample_names: tuple[str, ...] = ()  # 樣本資料夾目前配對出的樣本名 (流程順序)
        super().__init__(shell, parent)
        self._warm_signals.done.connect(self._on_warm_done)
        self.finish_init()
        saved = self.restore_state(ui_state.NGS_FOLDER_KEYS, ui_state.NGS_TEXT_KEYS)
        self._restore_primer(saved.get("primer_set", ""))
        self._restore_sample_info(saved.get("sample_info_path", ""))
        app = QGuiApplication.instance()
        if isinstance(app, QGuiApplication):
            app.applicationStateChanged.connect(self._on_app_state)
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

    def _eval_samples(self) -> None:
        self._sample_names = ()  # scan_samples 配對成功才會填
        super()._eval_samples()
        self._eval_sample_info()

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
        self._sample_names = tuple(s.name for s in samples)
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
        base = self._outputs_base_note(folder)
        if base.kind is FeedbackKind.ERROR or not run_file_path(folder).is_file():
            return base
        notice = self._load_notice
        if notice is None or notice.folder != absolute(folder):
            # 舊結果警告照常顯示; 連結接在它後面 (沒有其他說明時才補一句)
            if not base.text:
                base = Feedback(FeedbackKind.MUTED, tr("有 run.json（上次的設定紀錄）"))
            return replace(
                base,
                keep_text=True,
                action_text=tr("載入"),
                action_tip=tr("載入設定：把 run.json 記下的設定填回頁面，不會開始分析"),
            )
        if notice.failed:
            detail = ((base.text,),) if base.text else ()
            return Feedback(
                FeedbackKind.WARNING,
                notice.text,
                detail,
                toggle_text=tr("詳細"),
                keep_text=True,
                action_text=tr("載入"),
                action_tip=tr("載入設定：把 run.json 記下的設定填回頁面，不會開始分析"),
            )
        # 載入過: 舊結果警告保留原文, 載入結果放進「詳細」清單; 沒有其他說明時以載入結果當文字
        kind = FeedbackKind.WARNING if notice.problems else FeedbackKind.OK
        return Feedback(
            base.kind if base.text else kind,
            base.text or notice.text,
            notice.rows,
            toggle_text=tr("詳細"),
            keep_text=True,
            # 回饋行已被舊結果警告佔用時, 載入結果寫在清單上方 (清單在有項目對不上時自動展開)
            detail_note=notice.text if base.text else "",
        )

    def _outputs_base_note(self, folder: Path) -> Feedback:
        try:
            if find_previous_outputs(folder):
                return Feedback(FeedbackKind.WARNING, tr("已有上次的結果，開始分析時會清除"))
            if not any(folder.iterdir()):
                return Feedback(FeedbackKind.MUTED, tr("資料夾是空的"))
        except OSError as error:
            return Feedback(FeedbackKind.ERROR, tr("無法讀取資料夾：{error}", error=error))
        return NO_FEEDBACK

    def _on_outputs_changed(self) -> None:
        self._load_notice = None
        super()._on_outputs_changed()

    # --- 載入 run.json ---

    def on_outputs_action(self) -> None:
        """輸出資料夾列的「載入這次的設定」: 把 run.json 的設定填回頁面 (不開始分析)"""
        field_ = self.outputs_row.path_field
        if self._running or field_ is None or not field_.path():
            return
        folder = Path(field_.path())
        key = absolute(folder)
        try:
            run_file = read_run_file(run_file_path(folder))
        except RunFileError as error:
            logger.warning(tr("無法載入 {path}：{error}", path=run_file_path(folder), error=error))
            self._load_notice = _LoadNotice(
                key, tr("無法載入 run.json：{reason}", reason=error), failed=True
            )
            self._eval_outputs()
            self._after_eval()
            return
        self._apply_run_file(run_file, key)

    def _apply_run_file(self, run_file: RunFile, folder_key: str) -> None:
        settings = run_file.settings
        applied: list[tuple[str]] = []
        problems: list[str] = []

        def record(item: str, ok: str = "", problem: str = "") -> None:
            # 清單是單欄的完整句子 (欄寬不夠時中間省略): 沒問題的寫「項目：內容」, 有問題的句子自己帶項目
            if problem:
                problems.append(problem)
            else:
                applied.append((tr("{item}：{value}", item=item, value=ok),))

        self.fill(
            samples=settings.samples_dir,
            database_dir=settings.database_dir,
            database=settings.database_selector,
        )
        self._apply_database(settings, record)
        self._apply_samples(settings, record)
        self._apply_primer(settings.primer_set, record)
        self.config.quality_threshold = settings.quality_threshold
        self.config.length_threshold = settings.length_threshold
        record(tr("品質門檻"), str(settings.quality_threshold))
        record(tr("長度門檻"), str(settings.length_threshold))
        self._apply_tools(settings, record)
        self._apply_ref(settings, record)
        self._apply_sample_info(settings, record)

        when = run_file.written_at.astimezone().strftime("%Y-%m-%d %H:%M")
        text = tr("已載入 {time} 的設定", time=when)
        if problems:
            text = tr("已載入 {time} 的設定，{count} 項沒有套用", time=when, count=len(problems))
        # 對不上的排在最前面: 清單高度有限, 要捲動才看得到的不該是問題
        rows = (*((problem,) for problem in problems), *applied)
        self._load_notice = _LoadNotice(folder_key, text, rows, len(problems))
        logger.info(text)
        for problem in problems:
            logger.warning(tr("載入設定：{problem}", problem=problem))
        self._eval_outputs()
        self._save_state()
        self._after_eval()
        notice = tr("{text}（逐項見輸出資料夾列的「詳細」）", text=text) if problems else text
        self.hold_notice(notice, warning=bool(problems))
        # 動作列的這一句只在「可以開始」時顯示; 有欄位沒填 (例如找不到資料庫) 時動作列寫的是還缺什麼,
        # 所以有項目對不上就直接展開清單, 不可讓使用者要自己點「詳細」才知道哪些沒有套用
        if problems and not self.outputs_row.expanded:
            self.outputs_row.toggle_list()

    def _apply_database(self, settings: RunSettings, record: Callable[..., None]) -> None:
        item = tr("BLAST 資料庫")
        if not Path(settings.database_dir).is_dir():
            record(item, problem=tr("資料庫資料夾不存在：{path}", path=settings.database_dir))
            return
        names = [self.db_combo.itemText(i) for i in range(self.db_combo.count())]
        if settings.database_selector in names:
            record(item, settings.database_selector)
            return
        # 不可讓下拉停在別的資料庫上 (fill 找不到時會選第一個): 清成未選
        self.db_combo.setCurrentIndex(-1)
        self.db_combo.set_placeholder(tr("請重新選擇"))
        record(
            item,
            problem=tr("找不到資料庫 {name}，請重新選擇", name=settings.database_selector),
        )

    def _apply_samples(self, settings: RunSettings, record: Callable[..., None]) -> None:
        item = tr("樣本資料夾")
        folder = Path(settings.samples_dir)
        if not folder.is_dir():
            record(item, problem=tr("樣本資料夾不存在：{path}", path=settings.samples_dir))
            return
        try:
            current = tuple(
                RecordedSample(s.name, s.r1.name, s.r2.name)
                for s in pair_samples(list_sequence_files(folder))
            )
        except (SamplePairingError, OSError):
            record(item, problem=tr("樣本資料夾無法配對，沒有核對樣本清單"))
            return
        diff = compare_samples(settings.samples, current)
        if diff:
            record(item, problem=tr("樣本與當時不同：{diff}", diff=diff))
        else:
            record(item, tr("已填入；樣本名稱與檔名和當時相同"))

    def _apply_primer(self, recorded: PrimerSet, record: Callable[..., None]) -> None:
        item = tr("Primer 組合")
        key = name_key(recorded.name)
        found = next(
            (s for s in (*BUILTIN_SETS, *load_custom_primers().sets) if name_key(s.name) == key),
            None,
        )
        chosen = PrimerSet("", recorded.forward, recorded.reverse)  # 未儲存的自訂組合
        if not recorded.name:
            record(item, tr("自訂（未儲存）"))
        elif found is None:
            record(
                item,
                problem=tr(
                    "Primer 組合「{name}」不在清單裡，已用檔案裡的序列當成未儲存的自訂組合",
                    name=recorded.name,
                ),
            )
        elif (found.forward, found.reverse) != (recorded.forward, recorded.reverse):
            record(
                item,
                problem=tr(
                    "Primer 組合「{name}」名稱相同但序列不同，已用檔案裡的序列當成未儲存的自訂組合",
                    name=recorded.name,
                ),
            )
        else:
            chosen = found
            record(item, chosen.name)
        self.config.primer_set = chosen
        self._remembered_primer = chosen.name
        self._missing_primer = ""

    def _apply_tools(self, settings: RunSettings, record: Callable[..., None]) -> None:
        item = tr("工具路徑")
        applied: dict[str, str] = {}
        for name, path in settings.tools.items():
            if name not in self.settings_profile.tools:
                record(item, problem=tr("不認得的工具 {name}，沒有套用", name=name))
            elif not Path(path).is_file():
                record(
                    item,
                    problem=tr("工具 {name} 的路徑不存在：{path}，沒有套用", name=name, path=path),
                )
            else:
                applied[name] = path
        self.tool_overrides = applied
        if applied or not settings.tools:
            record(
                item, tr("手動指定 {count} 個", count=len(applied)) if applied else tr("自動偵測")
            )

    def _apply_ref(self, settings: RunSettings, record: Callable[..., None]) -> None:
        item = tr("中文名對照表")
        current = self.shell.current_ref_path()
        wanted = settings.ref_path
        if wanted is None:
            if current:
                record(
                    item,
                    problem=tr("當時沒有使用對照表，目前仍使用 {name}", name=Path(current).name),
                )
            else:
                record(item, tr("當時沒有使用，目前也沒有"))
        elif current and os.path.normcase(absolute(wanted)) == os.path.normcase(absolute(current)):
            record(item, Path(wanted).name)
        elif Path(wanted).is_file():
            self.shell.use_ref(wanted)
            record(item, tr("改用 {name}", name=Path(wanted).name))
        else:
            record(
                item,
                problem=tr(
                    "對照表不存在：{path}，仍使用 {name}",
                    path=wanted,
                    name=Path(current).name if current else tr("（無）"),
                ),
            )

    def _apply_sample_info(self, settings: RunSettings, record: Callable[..., None]) -> None:
        item = tr("樣本資訊表")
        wanted = settings.sample_info_path
        if wanted is None:
            self.config.sample_info_path = ""
            self._sample_info_note = ""
            record(item, tr("未使用"))
        elif Path(wanted).is_file():
            self.config.sample_info_path = wanted
            self._sample_info_note = ""
            record(item, Path(wanted).name)
        else:
            record(item, problem=tr("樣本資訊表不存在：{path}，沒有套用", path=wanted))
        self._eval_sample_info()

    # --- 樣本資訊表 ---

    def extra_settings_rows(self) -> list[SampleInfoRow]:
        row = SampleInfoRow()
        self.sample_info_row = row
        row.template_clicked.connect(self._make_template)
        row.choose_clicked.connect(self._choose_sample_info)
        row.remove_clicked.connect(lambda: self._use_sample_info(""))
        return [row]

    def _restore_sample_info(self, path: str) -> None:
        """重開程式時還原上次用的表; 檔案不見了就回到未使用並在列上說明 (不默默消失)"""
        if not path:
            return
        if Path(path).is_file():
            self.config.sample_info_path = path
        else:
            logger.warning(tr("上次用的樣本資訊表找不到，回到未使用：{path}", path=path))
            self._sample_info_note = tr("上次用的 {name} 找不到", name=Path(path).name)
        self._eval_sample_info()

    def _eval_sample_info(self) -> None:
        """依目前的樣本名重新檢查樣本資訊表並更新列; 與開始前檢查是同一個 load_sample_info"""
        row = self.sample_info_row
        path = self.config.sample_info_path
        known = self._samples_count is not None
        if not path:
            self._sample_info = None
            row.show_unused(known, self._sample_info_note)
            return
        info = load_sample_info(path, self._sample_names)
        self._sample_info = info
        name = info.filename
        if info.errors:
            row.show_info(name, info.status_text(), FeedbackKind.ERROR, info.errors)
        elif not known:
            row.show_info(name, tr("還沒選好樣本資料夾，沒有對樣本名"), FeedbackKind.MUTED, ())
        elif info.warnings:
            row.show_info(name, info.status_text(), FeedbackKind.WARNING, info.warnings)
        else:
            row.show_info(name, info.status_text(), FeedbackKind.OK, ())

    def settings_problem(self) -> tuple[str, str] | None:
        info = self._sample_info
        if info is None or not info.errors:
            return None
        reason = (
            info.errors[0]
            if len(info.errors) == 1
            else tr("樣本資訊表有 {count} 個問題（見分析設定的「詳細」）", count=len(info.errors))
        )
        return tr("樣本資訊表"), reason

    def _use_sample_info(self, path: str) -> None:
        self.config.sample_info_path = path
        self._sample_info_note = ""
        self._clear_notices()
        self._eval_sample_info()
        self._after_edit()

    def _choose_sample_info(self) -> None:
        current = self.config.sample_info_path
        samples = self.samples_row.path_field
        start = str(Path(current).parent) if current else (samples.path() if samples else "")
        path, _ = QFileDialog.getOpenFileName(
            self,
            tr("選擇樣本資訊表"),
            start,
            f"{tr('樣本資訊表')} (*.xlsx *.csv);;{tr('所有檔案')} (*.*)",
        )
        if path:
            self._use_sample_info(os.path.normpath(path))

    def _make_template(self) -> None:
        """依目前樣本資料夾的樣本寫一張範本, 存好後直接選用"""
        samples = self.samples_row.path_field
        if not self._sample_names or samples is None:
            return
        path, _ = QFileDialog.getSaveFileName(
            self,
            tr("儲存樣本資訊表範本"),
            str(Path(samples.path()) / TEMPLATE_FILENAME),
            f"{tr('Excel 檔案')} (*.xlsx)",
        )
        if not path:
            return
        target = Path(path if path.lower().endswith(".xlsx") else path + ".xlsx")
        try:
            write_template(target, self._sample_names)
        except OSError as error:
            logger.exception(tr("無法寫入樣本資訊表範本：{path}", path=target))
            self.hold_notice(tr("無法寫入範本：{error}", error=error), warning=True)
            return
        self._use_sample_info(os.path.normpath(target))

    def recheck_sample_info(self) -> None:
        """回到程式時重新檢查: 樣本資料夾裡的樣本變了就整個重評, 只有表被改了就只重檢查表"""
        samples = self.samples_row.path_field
        if self._running or not self.config.sample_info_path or samples is None:
            return
        folder = Path(samples.path()) if samples.path() else None
        if folder is not None and folder.is_dir():
            try:
                names = tuple(s.name for s in pair_samples(list_sequence_files(folder)))
            except (SamplePairingError, OSError):
                names = None
            if names is not None and names != self._sample_names:
                self._on_samples_changed()
                return
        before = self._sample_info
        self._eval_sample_info()
        if self._sample_info != before:
            self._after_eval()

    def _on_app_state(self, state: Qt.ApplicationState) -> None:
        if state == Qt.ApplicationState.ApplicationActive:
            self.recheck_sample_info()

    def _show_preflight(self, error: PreflightError) -> None:
        if error.field == "sample_info":
            self._eval_sample_info()  # 檔案在選了之後被改: 列與動作列跟著更新
        super()._show_preflight(error)

    def save_values(self) -> dict[str, str]:
        values = super().save_values()
        if self.config.sample_info_path:
            values["sample_info_path"] = self.config.sample_info_path
        return values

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
