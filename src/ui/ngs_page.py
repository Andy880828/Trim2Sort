"""NGS 分析頁: 資料庫 (資料夾 + 下拉)、樣本資料夾、輸出資料夾, 與 NGS 設定

NGS analysis page. The shared skeleton is in analysis.py; this file holds what only NGS has:
database scan, sample pairing feedback, previous-output warning, settings and the run request.
"""

from collections.abc import Callable
from pathlib import Path
from typing import cast

from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import QComboBox, QWidget

from src.ngs import (
    NGS_STEPS,
    NGS_TOOLS,
    AnalysisReport,
    NGSConfig,
    NGSRequest,
    NGSRun,
    SamplePairingError,
    find_previous_outputs,
    has_taxdb,
    list_sequence_files,
    pair_samples,
    prepare_ngs_run,
    scan_databases,
)
from src.ui.analysis import (
    NO_FEEDBACK,
    AnalysisPage,
    Feedback,
    FeedbackKind,
    SampleScan,
    StepRow,
)
from src.ui.page_base import Shell
from src.ui.settings_dialog import (
    PRIMER_MIFISH,
    SettingsDialog,
    SettingsValues,
    default_values,
    values_from_config,
)
from src.ui.tokens import ANALYSIS_SIZE
from src.ui.widgets import label, secondary_button, set_prop
from src.utils import ui_state
from src.utils.i18n import tr
from src.utils.tools import find_tool

STEP_TIP_FORMAT = "{letter} {label} → {folder}"  # 色塊 tooltip
SUMMARY_FORMAT = "{primer} · Q{quality} · ≥{length} bp"  # 標題列的設定摘要


class NgsPage(AnalysisPage):
    """NGS 分析頁"""

    mode_key = "ngs"
    results_kind = "ngs"

    def __init__(self, shell: Shell, parent: QWidget | None = None) -> None:
        super().__init__(shell, parent)
        self.config = NGSConfig()
        self.tool_overrides: dict[str, str] = {}
        self._auto_tools: dict[str, str] | None = None
        self.settings_button = secondary_button(tr("設定"), "sliders", tooltip="Ctrl+,")
        self.settings_button.clicked.connect(self.open_settings)
        self.header_layout.addWidget(self.settings_button)
        shortcut = QShortcut(QKeySequence("Ctrl+,"), self)
        shortcut.activated.connect(self._settings_shortcut)
        self._settings_shortcut_obj = shortcut
        self.finish_init()
        saved = self.restore_state(ui_state.NGS_FOLDER_KEYS, ui_state.NGS_TEXT_KEYS)
        if saved:
            self.fill(
                samples=saved.get("samples_path"),
                outputs=saved.get("outputs_path"),
                database_dir=saved.get("database_path", ""),
                database=saved.get("database_selector", ""),
            )

    # --- 基本資訊 ---

    def mode_title(self) -> str:
        return "NGS"

    def page_title(self) -> str:
        return tr("NGS 分析")

    def step_definitions(self) -> list[tuple[str, str]]:
        return [
            (
                step.letter,
                # 純格式字串 (不是給人讀的句子) 不經 tr(); 步驟名稱本身有翻譯
                STEP_TIP_FORMAT.format(
                    letter=step.letter, label=tr(step.label), folder=step.folder
                ),
            )
            for step in NGS_STEPS
        ]

    # --- 資料庫列 ---

    def build_database_row(self) -> StepRow:
        row = StepRow(1, tr("資料庫"), tr("BLAST 資料庫所在的資料夾, 路徑不可有中文"))
        assert row.path_field is not None
        # 下方小標也叫「資料庫」, 這裡講清楚放的是資料夾
        row.path_field.setPlaceholderText(tr("資料庫所在的資料夾"))
        self._preferred_selector = ""
        self.db_combo = QComboBox()
        self.db_combo.setFixedWidth(ANALYSIS_SIZE["combo_w"])
        self.db_combo.setPlaceholderText(tr("尚未選擇"))
        self.db_combo.setCurrentIndex(-1)
        self.db_combo.setEnabled(False)
        self.db_combo.setToolTip(tr("先選擇資料庫資料夾"))
        self.db_combo.currentIndexChanged.connect(self._on_database_selected)
        caption = label(tr("資料庫"), "muted")
        caption.setFixedWidth(ANALYSIS_SIZE["combo_label_w"])
        row.add_extra_row(caption, self.db_combo)
        row.committed.connect(lambda _text: self.on_database_changed())
        row.browse_clicked.connect(self._browse_database)
        return row

    def _browse_database(self) -> None:
        chosen = self.database_row.browse_folder(tr("選擇資料庫資料夾"))
        if chosen and self.database_row.path_field:
            self.database_row.path_field.set_path(chosen)
            self.on_database_changed()

    def _on_database_selected(self) -> None:
        self._clear_notices()
        self._database_ready = self.db_combo.isEnabled() and self.db_combo.currentIndex() >= 0
        self._after_edit()

    def fill_database(self, database_dir: str, database: str) -> None:
        if self.database_row.path_field is not None and database_dir:
            self.database_row.path_field.set_path(database_dir)
        self._preferred_selector = database

    def eval_database(self) -> None:
        field_ = self.database_row.path_field
        assert field_ is not None
        text = field_.path()
        combo = self.db_combo
        wanted = self._preferred_selector or (combo.currentText() if combo.isEnabled() else "")
        self._preferred_selector = ""
        self._database_ready, self._database_reason = False, ""
        feedback = NO_FEEDBACK
        mark_field = True
        names: list[str] = []
        if text and not Path(text).is_dir():
            self._database_reason = tr("資料夾不存在, 請重新選擇")
            feedback = Feedback(FeedbackKind.ERROR, self._database_reason)
        elif text:
            try:
                names = sorted(scan_databases(Path(text)))
            except OSError as error:
                self._database_reason = tr("無法讀取資料夾: {error}", error=error)
                feedback = Feedback(FeedbackKind.ERROR, self._database_reason)
            else:
                if not names:
                    feedback = Feedback(FeedbackKind.ERROR, tr("這個資料夾裡沒有 .nal / .ndb"))
                    mark_field = False
                elif not has_taxdb(Path(text)):
                    feedback = Feedback(
                        FeedbackKind.WARNING,
                        tr("找不到 taxdb.btd / taxdb.bti, 結果的學名會是 N/A"),
                    )
        combo.blockSignals(True)
        combo.clear()
        combo.addItems(names)
        if names:
            combo.setCurrentIndex(names.index(wanted) if wanted in names else 0)
        else:
            combo.setCurrentIndex(-1)
        combo.setEnabled(bool(names))
        combo.blockSignals(False)
        combo.setToolTip("" if names else tr("先選擇資料庫資料夾"))
        set_prop(combo, "error", bool(text) and not names and not self._database_reason)
        self._database_ready = bool(names)
        self.database_row.set_feedback(feedback, mark_field=mark_field)

    def missing_database(self) -> bool:
        return not self._database_ready

    # --- 樣本與輸出 ---

    def scan_samples(self, folder: Path) -> SampleScan:
        try:
            samples = pair_samples(list_sequence_files(folder))
        except SamplePairingError as error:
            problems = error.problems
            text = problems[0]
            if len(problems) > 1:
                text += tr(", 另有 {extra} 個問題", extra=len(problems) - 1)
            return SampleScan(
                None,
                Feedback(
                    FeedbackKind.ERROR,
                    text,
                    tuple((problem,) for problem in problems),
                    toggle_text=tr("查看全部"),
                ),
                tr("樣本檔案無法配對"),
            )
        except OSError as error:
            text = tr("無法讀取樣本資料夾: {error}", error=error)
            return SampleScan(None, Feedback(FeedbackKind.ERROR, text), tr("無法讀取樣本資料夾"))
        rows = tuple((s.name, s.r1.name, s.r2.name) for s in samples)
        return SampleScan(
            len(samples),
            Feedback(
                FeedbackKind.OK,
                tr("找到 {count} 個樣本", count=len(samples)),
                rows,
                (tr("樣本"), "R1", "R2"),
            ),
        )

    def outputs_note(self, folder: Path, sample_count: int | None) -> Feedback:
        try:
            if find_previous_outputs(folder):
                return Feedback(FeedbackKind.WARNING, tr("已有上次的結果, 開始分析時會清除"))
            if not any(folder.iterdir()):
                return Feedback(FeedbackKind.MUTED, tr("資料夾是空的"))
        except OSError as error:
            return Feedback(FeedbackKind.ERROR, tr("無法讀取資料夾: {error}", error=error))
        return NO_FEEDBACK

    # --- 記住的欄位 ---

    def save_values(self) -> dict[str, str]:
        values: dict[str, str] = {}
        for key, row in (
            ("database_path", self.database_row),
            ("samples_path", self.samples_row),
            ("outputs_path", self.outputs_row),
        ):
            path = row.path_field.path() if row.path_field else ""
            if path and Path(path).is_dir():
                values[key] = path
        if self._database_ready:
            values["database_selector"] = self.db_combo.currentText()
        return values

    # --- 設定 ---

    def settings_modified(self) -> bool:
        """設定是否和預設不同 (Primer、門檻或手動指定的工具)"""
        return values_from_config(self.config, self.tool_overrides) != default_values() or bool(
            self.tool_overrides
        )

    def refresh_summary(self) -> None:
        primer = "MiFish-U" if self.config.primer_mode == PRIMER_MIFISH else tr("自訂")
        text = SUMMARY_FORMAT.format(
            primer=primer,
            quality=self.config.quality_threshold,
            length=self.config.length_threshold,
        )
        if self.settings_modified():
            text = tr("{summary} · 已修改", summary=text)
        self.summary_label.setText(text)

    def auto_tools(self) -> dict[str, str]:
        """自動偵測的工具路徑 (第一次開設定時才偵測); 找不到的為空字串"""
        if self._auto_tools is None:
            self._auto_tools = {
                name: str(path) if (path := find_tool(name)) else "" for name in NGS_TOOLS
            }
        return self._auto_tools

    def _settings_shortcut(self) -> None:
        if self.settings_button.isEnabled() and self.isVisible():
            self.open_settings()

    def make_settings_dialog(self) -> SettingsDialog:
        return SettingsDialog(
            values_from_config(self.config, self.tool_overrides), self.auto_tools(), self
        )

    def open_settings(self) -> None:
        """開設定對話框; 確定後套用到這次執行 (不記住)"""
        if self._running:
            return
        dialog = self.make_settings_dialog()
        if dialog.exec() != SettingsDialog.DialogCode.Accepted:
            return
        self.apply_settings(dialog.values())

    def apply_settings(self, values: SettingsValues) -> None:
        self.config.primer_mode = values.primer_mode
        self.config.forward_primer = values.forward_primer
        self.config.reverse_primer = values.reverse_primer
        self.config.quality_threshold = values.quality_threshold
        self.config.length_threshold = values.length_threshold
        self.tool_overrides = dict(values.tool_overrides)
        self._clear_notices()
        self.refresh_summary()
        self._refresh_action()

    def on_running_ui(self, running: bool) -> None:
        self.settings_button.setEnabled(not running)
        self.settings_button.setToolTip(tr("分析進行中") if running else "Ctrl+,")

    def extra_tab_widgets(self) -> list[QWidget]:
        return [self.settings_button]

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

    def deliver_report(self, report: object) -> None:
        assert isinstance(report, AnalysisReport)
        self.results.show_ngs_report(report)
