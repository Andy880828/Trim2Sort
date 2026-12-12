"""Sanger 分析頁: 資料庫下拉、ab1 樣本資料夾、輸出資料夾 (可取消)

Sanger analysis page. The shared skeleton is in analysis.py; this file holds what only Sanger has:
the database combo, ab1 scan feedback, the result file name hint and the run request.
"""

from collections.abc import Callable
from datetime import datetime
from pathlib import Path
from typing import cast

from PySide6.QtWidgets import QComboBox, QWidget

from src.sanger import (
    SANGER_DATABASES,
    SANGER_QUALITY_CUTOFF,
    SANGER_STEPS,
    SangerInputError,
    SangerReport,
    SangerRequest,
    SangerRun,
    choose_output_prefix,
    list_ab1_files,
    prepare_sanger_run,
    sanger_sample_id,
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
from src.ui.tokens import ANALYSIS_SIZE
from src.ui.widgets import set_prop
from src.utils import ui_state
from src.utils.i18n import tr

STEP_TIP_FORMAT = "{number} {name}"  # 色塊 tooltip (純格式字串, 不經 tr())


class SangerPage(AnalysisPage):
    """Sanger 分析頁"""

    mode_key = "sanger"
    results_kind = "sanger"

    def __init__(self, shell: Shell, parent: QWidget | None = None) -> None:
        super().__init__(shell, parent)
        self.finish_init()
        saved = self.restore_state(ui_state.SANGER_FOLDER_KEYS, ui_state.SANGER_TEXT_KEYS)
        if saved:
            self.fill(
                samples=saved.get("samples_path"),
                outputs=saved.get("outputs_path"),
                database=saved.get("database", ""),
            )

    def mode_title(self) -> str:
        return "Sanger"

    def page_title(self) -> str:
        return tr("Sanger 分析")

    def step_definitions(self) -> list[tuple[str, str]]:
        return [
            (str(i), STEP_TIP_FORMAT.format(number=i, name=tr(name)))
            for i, name in enumerate(SANGER_STEPS, start=1)
        ]

    # --- 資料庫列 ---

    def build_database_row(self) -> StepRow:
        row = StepRow(1, tr("資料庫"), tr("Sanger 序列比對用的資料庫"), with_path=False)
        self.db_combo = QComboBox()
        self.db_combo.setFixedWidth(ANALYSIS_SIZE["combo_w"])
        self.db_combo.addItems(list(SANGER_DATABASES))
        self.db_combo.setPlaceholderText(tr("請選擇資料庫"))
        self.db_combo.setCurrentIndex(-1)
        self.db_combo.currentIndexChanged.connect(lambda _i: self.on_database_changed())
        row.add_extra(self.db_combo, mark_error=True)
        return row

    def fill_database(self, database_dir: str, database: str) -> None:
        index = self.db_combo.findText(database) if database else -1
        self.db_combo.blockSignals(True)
        self.db_combo.setCurrentIndex(index)
        self.db_combo.blockSignals(False)

    def eval_database(self) -> None:
        self._database_ready = self.db_combo.currentIndex() >= 0
        self._database_reason = ""
        set_prop(self.db_combo, "error", False)
        self.database_row.set_feedback(NO_FEEDBACK)

    # --- 樣本與輸出 ---

    def scan_samples(self, folder: Path) -> SampleScan:
        try:
            files = list_ab1_files(folder)
        except SangerInputError as error:
            if not any(folder.glob("*.ab1")):
                text = tr("資料夾內沒有 .ab1 檔")
                return SampleScan(None, Feedback(FeedbackKind.ERROR, text), text)
            # 其餘情況是樣本編號重複: list_ab1_files 的訊息第一行是說明, 之後每行一個編號
            ids = [line for line in str(error).splitlines()[1:] if line.strip()]
            text = tr("{count} 個樣本編號重複", count=len(ids))
            return SampleScan(
                None,
                Feedback(
                    FeedbackKind.ERROR,
                    text,
                    tuple((i,) for i in ids),
                    toggle_text=tr("查看全部"),
                ),
                text,
            )
        except OSError as error:
            text = tr("無法讀取樣本資料夾: {error}", error=error)
            return SampleScan(None, Feedback(FeedbackKind.ERROR, text), tr("無法讀取樣本資料夾"))
        rows = tuple((sanger_sample_id(f), f.name) for f in files)
        return SampleScan(
            len(files),
            Feedback(
                FeedbackKind.OK,
                tr("找到 {count} 個 ab1 檔", count=len(files)),
                rows,
                (tr("樣本"), tr("檔案")),
            ),
        )

    def outputs_note(self, folder: Path, sample_count: int | None) -> Feedback:
        if sample_count is None:
            return NO_FEEDBACK
        prefix = choose_output_prefix(folder, sample_count, datetime.now()).name
        return Feedback(FeedbackKind.MUTED, tr("結果檔名為 {prefix}.xlsx", prefix=prefix))

    # --- 記住的欄位 ---

    def save_values(self) -> dict[str, str]:
        values: dict[str, str] = {}
        for key, row in (("samples_path", self.samples_row), ("outputs_path", self.outputs_row)):
            path = row.path_field.path() if row.path_field else ""
            if path and Path(path).is_dir():
                values[key] = path
        if self._database_ready:
            values["database"] = self.db_combo.currentText()
        return values

    def refresh_summary(self) -> None:
        database = SANGER_DATABASES.get(self.db_combo.currentText())
        if database is None:
            text = tr("品質修剪 {cutoff}", cutoff=SANGER_QUALITY_CUTOFF)
        else:
            text = tr(
                "Primer: {file} · 品質修剪 {cutoff}",
                file=database.primer_file,
                cutoff=SANGER_QUALITY_CUTOFF,
            )
        self.summary_label.setText(text)

    # --- 開始 ---

    def prepare_run(self) -> object:
        samples, outputs = self.samples_row.path_field, self.outputs_row.path_field
        assert samples is not None and outputs is not None
        request = SangerRequest(
            database_key=self.db_combo.currentText(),
            samples_dir=Path(samples.path()),
            outputs_dir=Path(outputs.path()),
            ref_path=self.shell.current_ref_path(),
        )
        return prepare_sanger_run(request)

    def run_sample_count(self, run: object) -> int:
        return cast("SangerRun", run).sample_count

    def run_work(self, run: object) -> Callable[..., object]:
        return cast("SangerRun", run).run

    def deliver_report(self, report: object) -> None:
        assert isinstance(report, SangerReport)
        self.results.show_sanger_report(report)
