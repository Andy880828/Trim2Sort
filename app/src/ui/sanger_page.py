"""Sanger 分析頁: 資料庫下拉、ab1 樣本資料夾、輸出資料夾 (可取消)

Sanger analysis page. The shared skeleton is in analysis.py; this file holds what only Sanger has:
the database dropdown, ab1 scan feedback, the result file name hint and the run request.
"""

from collections.abc import Callable
from datetime import datetime
from pathlib import Path
from typing import cast

from PySide6.QtWidgets import QWidget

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
    StepInfo,
    StepRow,
)
from src.ui.page_base import Shell
from src.utils import ui_state
from src.utils.i18n import N_, tr

# 里程碑的標籤: 步驟順序與 SANGER_STEPS 一一對應; 完整名稱取自 SANGER_STEPS
SHORT_LABELS = (N_("讀取 ab1"), N_("修剪"), N_("BLAST"), N_("整理"))


class SangerPage(AnalysisPage):
    """Sanger 分析頁"""

    mode_key = "sanger"
    results_kind = "sanger"
    help_samples = "sanger-samples"
    help_settings = "sanger-settings"
    help_flow = "sanger-flow"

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
        return tr("Sanger 分析")

    def step_definitions(self) -> list[StepInfo]:
        return [
            StepInfo(str(i), tr(short), tr(name))
            for i, (short, name) in enumerate(zip(SHORT_LABELS, SANGER_STEPS, strict=True), start=1)
        ]

    # --- 資料庫列 ---

    def build_database_row(self) -> StepRow:
        row = StepRow(1, tr("資料庫"), kind="drop", placeholder=tr("尚未選擇"))
        assert row.dropdown is not None
        self.db_combo = row.dropdown
        self.db_combo.set_items(list(SANGER_DATABASES))
        self.db_combo.currentIndexChanged.connect(lambda _i: self.on_database_changed())
        return row

    def fill_database(self, database_dir: str, database: str) -> None:
        names = list(SANGER_DATABASES)
        self.db_combo.blockSignals(True)
        self.db_combo.set_items(names, names.index(database) if database in names else -1)
        self.db_combo.blockSignals(False)

    def eval_database(self) -> None:
        self._database_ready = self.db_combo.currentIndex() >= 0
        self._database_reason = ""
        self.db_combo.set_error(False)
        self.database_row.set_feedback(NO_FEEDBACK)

    # --- 樣本與輸出 ---

    def samples_hint(self) -> str:
        return tr("放 ab1 檔")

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
            text = tr("無法讀取樣本資料夾：{error}", error=error)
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

    def summary_text(self) -> str:
        database = SANGER_DATABASES.get(self.db_combo.currentText())
        return tr(
            "Primer：{name} · 品質修剪 Q{cutoff}",
            name=database.primer_set.name if database is not None else tr("未設定"),
            cutoff=SANGER_QUALITY_CUTOFF,
        )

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

    def deliver_report(self, report: object, elapsed: float) -> None:
        assert isinstance(report, SangerReport)
        self.results.show_sanger_report(report, elapsed)

    def run_summary_items(self) -> tuple[list[tuple[str, str]], str]:
        samples = self.samples_row.path_field
        assert samples is not None
        sample_name = Path(samples.path()).name
        count = cast("SangerRun", self._run).sample_count if self._run is not None else 0
        items = [
            (tr("資料庫"), self.db_combo.currentText()),
            (tr("樣本"), tr("{name} · {count} 個", name=sample_name, count=count)),
            (tr("輸出"), self._output_name()),
            (tr("參數"), self.summary_text()),
        ]
        short = " · ".join(
            [self.db_combo.currentText(), sample_name, self._output_name(), self.summary_text()]
        )
        return items, short
