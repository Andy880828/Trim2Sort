"""Sanger 分析頁: BLAST 資料庫資料夾與下拉、ab1 樣本資料夾、輸出資料夾, 與 Sanger 設定 (可取消)

Sanger analysis page. The shared skeleton is in analysis.py (the BLAST database folder and dropdown,
primer sets and the settings dialog work exactly as on the NGS page); this file holds what only
Sanger has: the first-run database folder, ab1 scan feedback, the result file name hint and the
run request.

BLAST 資料庫與 NGS 是同一種 (一般的核酸資料庫加 taxdb), 可以共用同一個資料夾; 不預讀
(理由見 SangerPage 的說明)。
"""

from collections.abc import Callable
from datetime import datetime
from pathlib import Path
from typing import cast

from PySide6.QtWidgets import QWidget

from src.sanger import (
    SANGER_STEPS,
    SangerConfig,
    SangerInputError,
    SangerReport,
    SangerRequest,
    SangerRun,
    choose_output_prefix,
    legacy_database_dir,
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
)
from src.ui.page_base import Shell
from src.ui.settings_dialog import SANGER_PROFILE, SettingsValues, values_from_sanger_config
from src.utils import ui_state
from src.utils.i18n import N_, tr
from src.utils.logger_utils import get_logger

logger = get_logger(__name__)

# 里程碑的標籤: 步驟順序與 SANGER_STEPS 一一對應; 完整名稱取自 SANGER_STEPS
SHORT_LABELS = (N_("讀取 ab1"), N_("修剪"), N_("BLAST"), N_("整理"))


def initial_database_dir() -> tuple[str, str]:
    """還沒選過 BLAST 資料庫資料夾時預先帶入的資料夾與來源說明 (已翻譯); 都沒有回傳 ("", "")

    依序: 1. 5.0 以前 Sanger 的固定位置 (Trim2Sort 資料夾底下的 db-12S、db-CO1): 升級後的電腦照舊用
    同一個資料庫, 最不會讓人意外; 2. NGS 頁記住的資料夾 (同一種 BLAST 資料庫, 很可能就是要用的那個)。
    兩者都只是預先帶入, 欄位下方寫明來源; 使用者改過之後就照 ui_state 記住的。
    """
    legacy = legacy_database_dir()
    if legacy is not None:
        return str(legacy), tr("帶入舊版的位置 {folder}", folder=legacy.name)
    ngs = ui_state.load_state(ui_state.NGS_SECTION, ("database_path",), ())
    if ngs.get("database_path"):
        return ngs["database_path"], tr("帶入 NGS 頁的資料夾")
    return "", ""


class SangerPage(AnalysisPage):
    """Sanger 分析頁

    不沿用 NGS 的資料庫預讀: NGS 在 BLAST 前還有幾分鐘的 A–G 步驟, 預讀和它們同時進行才省得到時間;
    Sanger 開始後幾秒就進入 BLAST, 沒有可以重疊的時間, 預讀只會和 blastn 搶同一顆硬碟。
    """

    mode_key = "sanger"
    results_kind = "sanger"
    help_samples = "sanger-samples"
    help_settings = "sanger-settings"
    help_flow = "sanger-flow"
    settings_profile = SANGER_PROFILE

    def __init__(self, shell: Shell, parent: QWidget | None = None) -> None:
        self.config = SangerConfig()
        self._database_source = ""  # 預先帶入的資料夾的來源說明; 使用者改了資料夾就清掉
        super().__init__(shell, parent)
        self.finish_init()
        saved = self.restore_state(ui_state.SANGER_FOLDER_KEYS, ui_state.SANGER_TEXT_KEYS)
        self._restore_primer(saved.get("primer_set", ""))
        database_dir = saved.get("database_path", "")
        if not database_dir:
            database_dir, self._database_source = initial_database_dir()
            if database_dir:
                logger.info(
                    tr(
                        "Sanger 的 BLAST 資料庫資料夾預先帶入 {path}（{source}）",
                        path=database_dir,
                        source=self._database_source,
                    )
                )
        if saved or database_dir:
            self.fill(
                samples=saved.get("samples_path"),
                outputs=saved.get("outputs_path"),
                database_dir=database_dir,
                database=saved.get("database_selector", ""),
            )

    def mode_title(self) -> str:
        return tr("Sanger 分析")

    def step_definitions(self) -> list[StepInfo]:
        return [
            StepInfo(str(i), tr(short), tr(name))
            for i, (short, name) in enumerate(zip(SHORT_LABELS, SANGER_STEPS, strict=True), start=1)
        ]

    # --- BLAST 資料庫 ---

    def database_source_note(self) -> str:
        return self._database_source

    def on_database_changed(self) -> None:
        self._database_source = ""  # 使用者自己選了: 不再是預先帶入的
        super().on_database_changed()

    # --- 樣本與輸出 ---

    def samples_hint(self) -> str:
        return tr(".ab1 檔")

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

    # --- 設定 ---

    def primer_config(self) -> SangerConfig:
        return self.config

    def settings_values(self) -> SettingsValues:
        return values_from_sanger_config(self.config, self.tool_overrides)

    def apply_config(self, values: SettingsValues) -> None:
        self.config.quality_cutoff = values.quality_threshold

    def summary_text(self) -> str:
        return self.mark_modified(
            tr(
                "Primer：{name} · 品質修剪 Q{cutoff}",
                name=self.primer_summary(),
                cutoff=self.config.quality_cutoff,
            )
        )

    # --- 開始 ---

    def prepare_run(self) -> object:
        database_dir = self.database_row.path_field
        samples, outputs = self.samples_row.path_field, self.outputs_row.path_field
        assert database_dir is not None and samples is not None and outputs is not None
        request = SangerRequest(
            database_dir=Path(database_dir.path()),
            database_selector=self.db_combo.currentText(),
            samples_dir=Path(samples.path()),
            outputs_dir=Path(outputs.path()),
            config=self.config,
            tool_overrides=dict(self.tool_overrides),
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
            (tr("BLAST 資料庫"), self.db_combo.currentText()),
            (tr("樣本"), tr("{name} · {count} 個", name=sample_name, count=count)),
            (tr("輸出"), self._output_name()),
            (tr("參數"), self.summary_text()),
        ]
        short = " · ".join(
            [self.db_combo.currentText(), sample_name, self._output_name(), self.summary_text()]
        )
        return items, short
