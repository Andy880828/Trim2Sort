"""Excel 相關工具函式

Excel-related utility functions.
"""

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import pandas as pd

from src.utils.i18n import tr
from src.utils.logger_utils import get_logger

logger = get_logger(__name__)

# 結果表 Stat 欄位的值與對應底色的唯一決定點 (分析流程與 Excel 樣式都從這裡取)
STAT_DUPE = "*DUPE*"  # 同一條 ZOTU 的其他比對結果
STAT_FILTERED = "*FILTERED*"  # Identity 未達門檻
STAT_NO_HIT = "*NO HIT*"  # 有讀數但 BLAST 沒有任何比對結果
STAT_COLORS = {
    STAT_DUPE: "#00c2c7",
    STAT_FILTERED: "#94F7B2",
    STAT_NO_HIT: "#D9D9D9",
}


def highlight_row(row: pd.Series) -> list[str]:
    """根據狀態欄位標記該列的背景顏色

    Highlight row background color based on Stat column.

    Args:
        row (pd.Series): DataFrame 的一列資料 / A row of DataFrame.

    Returns:
        list[str]: CSS 樣式列表 / List of CSS styles.
    """
    color = STAT_COLORS.get(row.get("Stat", ""), "transparent")
    return [f"background-color: {color}"] * len(row)


# 對照表超過這麼多天沒有重新產生就提醒使用者。
# 依據: 主要來源 (臺灣物種名錄 TaiCOL) 大約一年發布一版; 物種的學名、歸屬的科與中文名會隨分類修訂而改變,
# BLAST 資料庫用的是 NCBI 當下的名稱, 對照表太舊時會越來越多物種對不到。
REF_STALE_AFTER_DAYS = 365

# 對照表 ref 工作表的欄位 (順序與 scripts/update_ref.py 產生的一致); 建立補充表時用
REF_COLUMNS = (
    "Family",
    "Family_cn",
    "Scientific_name",
    "Scientific_name_cn",
    "Valid_name",
    "Habitat",
    "Distribution",
)


@dataclass(frozen=True)
class Reference:
    """中文名對照表 (ref) 的內容, NGS 與 Sanger 共用

    The Chinese-name reference table shared by the NGS and Sanger workflows.

    species: 第一個工作表, 以 Scientific_name 對照中文名、科名等。
    genera: `genus` 工作表 (Genus / Family / Family_cn); 舊格式的對照表沒有這一張。
    generated_at: `about` 工作表記錄的產生時間; 舊格式沒有, 為 None (代表「不知道」, 不是「很新」)。
    supplement_rows: 套用了幾筆使用者補充表的資料 (沒有補充表時為 0)。
    """

    path: Path
    species: pd.DataFrame
    genera: pd.DataFrame | None
    generated_at: datetime | None
    supplement_rows: int = 0

    def info_notes(self, today: datetime | None = None) -> list[str]:
        """放進分析總結的提醒 (不是警告): 補充表套用筆數、對照表是否該更新"""
        notes: list[str] = []
        if self.supplement_rows:
            notes.append(tr("補充表套用 {count} 筆", count=self.supplement_rows))
        stale = self.staleness_note(today)
        if stale:
            notes.append(stale)
        return notes

    def annotate(self, table: pd.DataFrame) -> pd.DataFrame:
        """把對照表的欄位併到結果表 (以 Scientific_name 對照)

        Add the reference columns to a result table.

        對照表以臺灣的魚為主, 資料庫裡其他地區的魚多半查不到。物種查不到時改用學名的第一個字 (屬名)
        到 genus 表補上科與科中文名: 至少讓使用者知道是哪一類的魚。這種列的物種中文名仍是空白,
        不會把別種的中文名套上去。
        """
        merged = table.merge(self.species, how="left", on="Scientific_name")
        if self.genera is None or "Family" not in merged.columns:
            return merged
        missing = merged["Family"].isna() & merged["Scientific_name"].notna()
        if not missing.any():
            return merged
        genus = merged.loc[missing, "Scientific_name"].astype(str).str.split().str[0]
        lookup = self.genera.drop_duplicates(subset=["Genus"]).set_index("Genus")
        for column in ("Family", "Family_cn"):
            if column in lookup.columns and column in merged.columns:
                merged.loc[missing, column] = genus.map(lookup[column])
        return merged

    def staleness_note(self, today: datetime | None = None) -> str | None:
        """對照表需要提醒使用者更新時的說明; 不需要提醒時回傳 None

        Explain why the table may be out of date, or None when no reminder is needed.
        """
        if self.generated_at is None:
            return tr("中文名對照表沒有產生日期 (舊格式), 無法判斷是否過期")
        age = ((today or datetime.now()) - self.generated_at).days
        if age <= REF_STALE_AFTER_DAYS:
            return None
        return tr(
            "中文名對照表產生於 {date}, 已 {days} 天未更新; 更新方式見使用說明",
            date=self.generated_at.strftime("%Y-%m-%d"),
            days=age,
        )


def apply_supplement(
    species: pd.DataFrame, supplement_path: Path
) -> tuple[pd.DataFrame, int, list[str]]:
    """把使用者的補充表疊到內建的對照表上, 回傳 (結果, 套用筆數, 警告)

    Overlay the user's supplement on the built-in table.

    內建的表會被更新腳本重建, 使用者自己的修改放在補充表才不會被洗掉:
    - 以 Scientific_name 對照; 補充表有填的格子蓋過內建的值, 留空的格子沿用內建的值。
    - 內建沒有的學名整列加入。
    - 補充表讀不到或格式不對時不套用, 並回報警告 (使用者以為自己的修改有生效, 不能默默略過)。
    """
    try:
        extra = pd.read_excel(supplement_path, engine="openpyxl", dtype=str)
    except Exception as e:
        logger.exception(tr("讀取補充表失敗: {path}", path=supplement_path))
        return (
            species,
            0,
            [tr("補充表讀取失敗, 這次沒有套用: {path} ({error})", path=supplement_path, error=e)],
        )
    if "Scientific_name" not in extra.columns:
        return (
            species,
            0,
            [tr("補充表沒有 Scientific_name 欄位, 這次沒有套用: {path}", path=supplement_path)],
        )

    warnings_: list[str] = []
    extra = extra.apply(lambda column: column.str.strip())
    extra = extra[extra["Scientific_name"].notna() & (extra["Scientific_name"] != "")]
    duplicated = int(extra["Scientific_name"].duplicated().sum())
    if duplicated:
        extra = extra.drop_duplicates(subset=["Scientific_name"], keep="first")
        warnings_.append(
            tr("補充表有 {count} 筆重複的 Scientific_name, 只採用各自的第一筆", count=duplicated)
        )
    unknown = [column for column in extra.columns if column not in species.columns]
    if unknown:
        warnings_.append(
            tr("補充表有對照表沒有的欄位, 已略過: {columns}", columns=", ".join(unknown))
        )
        extra = extra.drop(columns=unknown)
    if extra.empty:
        return species, 0, warnings_

    merged = species.set_index("Scientific_name")
    overlay = extra.set_index("Scientific_name")
    new_names = overlay.index.difference(merged.index)
    merged = merged.reindex(merged.index.append(new_names))
    for column in overlay.columns:
        values = overlay[column].replace("", pd.NA).dropna()
        merged[column] = merged[column].astype(object)
        merged.loc[values.index, column] = values
    return merged.reset_index(), len(overlay), warnings_


def _read_generated_at(sheets: dict[str, pd.DataFrame]) -> datetime | None:
    """從 about 工作表讀出產生時間; 沒有這張表或格式不對時回傳 None"""
    about = sheets.get("about")
    if about is None or not {"key", "value"} <= set(about.columns):
        return None
    values = about.loc[about["key"] == "generated_at", "value"]
    if values.empty:
        return None
    try:
        return datetime.fromisoformat(str(values.iloc[0])).replace(tzinfo=None)
    except ValueError:
        logger.warning(tr("中文名對照表的產生日期無法辨識: {value}", value=values.iloc[0]))
        return None


def load_reference(
    ref_path: str | Path | None, supplement_path: Path | None = None
) -> tuple[Reference | None, list[str]]:
    """讀取中文名對照表 (ref), NGS 與 Sanger 共用

    Load the Chinese-name reference table shared by the NGS and Sanger workflows.

    讀不到時不丟例外: 分析結果本身不需要 ref, 只是少了含中文名的版本,
    所以回傳 None 並附上要告知使用者的說明, 由呼叫端放進結束時的總結。

    Args:
        ref_path (str | Path | None): ref 檔路徑, 空值表示未設定 / Reference file path.
        supplement_path (Path | None): 使用者的補充表; None 或檔案不存在時不套用 / User supplement.

    Returns:
        tuple[Reference | None, list[str]]: (對照表或 None, 要告知使用者的說明)
    """
    if not ref_path:
        return None, [tr("沒有設定中文名對照表 (ref), 這次不會產生含中文名的版本")]
    try:
        sheets = pd.read_excel(ref_path, engine="openpyxl", sheet_name=None)
        ref = next(iter(sheets.values()))
    except Exception as e:
        logger.exception(tr("讀取中文名對照表失敗: {path}", path=ref_path))
        return None, [
            tr(
                "中文名對照表讀取失敗, 這次不會產生含中文名的版本: {path} ({error})",
                path=ref_path,
                error=e,
            )
        ]
    if "Scientific_name" not in ref.columns:
        return None, [
            tr(
                "中文名對照表沒有 Scientific_name 欄位, 這次不會產生含中文名的版本: {path}",
                path=ref_path,
            )
        ]

    notes: list[str] = []
    ref["Scientific_name"] = ref["Scientific_name"].astype(str)
    duplicated = int(ref["Scientific_name"].duplicated().sum())
    if duplicated:
        # 重複的學名會讓合併後同一列結果出現多次, 讀數看起來被重複計算
        ref = ref.drop_duplicates(subset=["Scientific_name"], keep="first")
        notes.append(
            tr(
                "中文名對照表有 {count} 筆重複的 Scientific_name, 只採用各自的第一筆",
                count=duplicated,
            )
        )
    genera = sheets.get("genus")
    if genera is not None and not {"Genus", "Family", "Family_cn"} <= set(genera.columns):
        notes.append(tr("中文名對照表的 genus 工作表欄位不完整, 這次不使用屬對科的對照"))
        genera = None
    supplement_rows = 0
    if supplement_path is not None and supplement_path.is_file():
        ref, supplement_rows, supplement_warnings = apply_supplement(ref, supplement_path)
        notes.extend(supplement_warnings)
    reference = Reference(
        path=Path(ref_path),
        species=ref,
        genera=genera,
        generated_at=_read_generated_at(sheets),
        supplement_rows=supplement_rows,
    )
    return reference, notes


def read_reference_date(ref_path: str | Path) -> datetime | None:
    """只讀對照表 about 工作表的 generated_at; 讀不到或沒有時回傳 None (代表「不知道」)"""
    try:
        about = pd.read_excel(ref_path, engine="openpyxl", sheet_name="about")
    except Exception as e:
        logger.warning(tr("讀不到對照表的產生日期: {path} ({error})", path=ref_path, error=e))
        return None
    return _read_generated_at({"about": about})


def ensure_supplement_file(path: Path) -> bool:
    """補充表不存在就建立只有欄名的空表並回傳 True; 已存在回傳 False

    Raises:
        OSError: 建立失敗 / Cannot create the file.
    """
    if path.exists():
        return False
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        pd.DataFrame(columns=pd.Index(REF_COLUMNS)).to_excel(path, engine="openpyxl", index=False)
    except OSError:
        raise
    except Exception as e:
        raise OSError(tr("無法建立補充表 {path}: {error}", path=path, error=e)) from e
    return True
