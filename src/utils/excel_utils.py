"""Excel 相關工具函式

Excel-related utility functions.
"""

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


def load_ref_table(ref_path: str | Path | None) -> tuple[pd.DataFrame | None, list[str]]:
    """讀取中文名對照表 (ref), NGS 與 Sanger 共用

    Load the Chinese-name reference table shared by the NGS and Sanger workflows.

    讀不到時不丟例外: 分析結果本身不需要 ref, 只是少了含中文名的版本,
    所以回傳 None 並附上要告知使用者的說明, 由呼叫端放進結束時的總結。

    Args:
        ref_path (str | Path | None): ref 檔路徑, 空值表示未設定 / Reference file path.

    Returns:
        tuple[pd.DataFrame | None, list[str]]: (對照表或 None, 要告知使用者的說明)
    """
    if not ref_path:
        return None, [tr("沒有設定中文名對照表 (ref), 這次不會產生含中文名的版本")]
    try:
        ref = pd.read_excel(ref_path, engine="openpyxl")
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
    return ref, notes
