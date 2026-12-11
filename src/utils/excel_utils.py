"""Excel 相關工具函式

Excel-related utility functions.
"""

import pandas as pd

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
