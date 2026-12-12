"""序列處理相關工具函式

Sequence processing utility functions.
"""

from src.utils.i18n import tr

# IUPAC 核苷酸代碼的互補對照 (含簡併鹼基; Primer 常用 R / Y / N 等)
_COMPLEMENT = str.maketrans("ACGTURYSWKMBDHVN", "TGCAAYRSWMKVHDBN")
IUPAC_BASES = frozenset("ACGTURYSWKMBDHVN")


def reverse_complement(seq: str) -> str:
    """計算反向互補序列 (支援 IUPAC 簡併鹼基)

    Calculate the reverse complement of a DNA sequence (IUPAC degenerate bases supported).

    原本只認得 A / C / G / T, 其他字元原樣保留: 含簡併鹼基 (例如 R、Y) 的自訂 Primer 會得到錯的
    反向互補, 修剪時找不到 Primer, 該樣本的 read 會被當成「沒有 Primer」全部丟棄。

    Args:
        seq (str): DNA 序列 / DNA sequence.

    Returns:
        str: 反向互補序列 (大寫) / Reverse complement sequence (upper case).

    Raises:
        ValueError: 序列含有不是 IUPAC 核苷酸代碼的字元 / Non-IUPAC characters.
    """
    upper = seq.upper()
    invalid = sorted(set(upper) - IUPAC_BASES)
    if invalid:
        raise ValueError(
            tr("序列含有無法辨識的字元 {chars!r}: {seq}", chars="".join(invalid), seq=seq)
        )
    return upper.translate(_COMPLEMENT)[::-1]
