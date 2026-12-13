"""英文翻譯: 分析報告 (src/report.py 與 ngs.py 的報告掛接點)"""

REPORT: dict[str, str] = {
    # 標題與基本資訊
    "Trim2Sort 分析報告": "Trim2Sort analysis report",
    "分析開始時間": "Analysis started",
    "報告產生時間": "Report generated",
    "{name}（正向 5'-{forward}-3'，反向 5'-{reverse}-3'）": (
        "{name} (forward 5'-{forward}-3', reverse 5'-{reverse}-3')"
    ),
    "程式版本": "Program version",
    "工具版本": "Tool versions",
    # 各樣本摘要
    "各樣本摘要": "Samples",
    "讀數、OTU 數、物種數、讀數最多的物種、NO HIT 的定義與結果頁相同；「—」是沒有算到，不是 0。": (
        "Reads, OTUs, species, top species and NO HIT are defined as on the results page; "
        "“—” means not counted, not 0."
    ),
    "OTU 數": "OTUs",
    "物種數": "Species",
    "讀數最多的物種（前 {count} 個）": "Top species (first {count})",
    "NO HIT 讀數": "NO HIT reads",
    "NO HIT 比例": "NO HIT share",
    "原因：{detail}": "Reason: {detail}",
    # 圖
    "圖一：各樣本的物種組成": "Figure 1. Species composition of each sample",
    "圖二：物種×樣本的有無": "Figure 2. Presence of species by sample",  # noqa: RUF001
    "圖三：物種累積曲線": "Figure 3. Species accumulation curve",
    "其他物種（{count} 個）": "Other species ({count})",
    "虛線框：樣本沒有結果，沒有資料": "Dashed outline: the sample has no result, so no data",
    "讀數為 0": "0 reads",
    "{sample}：{reason}": "{sample}: {reason}",
    "{sample}：{label}，{reads} 讀數（{percent}）": "{sample}: {label}, {reads} reads ({percent})",
    "每條是一個樣本，依讀數比例（%）堆疊；各樣本比例加總最高的前 {top} 個物種各一個顏色，"
    "其餘 {other} 個物種併成「其他物種」；N/A、*FILTERED*、*NO HIT* 用灰階或斜線。"
    "資料來源：summary.xlsx 的「{sheet}」。": (
        "One bar per sample, stacked by share of reads (%). The {top} species with the highest summed "
        "share across samples each have a colour; the other {other} species are combined as "
        "“Other species”. N/A, *FILTERED* and *NO HIT* are shown in grey or hatching. "
        "Source: sheet “{sheet}” of summary.xlsx."
    ),
    "{species}，{sample}：{state}（讀數 {reads}）": "{species}, {sample}: {state} ({reads} reads)",
    "有": "present",
    "沒有": "absent",
    "有（代表列讀數 > 0）": "Present (representative-row reads > 0)",
    "沒有（讀數 0）": "Absent (0 reads)",
    "沒有資料（樣本沒有結果）": "No data (sample has no result)",
    "列是物種（依出現的樣本數、再依總讀數排序），欄是樣本；"
    "深色是代表列讀數 > 0，白色是讀數 0，交叉線是樣本沒有結果。格子不表示讀數多寡，讀數見表。"
    "右側是出現的樣本數。資料來源：summary.xlsx 的「{sheet}」。": (
        "Rows are species (ordered by the number of samples they occur in, then by total reads); "
        "columns are samples. Dark means representative-row reads > 0, white means 0 reads, "
        "cross-hatching means the sample has no result. Cells do not show how many reads; "
        "see the tables for reads. The number on the right is the number of samples. "
        "Source: sheet “{sheet}” of summary.xlsx."
    ),
    "物種共 {total} 個，只畫出現在最多樣本的前 {shown} 個，省略 {omitted} 個；完整的在 summary.xlsx。": (
        " There are {total} species; only the {shown} occurring in the most samples are drawn "
        "and {omitted} are omitted. The full table is in summary.xlsx."
    ),
    "沒有任何物種，沒有畫圖。": "No species, so no figure.",
    "沒有任何完成的樣本，沒有畫圖。": "No sample finished, so no figure.",
    "依流程的樣本順序": "In run order",
    "隨機排列 {times} 次的平均": "Mean of {times} random orders",
    "第 {position} 個樣本（{sample}）：累積 {count} 個物種": (
        "Sample {position} ({sample}): {count} species so far"
    ),
    "樣本數（完成的樣本）": "Number of samples (finished samples)",
    "累積的不同物種數": "Cumulative number of species",
    "x 是樣本數，y 是累積的不同物種數（寬表值 > 0 的學名）；"
    "實線依流程的樣本順序累積，虛線是隨機排列 {times} 次（亂數種子 {seed}）的平均。"
    "只計完成的樣本（{count} 個）。資料來源：summary.xlsx 的「{sheet}」。": (
        "x is the number of samples, y the cumulative number of distinct species (names with "
        "a value > 0 in the wide table). The solid line accumulates in run order; the dashed line "
        "is the mean of {times} random orders (random seed {seed}). Only finished samples "
        "are counted ({count}). Source: sheet “{sheet}” of summary.xlsx."
    ),
    "完成的樣本只有 {count} 個，累積曲線至少要兩個樣本，沒有畫圖。": (
        "Only {count} sample finished; an accumulation curve needs at least two, so no figure."
    ),
    # DUPE、說明
    "沒有同分物種。": "No tied species.",
    "共 {total} 列，只列前 {shown} 列；完整的在 summary.xlsx 的「{sheet}」。": (
        "{total} rows; only the first {shown} are listed. The full table is in sheet “{sheet}” "
        "of summary.xlsx."
    ),
    "這份報告怎麼讀": "How to read this report",
    "輸出資料夾裡的檔案": "Files in the output folder",
    "{letter} 步「{label}」的輸出": "Output of step {letter} ({label})",
    "每個樣本的結果檔（樣本.xlsx）；有中文名對照表時另有加上中文名與科的 樣本_zh_added.xlsx": (
        "Result file of each sample (sample.xlsx); with a reference table there is also "
        "sample_zh_added.xlsx with Chinese names and families"
    ),
    "跨樣本彙整表：物種×樣本、各步讀數、長表、DUPE 同分物種、方法、說明": (  # noqa: RUF001
        "Cross-sample summary: species x sample, reads per step, long table, DUPE ties, "
        "methods, notes"
    ),
    "長表的 CSV（UTF-8），可直接給 R 或 phyloseq 讀": (
        "The long table as CSV (UTF-8), ready for R or phyloseq"
    ),
    "這次分析使用的程式、工具版本與參數": "Program and tool versions and the parameters of this run",
    "這份報告": "This report",
    # 結果頁的入口
    "報告": "Report",
    # 寫檔與掛接點
    "已輸出報告：{path}": "Report written: {path}",
    "報告沒有產生：{path}": "Report not written: {path}",
    "報告沒有產生：{error}": "Report not written: {error}",
    "報告沒有產生：彙整表沒有產生": "Report not written: the summary was not written",
}
