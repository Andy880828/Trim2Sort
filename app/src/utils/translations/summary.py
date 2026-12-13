"""英文翻譯: 跨樣本彙整 (src/summary.py 與 ngs.py 的彙整掛接點)"""

SUMMARY: dict[str, str] = {
    # 方法段落
    "以 Trim2Sort {app} 分析 {samples} 個樣本的成對讀序。"
    "以 cutadapt {cutadapt} 移除 Primer（{primer_name}；正向 5'-{forward}-3'，反向 5'-{reverse}-3'），"
    "找不到 Primer 或修剪後長度為 0 的讀序捨棄。"
    "以 VSEARCH {vsearch} 合併成對讀序（重疊至少 {min_overlap} bp，差異至多 {max_diffs} 個且不超過重疊區的 {max_diff_pct}%{stagger}），"
    "從第一個品質值不高於 {quality} 的鹼基起截斷，保留長度至少 {length} bp 的序列，再合併完全相同的序列。"
    "以 UNOISE 演算法（vsearch --cluster_unoise，minsize {minsize}，alpha {alpha}）去除定序錯誤，"
    "再以 UCHIME3 de novo 去除嵌合體，得到 ZOTU。"
    "合併後的讀序（未經品質與長度過濾）以 {otutab}% 相似度對回 ZOTU 計算讀數。"
    "各 ZOTU 以 blastn {blastn} 比對 {database} 資料庫，每條保留前 {targets} 筆比對；"
    "Identity 達 {identity}% 的第一筆為該 ZOTU 的物種指派，其他也達門檻的物種另列為 *DUPE*；"
    "沒有比對達門檻的 ZOTU 標為 *FILTERED*，沒有任何比對的標為 *NO HIT*。": (
        "Paired-end reads of {samples} samples were analysed with Trim2Sort {app}. "
        "Primers were removed with cutadapt {cutadapt} ({primer_name}; forward 5'-{forward}-3', "
        "reverse 5'-{reverse}-3'); reads without the primers or with zero length after trimming were discarded. "
        "Read pairs were merged with VSEARCH {vsearch} (overlap of at least {min_overlap} bp, "
        "at most {max_diffs} differences and no more than {max_diff_pct}% of the overlap{stagger}), "
        "truncated at the first base with a quality score of {quality} or lower, "
        "filtered to a minimum length of {length} bp, and dereplicated. "
        "Sequencing errors were removed with the UNOISE algorithm (vsearch --cluster_unoise, "
        "minsize {minsize}, alpha {alpha}) and chimeras with UCHIME3 de novo, giving ZOTUs. "
        "Merged reads (before quality and length filtering) were mapped back to the ZOTUs "
        "at {otutab}% identity to count reads. "
        "Each ZOTU was searched against the {database} database with blastn {blastn}, "
        "keeping the top {targets} hits; the first hit with at least {identity}% identity was taken "
        "as the species assignment of the ZOTU, and other species that also reached the threshold "
        "are listed as *DUPE*. ZOTUs with no hit reaching the threshold are marked *FILTERED*, "
        "and those with no hit at all *NO HIT*."
    ),
    "，允許交錯的讀序對合併": ", allowing staggered pairs to merge",
    "物種的中文名與科取自中文名對照表 {reference}。": (
        "Chinese names and families of the species were taken from the reference table {reference}."
    ),
    "（版本未取得）": "(version not recorded)",
    # 工作表名稱 (Excel 限 31 個字元)
    "物種×樣本": "Species x sample",  # noqa: RUF001 (工作表名稱用乘號)
    "各步讀數": "Reads per step",
    "長表": "Long table",
    "DUPE 同分物種": "DUPE ties",
    "方法": "Methods",
    "說明": "Notes",
    # 各步讀數的欄位與定義
    "輸入（讀序對）": "Input (read pairs)",
    "cutadapt 讀進的讀序對數；取自 A_primer_trimming/report/樣本.cutadapt.json 的 read_counts.input。": (
        "Read pairs read by cutadapt; read_counts.input in "
        "A_primer_trimming/report/<sample>.cutadapt.json."
    ),
    "A 修剪後（讀序對）": "A trimmed (read pairs)",
    "A_primer_trimming 的 R1 FASTQ 紀錄數（R1、R2 成對保留，數量相同）。": (
        "Records in the R1 FASTQ of A_primer_trimming (R1 and R2 are kept in pairs, so the counts are equal)."
    ),
    "B 合併後（序列）": "B merged (sequences)",
    "B_merged 的 FASTQ 紀錄數；一條合併後的序列來自一個讀序對。": (
        "Records in the B_merged FASTQ; each merged sequence comes from one read pair."
    ),
    "C 品質截斷後（序列）": "C quality-truncated (sequences)",
    "C_quality 的 FASTQ 紀錄數。": "Records in the C_quality FASTQ.",
    "D 長度過濾後（序列）": "D length-filtered (sequences)",
    "D_length 的 FASTA 紀錄數。": "Records in the D_length FASTA.",
    "E 獨特序列（條）": "E unique sequences",
    "E_uniques 的 FASTA 紀錄數，是不重複的序列條數，不是讀數。": (
        "Records in the E_uniques FASTA: the number of distinct sequences, not reads."
    ),
    "F ZOTU（條）": "F ZOTUs",
    "F_OTUs 的 FASTA 紀錄數，是 ZOTU 條數，不是讀數。": (
        "Records in the F_OTUs FASTA: the number of ZOTUs, not reads."
    ),
    "G 對回 ZOTU 的讀數": "G reads mapped to ZOTUs",
    "G_OTUtable 的 OTU 表讀數總和。對回 ZOTU 的是 B 合併後的序列（未經 C、D 過濾），所以可能大於 C、D 欄。": (
        "Sum of the OTU table in G_OTUtable. The merged sequences from B (not filtered by C and D) "
        "are mapped to the ZOTUs, so this can be larger than columns C and D."
    ),
    "I 結果表讀數": "I reads in result",
    "I_sorted_blasts 的樣本結果檔 Reads 欄總和，即結果頁的讀數。": (
        "Sum of the Reads column of the sample's result file in I_sorted_blasts; "
        "the reads shown on the results page."
    ),
    "I 其中 NO HIT 讀數": "I of which NO HIT",
    "結果檔中 Stat 為 *NO HIT* 的列的 Reads 總和；已包含在前一欄。": (
        "Sum of Reads of the rows whose Stat is *NO HIT*; included in the previous column."
    ),
    # 說明表
    "一列一個學名、一欄一個樣本；值是該學名在該樣本代表列（Stat 空白）的 Reads 加總。"
    "依全部樣本的總讀數由大到小排列。": (
        "One row per scientific name and one column per sample; each value is the sum of Reads "
        "of that name's representative rows (blank Stat) in that sample. "
        "Rows are sorted by total reads across all samples, largest first."
    ),
    "物種列之後的合計列：N/A 是學名查不到的代表列；*FILTERED* 是沒有比對達 {identity}% 的 ZOTU；"
    "*NO HIT* 是 BLAST 沒有任何比對的 ZOTU。每一欄全部列的加總等於該樣本的總讀數（結果檔 Reads 欄總和）。": (
        "Total rows after the species rows: N/A is representative rows without a scientific name; "
        "*FILTERED* is ZOTUs with no hit reaching {identity}%; *NO HIT* is ZOTUs with no BLAST hit. "
        "Each column sums to the sample's total reads (sum of the Reads column of its result file)."
    ),
    "*DUPE* 列沒有讀數：同一條 ZOTU 的讀數已算在代表列，所以沒有 *DUPE* 合計列；同分的物種見「{sheet}」。": (
        "*DUPE* rows have no reads: the ZOTU's reads are counted on its representative row, "
        'so there is no *DUPE* total row. The tied species are listed in "{sheet}".'
    ),
    "空白是該樣本沒有結果；0 是有結果但沒有這個物種。": (
        "Blank means the sample has no result; 0 means it has a result without this species."
    ),
    "Family、Family_cn、Scientific_name_cn 取自中文名對照表，與 _zh_added 結果檔相同。": (
        "Family, Family_cn and Scientific_name_cn come from the reference table, "
        "the same as in the _zh_added result files."
    ),
    "一列一個樣本。各欄的單位不同（讀序對、序列、獨特序列、ZOTU 條數、讀數），不可直接相減。"
    "「—」是沒有算到（失敗或沒有跑到的步驟），不是 0。": (
        "One row per sample. The columns count different units (read pairs, sequences, "
        "unique sequences, ZOTUs, reads) and cannot be subtracted directly. "
        '"—" means not counted (a failed step or a step not reached), not 0.'
    ),
    "各樣本結果檔的直接串接加上 Sample 欄，值不改；與 {csv} 內容相同。": (
        "The result files of all samples stacked with a Sample column, values unchanged; "
        "the same content as {csv}."
    ),
    "一列一條有 *DUPE* 的 ZOTU。共同分類：全部學名同屬時寫屬名；不同屬但對照表的科相同時寫科名；"
    "否則空白。Reads 與 Identity 是代表列的值；代表列不變。": (
        "One row per ZOTU with *DUPE* rows. Shared taxon: the genus when all names share it; "
        "otherwise the family when the reference table gives all of them the same family; "
        "otherwise blank. Reads and Identity are those of the representative row, which is unchanged."
    ),
    "代表列學名": "Representative name",
    "同分的其他學名": "Other tied names",
    "共同分類": "Shared taxon",
    "內容": "Content",
    "無法計數": "Not counted",
    "沒有結果的樣本": "Sample without result",
    "{sample}（{status}）：{detail}": "{sample} ({status}): {detail}",
    # 錯誤與 log
    "FASTQ 行數 {lines} 不是 4 的倍數：{path}": "FASTQ has {lines} lines, not a multiple of 4: {path}",
    "不是結果表（缺少欄位）：{path}": "Not a result table (missing columns): {path}",
    "讀數不是整數：{value}": "Read count is not an integer: {value}",
    "已輸出彙整表：{path}": "Summary written: {path}",
    "彙整讀不到結果檔：{path}": "Summary cannot read result file: {path}",
    "{sample}：結果檔讀不到（{error}）": "{sample}: result file cannot be read ({error})",
    "彙整數不到 {path}": "Summary cannot count {path}",
    "{sample}：{path} 數不到（{error}）": "{sample}: {path} cannot be counted ({error})",
    "彙整表沒有產生：{path}": "Summary was not produced: {path}",
    "彙整表沒有產生：{error}": "Summary was not produced: {error}",
}
