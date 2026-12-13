"""NGS 分析報告: report.html

Single-file HTML report of an NGS run.

彙整表寫完後由 NGSRun.run 呼叫一次 write_report(), 在輸出資料夾根目錄寫 report.html。
報告是一份分析紀錄: 只呈現數字與事實, 不做好壞判斷、不設門檻、不扣除任何東西。

- 數字一律取自 summary.build_summary() 算好的 Summary (寫 summary.xlsx 的同一份), 這裡不另算讀數;
  各樣本摘要表的 OTU 數、物種數、讀數最多的物種取自 SampleOutcome (結果頁的同一份定義)。
  圖只做「怎麼畫」的換算 (比例、有無、累積), 不產生新的數字定義。
- 單一檔案、離線可開: 樣式內嵌、圖是內嵌 SVG、沒有 JavaScript、不引用任何外部資源。
- 每個圖形元素以 data-* 屬性與 <title> 留下原始數值, 方便核對與滑鼠停留時查看。
- 沒有算的是「—」不是 0; 被省略的 (堆疊圖的其他物種、熱圖超過上限的物種、DUPE 表超過上限的列) 寫明數量。
"""

from collections.abc import Iterable, Sequence
from dataclasses import dataclass
from datetime import datetime
import html
import math
from pathlib import Path
import random

from src.ngs import (
    IDENTITY_THRESHOLD,
    NGS_STEPS,
    REPORT_HTML,
    SUMMARY_CSV,
    SUMMARY_XLSX,
    SampleStatus,
)
from src.primers import display_name
from src.sample_info import COLUMNS, SAMPLE_COLUMN, Kind
from src.summary import (
    _SHEET_DUPE,
    _SHEET_INFO,
    _SHEET_STEPS,
    _SHEET_WIDE,
    DUPE_HEADER,
    NOT_COUNTED,
    STEP_COLUMNS,
    UNNAMED_LABEL,
    SampleData,
    Summary,
    methods_text,
    percent_text,
)
from src.utils.excel_utils import STAT_FILTERED, STAT_NO_HIT
from src.utils.i18n import LANGUAGES, N_, get_language, join_items, tr
from src.utils.logger_utils import get_logger
from src.utils.path_utils import atomic_target

logger = get_logger(__name__)

# ---------- 常數 (圖的取捨) ----------

# 物種的分類色盤: Paul Tol "muted" (Tol, P. 2021. Colour Schemes. SRON/EPS/TN/09-002, https://personal.sron.nl/~pault/),
# 為色覺辨認障礙設計。順序經過排列: 相鄰兩色在紅色盲與綠色盲模擬下的 OKLab ΔE ≥ 21 (乘以 100 的尺度),
# 灰階明度差 ≥ 20, 黑白列印時相鄰色塊仍分得出來 (排列與檢查見 tests/test_report.py)。
# 不相鄰的兩色在色覺模擬下可能接近 (例: #44AA99 與 #CC6677), 所以段與段之間另留白線, 每段有 <title>。
SPECIES_COLORS = (
    "#44AA99",
    "#882255",
    "#999933",
    "#332288",
    "#CC6677",
    "#DDCC77",
    "#117733",
    "#88CCEE",
    "#AA4499",
)
# 堆疊圖各自一個顏色的物種數 (各樣本讀數比例加總最高的前 N 個, 見 share_order); 色盤有幾色就是幾個, 不循環用色
STACK_TOP_SPECIES = len(SPECIES_COLORS)
# 樣本數達到這個值時, 堆疊圖改成橫向長條 (每列一個樣本, 圖自動變高)
HORIZONTAL_FROM = 30
# 熱圖最多畫幾個物種 (出現在最多樣本的前幾個); 其餘寫明省略了幾個, 完整的在 summary.xlsx
HEATMAP_MAX_SPECIES = 60
# 累積曲線的隨機排列次數與亂數種子 (固定, 同一份資料每次畫出相同的曲線)
ACCUMULATION_PERMUTATIONS = 100
ACCUMULATION_SEED = 20261213
# 各樣本摘要表列出讀數最多的幾個物種 (結果頁同欄最多也是 3 個)
TOP_SHOWN = 3
# DUPE 同分物種表最多列幾列; 其餘寫明數量, 完整的在 summary.xlsx
DUPE_MAX_ROWS = 50

# 非物種的段: 灰階或斜線, 與物種的顏色分開
_INK = "#1F2328"
_MUTED = "#57606A"
_GRID = "#D0D7DE"
_OTHER_FILL = "#E0E0E0"
_UNNAMED_FILL = "#B0B0B0"
_NO_HIT_FILL = "#5A5A5A"
_PRESENT_FILL = "#3A3A3A"

# 圖的版面 (SVG 使用者單位, 約等於 CSS px)
_WIDTH = 760
_FONT = 11
_LEGEND_W = 290
# 斜 45 度的樣本名: 水平方向佔字長的 cos 45°; 與圖左緣至少留這麼多
_SLANT_COS = 0.7072
_SLANT_MARGIN = 2.0
_ELLIPSIS = "…"

# ---------- 文字 (N_ 標記, 顯示時 tr()) ----------

_TITLE = N_("Trim2Sort 分析報告")
_OTHER_SPECIES = N_("其他物種（{count} 個）")
_NO_DATA = N_("沒有資料")
_FIG1 = N_("圖一：各樣本的物種組成")
_FIG2 = N_("圖二：物種×樣本的有無")  # noqa: RUF001 (與工作表名稱同用乘號)
_FIG3 = N_("圖三：物種累積曲線")


# ---------- 小工具 ----------


def _esc(value: object) -> str:
    return html.escape(str(value), quote=True)


def _number(value: object) -> str:
    """數字加千分位 (整數值的浮點數當整數); None 與 NOT_COUNTED 是「—」(沒有算), 不是 0"""
    if value is None or value == NOT_COUNTED:
        return NOT_COUNTED
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    if isinstance(value, int) and not isinstance(value, bool):
        return f"{value:,}"
    return str(value)


def _is_wide(char: str) -> bool:
    return ord(char) >= 0x2E80


def text_width(text: str, size: float = _FONT) -> float:
    """估計文字寬度 (無字型量測): 全形字 1 em, 其他 0.62 em; 刻意估寬, 寧可早省略也不要重疊"""
    return sum(size * (1.0 if _is_wide(char) else 0.62) for char in text)


def fit_text(text: str, width: float, size: float = _FONT) -> str:
    """放不下時從尾端省略並加「…」; 完整名稱由呼叫端放進 <title>"""
    if text_width(text, size) <= width:
        return text
    room = width - text_width(_ELLIPSIS, size)
    shown = ""
    for char in text:
        if text_width(shown + char, size) > room:
            break
        shown += char
    return shown.rstrip() + _ELLIPSIS


def _data(**values: object) -> str:
    """data-* 屬性 (核對用的原始數值); 底線轉成連字號"""
    return "".join(
        f' data-{key.replace("_", "-")}="{_esc(value)}"' for key, value in values.items()
    )


def _title(text: str) -> str:
    return f"<title>{_esc(text)}</title>"


def _svg_open(width: float, height: float, label: str, prefix: str) -> list[str]:
    """SVG 開頭與斜線圖樣 (id 加上圖的前綴: 同一頁有多張 SVG, id 不可重複)"""
    width, height = math.ceil(width), math.ceil(height)
    return [
        f'<svg width="{width}" height="{height}" '
        f'viewBox="0 0 {width} {height}" role="img" aria-label="{_esc(label)}" '
        f'font-size="{_FONT}">',
        "<defs>",
        f'<pattern id="{prefix}-hatch" width="6" height="6" patternUnits="userSpaceOnUse" '
        'patternTransform="rotate(45)">'
        '<rect width="6" height="6" fill="#F2F2F2"/>'
        '<line x1="0" y1="0" x2="0" y2="6" stroke="#6E6E6E" stroke-width="2"/></pattern>',
        f'<pattern id="{prefix}-cross" width="6" height="6" patternUnits="userSpaceOnUse" '
        'patternTransform="rotate(45)">'
        '<rect width="6" height="6" fill="#FFFFFF"/>'
        '<line x1="0" y1="0" x2="0" y2="6" stroke="#9A9A9A" stroke-width="1"/>'
        '<line x1="0" y1="0" x2="6" y2="0" stroke="#9A9A9A" stroke-width="1"/></pattern>',
        "</defs>",
    ]


def _species_label(name: str, data: Summary) -> str:
    """圖與表上的物種名: 中文介面且對照表有中文名時「中文名 學名」, 否則學名"""
    chinese = data.lookup.get(name, {}).get("Scientific_name_cn")
    if get_language() == "zh" and chinese:
        return f"{chinese} {name}"
    return name


def _nice_step(maximum: float, ticks: int = 5) -> float:
    """座標軸刻度的間距 (1、2、5 乘以 10 的次方)"""
    if maximum <= 0:
        return 1
    raw = maximum / ticks
    power = 10 ** math.floor(math.log10(raw))
    for factor in (1, 2, 5, 10):
        if raw <= factor * power:
            return factor * power
    return 10 * power


# ---------- 圖一: 物種組成 (堆疊長條圖) ----------


@dataclass(frozen=True)
class Segment:
    """堆疊圖的一種段: key 是核對用的鍵 (學名或合計列的標籤), fill 是顏色或圖樣"""

    key: str
    label: str
    fill: str


@dataclass(frozen=True)
class Composition:
    """堆疊圖要畫的內容: 每種段與每個樣本各段的讀數 (None = 樣本沒有結果)"""

    segments: tuple[Segment, ...]
    values: tuple[tuple[int, ...] | None, ...]  # 每個樣本一列, 順序同 segments
    other_count: int  # 併進「其他物種」的物種數


OTHER_KEY = "__other__"


def share_order(
    species_reads: Sequence[Sequence[int | None]], sample_totals: Sequence[int]
) -> list[int]:
    """物種列的索引, 依「各樣本讀數比例的加總」由大到小; 相同時維持原順序 (寬表的總讀數順序)

    堆疊圖畫的是比例, 所以每個樣本的份量相同。若改依總讀數取前幾名, 讀數多的樣本會決定全部的顏色,
    讀數少的樣本整條變成「其他物種」(實測: 3CH 1.4 萬條與兩個十幾萬條的樣本放在一起時)。
    """

    def share(index: int) -> float:
        row = species_reads[index]
        return sum((row[c] or 0) / total for c, total in enumerate(sample_totals) if total > 0)

    return sorted(range(len(species_reads)), key=share, reverse=True)


def composition(data: Summary, prefix: str = "f1") -> Composition:
    """各樣本讀數比例加總最高的前 STACK_TOP_SPECIES 個物種各一段 (share_order), 其餘併成「其他物種」;
    合計列 (N/A、*FILTERED*、*NO HIT*, 以及其他帶讀數的 Stat) 各一段

    每個樣本各段加總 = 寬表該欄加總 = 該樣本總讀數。整批都沒有讀數的段不畫 (也不進圖例)。
    """
    sample_totals = [
        0
        if sample.table is None
        else sum(row[column] or 0 for row in data.species_reads)
        + sum(row[column] or 0 for _, row in data.totals)
        for column, sample in enumerate(data.samples)
    ]
    order = share_order(data.species_reads, sample_totals)
    top = order[:STACK_TOP_SPECIES]
    rest = order[STACK_TOP_SPECIES:]
    styles = {
        UNNAMED_LABEL: f"{_UNNAMED_FILL}",
        STAT_FILTERED: f"url(#{prefix}-hatch)",
        STAT_NO_HIT: _NO_HIT_FILL,
    }
    candidates: list[tuple[Segment, list[int | None]]] = []
    for color, index in zip(SPECIES_COLORS, top, strict=False):
        name = data.species[index]
        candidates.append(
            (Segment(name, _species_label(name, data), color), list(data.species_reads[index]))
        )
    other: list[int | None] = []
    for column in range(len(data.samples)):
        cells = [data.species_reads[row][column] for row in rest]
        other.append(None if data.samples[column].table is None else sum(c or 0 for c in cells))
    candidates.append((Segment(OTHER_KEY, tr(_OTHER_SPECIES, count=len(rest)), _OTHER_FILL), other))
    for label, row in data.totals:
        fill = styles.get(label, f"url(#{prefix}-cross)")
        candidates.append((Segment(label, label, fill), list(row)))

    kept = [(segment, row) for segment, row in candidates if any((value or 0) > 0 for value in row)]
    values: list[tuple[int, ...] | None] = []
    for column, sample in enumerate(data.samples):
        if sample.table is None:
            values.append(None)
        else:
            values.append(tuple(row[column] or 0 for _, row in kept))
    return Composition(tuple(segment for segment, _ in kept), tuple(values), len(rest))


def _legend(
    entries: Sequence[tuple[str, str, str]], x: float, y: float, width: float
) -> tuple[list[str], float]:
    """圖例: (填色, 文字, 完整文字); 填色 "dashed" 是虛線框。回傳 (SVG 片段, 高度)"""
    parts: list[str] = []
    row = 18
    for index, (fill, text, full) in enumerate(entries):
        top = y + index * row
        if fill == "dashed":
            parts.append(
                f'<rect x="{x + 0.5}" y="{top + 2.5}" width="11" height="11" fill="none" '
                f'stroke="#8C8C8C" stroke-dasharray="3 2"/>'
            )
        else:
            parts.append(
                f'<rect x="{x}" y="{top + 2}" width="12" height="12" fill="{fill}" '
                f'stroke="#FFFFFF" stroke-width="0"/>'
            )
        shown = fit_text(text, width - 18)
        parts.append(
            f'<text x="{x + 18}" y="{top + 12}" fill="{_INK}">{_title(full)}{_esc(shown)}</text>'
        )
    return parts, len(entries) * row


def stacked_chart(data: Summary) -> str:
    """圖一的 SVG: 每個樣本一條, 依讀數比例堆疊; 樣本數 ≥ HORIZONTAL_FROM 時改成橫向"""
    prefix = "f1"
    comp = composition(data, prefix)
    names = data.sample_names
    horizontal = len(names) >= HORIZONTAL_FROM
    entries = [(segment.fill, segment.label, segment.label) for segment in comp.segments]
    if any(values is None for values in comp.values):
        entries.append(("dashed", tr(_NO_DATA), tr("虛線框：樣本沒有結果，沒有資料")))
    legend_x = _WIDTH - _LEGEND_W + 12
    body: list[str] = []
    if horizontal:
        label_w, row_h, bar_h, top = 170.0, 16.0, 11.0, 26.0
        x0, x1 = label_w + 10, _WIDTH - _LEGEND_W - 16
        height = top + len(names) * row_h + 10
        for tick in range(0, 101, 25):
            x = x0 + (x1 - x0) * tick / 100
            body.append(
                f'<line x1="{x:.1f}" y1="{top - 4}" x2="{x:.1f}" y2="{height - 10}" stroke="{_GRID}"/>'
                f'<text x="{x:.1f}" y="{top - 8}" text-anchor="middle" fill="{_MUTED}">{tick}%</text>'
            )
        for index, (name, values) in enumerate(zip(names, comp.values, strict=True)):
            y = top + index * row_h + (row_h - bar_h) / 2
            body.append(
                f'<text x="{label_w}" y="{y + bar_h - 1.5:.1f}" text-anchor="end" fill="{_INK}">'
                f"{_title(name)}{_esc(fit_text(name, label_w))}</text>"
            )
            body.extend(_bar(comp, name, values, (x0, y, x1 - x0, bar_h), horizontal=True))
    else:
        x0, x1, top, plot_h = 44.0, _WIDTH - _LEGEND_W - 16.0, 12.0, 280.0
        slot = (x1 - x0) / max(len(names), 1)
        bar_w = min(56.0, slot * 0.7)
        flat = all(text_width(name) <= slot - 4 for name in names)
        label_max = 150.0
        label_h = 22.0 if flat else label_max * 0.71 + 16
        for tick in range(0, 101, 25):
            y = top + plot_h * (1 - tick / 100)
            body.append(
                f'<line x1="{x0 - 4}" y1="{y:.1f}" x2="{x1}" y2="{y:.1f}" stroke="{_GRID}"/>'
                f'<text x="{x0 - 8}" y="{y + 4:.1f}" text-anchor="end" fill="{_MUTED}">{tick}%</text>'
            )
        for index, (name, values) in enumerate(zip(names, comp.values, strict=True)):
            cx = x0 + slot * (index + 0.5)
            body.extend(
                _bar(comp, name, values, (cx - bar_w / 2, top, bar_w, plot_h), horizontal=False)
            )
            base = top + plot_h + 14
            if flat:
                body.append(
                    f'<text x="{cx:.1f}" y="{base:.1f}" text-anchor="middle" fill="{_INK}">'
                    f"{_title(name)}{_esc(name)}</text>"
                )
            else:
                # 斜放的字往左下延伸: 靠左的幾條能用的長度較短, 否則會超出圖的左緣被截掉
                room = min(label_max, (cx + 4 - _SLANT_MARGIN) / _SLANT_COS)
                body.append(
                    f'<text transform="translate({cx + 4:.1f},{base - 4:.1f}) rotate(-45)" '
                    f'text-anchor="end" fill="{_INK}"{_data(room=round(room, 1))}>'
                    f"{_title(name)}{_esc(fit_text(name, room))}</text>"
                )
        height = top + plot_h + label_h + 8
    legend, legend_h = _legend(entries, legend_x, 8, _LEGEND_W - 12)
    height = max(height, legend_h + 16)
    label = tr(_FIG1)
    return "\n".join([*_svg_open(_WIDTH, height, label, prefix), *body, *legend, "</svg>"])


def _bar(
    comp: Composition,
    sample: str,
    values: tuple[int, ...] | None,
    box: tuple[float, float, float, float],
    horizontal: bool,
) -> list[str]:
    """一個樣本的長條; values 為 None (沒有結果) 或加總為 0 時畫虛線框"""
    x, y, w, h = box
    total = sum(values) if values is not None else 0
    if values is None or total == 0:
        reason = tr("沒有結果") if values is None else tr("讀數為 0")
        return [
            f'<rect x="{x + 0.5:.1f}" y="{y + 0.5:.1f}" width="{max(w - 1, 0):.1f}" '
            f'height="{max(h - 1, 0):.1f}" fill="none" stroke="#8C8C8C" stroke-dasharray="4 3"'
            f"{_data(sample=sample, total=0 if values is not None else NOT_COUNTED)}>"
            f"{_title(tr('{sample}：{reason}', sample=sample, reason=reason))}</rect>"
        ]
    parts: list[str] = []
    offset = 0.0
    for segment, reads in zip(comp.segments, values, strict=True):
        if reads <= 0:
            continue
        share = reads / total
        tip = tr(
            "{sample}：{label}，{reads} 讀數（{percent}）",
            sample=sample,
            label=segment.label,
            reads=_number(reads),
            percent=percent_text(reads, total),
        )
        if horizontal:
            rect = (x + w * offset, y, w * share, h)
        else:
            rect = (x, y + h * offset, w, h * share)
        parts.append(
            f'<rect x="{rect[0]:.2f}" y="{rect[1]:.2f}" width="{rect[2]:.2f}" '
            f'height="{rect[3]:.2f}" fill="{segment.fill}" stroke="#FFFFFF" stroke-width="1"'
            f"{_data(sample=sample, segment=segment.key, reads=reads, total=total)}>"
            f"{_title(tip)}</rect>"
        )
        offset += share
    return parts


# ---------- 圖二: 物種與樣本的有無 (熱圖) ----------


def presence_order(data: Summary) -> list[int]:
    """熱圖的列序 (寬表物種的索引): 出現的樣本數多的在前, 再依總讀數, 再依學名

    「出現」= 寬表的值 > 0 (代表列讀數 > 0)。沒有結果的樣本不算出現也不算沒有。
    """

    def key(index: int) -> tuple[int, int, str]:
        row = data.species_reads[index]
        present = sum(1 for value in row if value is not None and value > 0)
        total = sum(value or 0 for value in row)
        return (-present, -total, data.species[index])

    return sorted(range(len(data.species)), key=key)


def heatmap_chart(data: Summary) -> tuple[str, int]:
    """圖二的 SVG 與省略的物種數; 格子只分有 / 沒有 / 沒有資料, 不用深淺表示讀數多寡"""
    prefix = "f2"
    order = presence_order(data)
    shown, omitted = order[:HEATMAP_MAX_SPECIES], max(len(order) - HEATMAP_MAX_SPECIES, 0)
    names = data.sample_names
    labels = {index: _species_label(data.species[index], data) for index in shown}
    label_w = min(260.0, max((text_width(text) for text in labels.values()), default=60) + 6)
    count_w = 36.0
    cell = max(8.0, min(18.0, (_WIDTH - label_w - count_w - 16) / max(len(names), 1)))
    # 列高: 物種多時壓低 (60 列約 13px), 讓整張圖在 A4 直式一頁內; 字 11px 仍不重疊
    row_h = 16.0 if len(shown) <= 30 else 13.0
    header_max = 120.0
    # 直排的樣本名: 字高不超過欄寬, 相鄰兩欄的字才不會黏在一起
    header_font = min(float(_FONT), cell - 1)
    count_title = tr("樣本數")
    header_h = (
        min(
            header_max,
            max((text_width(name, header_font) for name in [*names, count_title]), default=0),
        )
        + 10
    )
    x0, y0 = label_w + 8, header_h + 8
    parts: list[str] = []
    for column, name in enumerate(names):
        cx = x0 + cell * (column + 0.5)
        parts.append(
            f'<text transform="translate({cx + header_font / 3:.1f},{y0 - 6:.1f}) rotate(-90)" '
            f'font-size="{header_font:.1f}" fill="{_INK}">'
            f"{_title(name)}{_esc(fit_text(name, header_max, header_font))}</text>"
        )
    # 右側「樣本數」欄的標題與樣本名同樣直排: 橫排會蓋到最後幾個樣本名
    count_x = x0 + cell * len(names) + count_w - 2 - header_font / 2
    parts.append(
        f'<text transform="translate({count_x:.1f},{y0 - 6:.1f}) rotate(-90)" '
        f'font-size="{header_font:.1f}" fill="{_MUTED}">'
        f"{_esc(fit_text(count_title, header_max, header_font))}</text>"
    )
    for row, index in enumerate(shown):
        y = y0 + row * row_h
        species = data.species[index]
        parts.append(
            f'<text x="{label_w}" y="{y + row_h / 2 + 4:.1f}" text-anchor="end" fill="{_INK}">'
            f"{_title(labels[index])}{_esc(fit_text(labels[index], label_w - 4))}</text>"
        )
        present = 0
        for column, (sample, value) in enumerate(
            zip(names, data.species_reads[index], strict=True)
        ):
            x = x0 + column * cell
            if value is None:
                fill, state, text = f"url(#{prefix}-cross)", "nodata", tr("沒有資料")
            elif value > 0:
                fill, state, text = _PRESENT_FILL, "present", tr("有")
                present += 1
            else:
                fill, state, text = "#FFFFFF", "absent", tr("沒有")
            tip = tr(
                "{species}，{sample}：{state}（讀數 {reads}）",
                species=labels[index],
                sample=sample,
                state=text,
                reads=_number(value),
            )
            parts.append(
                f'<rect x="{x + 0.5:.2f}" y="{y + 0.5:.2f}" width="{cell - 1:.2f}" '
                f'height="{row_h - 1:.2f}" fill="{fill}" stroke="{_GRID}" stroke-width="0.6"'
                f"{_data(sample=sample, species=species, state=state, reads=_number(value))}>"
                f"{_title(tip)}</rect>"
            )
        parts.append(
            f'<text x="{x0 + cell * len(names) + count_w - 2:.1f}" y="{y + row_h / 2 + 4:.1f}" '
            f'text-anchor="end" fill="{_MUTED}"{_data(species=species, present=present)}>'
            f"{present}</text>"
        )
    bottom = y0 + len(shown) * row_h + 14
    entries = [
        (_PRESENT_FILL, tr("有（代表列讀數 > 0）"), tr("有（代表列讀數 > 0）")),
        ("#FFFFFF", tr("沒有（讀數 0）"), tr("沒有（讀數 0）")),
    ]
    if any(sample.table is None for sample in data.samples):
        entries.append((f"url(#{prefix}-cross)", tr("沒有資料（樣本沒有結果）"), ""))
    legend: list[str] = []
    x = 8.0
    for fill, text, _full in entries:
        legend.append(
            f'<rect x="{x}" y="{bottom}" width="12" height="12" fill="{fill}" stroke="{_MUTED}" '
            f'stroke-width="0.6"/><text x="{x + 18}" y="{bottom + 10}" fill="{_INK}">'
            f"{_esc(text)}</text>"
        )
        x += 18 + text_width(text) + 24
    width = max(x0 + cell * len(names) + count_w + 8, x)
    height = bottom + 22
    label = tr(_FIG2)
    svg = "\n".join([*_svg_open(width, height, label, prefix), *parts, *legend, "</svg>"])
    return svg, omitted


# ---------- 圖三: 物種累積曲線 ----------


@dataclass(frozen=True)
class Accumulation:
    """累積曲線的資料: in_order 依流程的樣本順序, mean 是隨機排列的平均; 第 i 個值 = 前 i+1 個樣本"""

    samples: tuple[str, ...]
    in_order: tuple[int, ...]
    mean: tuple[float, ...]


def accumulation(data: Summary) -> Accumulation:
    """只計完成 (有結果) 的樣本; 每個樣本的物種 = 寬表值 > 0 的學名 (與熱圖的「有」相同)"""
    sets: list[frozenset[int]] = []
    names: list[str] = []
    for column, sample in enumerate(data.samples):
        if sample.table is None:
            continue
        names.append(sample.name)
        sets.append(
            frozenset(
                row
                for row in range(len(data.species))
                if (data.species_reads[row][column] or 0) > 0
            )
        )

    def curve(indices: Iterable[int]) -> list[int]:
        seen: set[int] = set()
        values = []
        for index in indices:
            seen |= sets[index]
            values.append(len(seen))
        return values

    in_order = curve(range(len(sets)))
    rng = random.Random(ACCUMULATION_SEED)
    sums = [0] * len(sets)
    for _ in range(ACCUMULATION_PERMUTATIONS):
        indices = list(range(len(sets)))
        rng.shuffle(indices)
        for position, value in enumerate(curve(indices)):
            sums[position] += value
    mean = tuple(total / ACCUMULATION_PERMUTATIONS for total in sums)
    return Accumulation(tuple(names), tuple(in_order), mean)


def accumulation_chart(acc: Accumulation) -> str:
    """圖三的 SVG (呼叫端保證至少兩個完成的樣本)"""
    count = len(acc.samples)
    x0, x1, top, bottom_h = 52.0, _WIDTH - 24.0, 36.0, 46.0
    plot_h = 260.0
    height = top + plot_h + bottom_h
    y_max_value = max(acc.in_order[-1], 1)
    step = _nice_step(y_max_value)
    y_max = math.ceil(y_max_value / step) * step

    def px(position: int) -> float:  # position: 1..count
        return x0 + (x1 - x0) * (position - 1) / (count - 1)

    def py(value: float) -> float:
        return top + plot_h * (1 - value / y_max)

    parts: list[str] = []
    tick = 0.0
    while tick <= y_max + 1e-9:
        y = py(tick)
        parts.append(
            f'<line x1="{x0}" y1="{y:.1f}" x2="{x1}" y2="{y:.1f}" stroke="{_GRID}"/>'
            f'<text x="{x0 - 8}" y="{y + 4:.1f}" text-anchor="end" fill="{_MUTED}">{tick:g}</text>'
        )
        tick += step
    x_step = max(1, math.ceil(count / 12))
    for position in range(1, count + 1):
        if (position - 1) % x_step and position != count:
            continue
        x = px(position)
        parts.append(
            f'<line x1="{x:.1f}" y1="{top + plot_h}" x2="{x:.1f}" y2="{top + plot_h + 4}" '
            f'stroke="{_MUTED}"/><text x="{x:.1f}" y="{top + plot_h + 17}" text-anchor="middle" '
            f'fill="{_MUTED}">{position}</text>'
        )
    parts.append(
        f'<text x="{(x0 + x1) / 2:.1f}" y="{height - 8}" text-anchor="middle" fill="{_INK}">'
        f"{_esc(tr('樣本數（完成的樣本）'))}</text>"
        f'<text transform="translate(14,{top + plot_h / 2:.1f}) rotate(-90)" text-anchor="middle" '
        f'fill="{_INK}">{_esc(tr("累積的不同物種數"))}</text>'
    )
    order_points = " ".join(f"{px(i + 1):.1f},{py(v):.1f}" for i, v in enumerate(acc.in_order))
    mean_points = " ".join(f"{px(i + 1):.1f},{py(v):.1f}" for i, v in enumerate(acc.mean))
    order_label = tr("依流程的樣本順序")
    mean_label = tr("隨機排列 {times} 次的平均", times=ACCUMULATION_PERMUTATIONS)
    parts.append(
        f'<polyline points="{mean_points}" fill="none" stroke="#CC6677" stroke-width="2" '
        f'stroke-dasharray="6 4"{_data(series="mean", values=",".join(f"{v:.2f}" for v in acc.mean))}>'
        f"{_title(mean_label)}</polyline>"
    )
    parts.append(
        f'<polyline points="{order_points}" fill="none" stroke="#332288" stroke-width="2"'
        f"{_data(series='order', values=','.join(str(v) for v in acc.in_order))}>"
        f"{_title(order_label)}</polyline>"
    )
    if count <= 60:
        for index, (name, value) in enumerate(zip(acc.samples, acc.in_order, strict=True)):
            tip = tr(
                "第 {position} 個樣本（{sample}）：累積 {count} 個物種",
                position=index + 1,
                sample=name,
                count=value,
            )
            parts.append(
                f'<circle cx="{px(index + 1):.1f}" cy="{py(value):.1f}" r="3.5" fill="#332288" '
                f'stroke="#FFFFFF" stroke-width="1">{_title(tip)}</circle>'
            )
    legend_y = 14.0
    parts.append(
        f'<line x1="{x0}" y1="{legend_y}" x2="{x0 + 26}" y2="{legend_y}" stroke="#332288" '
        f'stroke-width="2"/><text x="{x0 + 32}" y="{legend_y + 4}" fill="{_INK}">'
        f"{_esc(order_label)}</text>"
    )
    second = x0 + 32 + text_width(order_label) + 28
    parts.append(
        f'<line x1="{second}" y1="{legend_y}" x2="{second + 26}" y2="{legend_y}" '
        f'stroke="#CC6677" stroke-width="2" stroke-dasharray="6 4"/>'
        f'<text x="{second + 32}" y="{legend_y + 4}" fill="{_INK}">{_esc(mean_label)}</text>'
    )
    label = tr(_FIG3)
    return "\n".join([*_svg_open(_WIDTH, height, label, "f3"), *parts, "</svg>"])


# ---------- 表 ----------


def _table(header: Sequence[tuple[str, bool]], rows: Iterable[Sequence[str]], css: str = "") -> str:
    """header: (欄名, 是否數字欄); rows 的格子是已經轉義好的 HTML"""
    numeric = [is_number for _, is_number in header]
    head = "".join(
        f"<th{' class=num' if is_number else ''}>{_esc(title)}</th>" for title, is_number in header
    )
    body = []
    for row in rows:
        cells = "".join(
            f"<td{' class=num' if numeric[i] else ''}>{cell}</td>" for i, cell in enumerate(row)
        )
        body.append(f"<tr>{cells}</tr>")
    cls = f' class="{css}"' if css else ""
    return f"<table{cls}><thead><tr>{head}</tr></thead><tbody>{''.join(body)}</tbody></table>"


def _top_species_cell(sample: SampleData) -> str:
    outcome = sample.outcome
    if outcome.status is not SampleStatus.OK:
        return _esc(tr("原因：{detail}", detail=outcome.detail or tr(outcome.status.value)))
    if outcome.top_species is None:
        return NOT_COUNTED
    if not outcome.top_species:
        return _esc(tr("沒有物種"))
    items = []
    for share in outcome.top_species[:TOP_SHOWN]:
        name = f"<i>{_esc(share.scientific_name)}</i>"
        if get_language() == "zh" and share.chinese_name:
            name = f"{_esc(share.chinese_name)} {name}"
        items.append(
            f'<span class="sp"{_data(name=share.scientific_name, reads=share.reads)}>'
            f'{name} <span class="nowrap">{_esc(percent_text(share.reads, outcome.reads))}</span>'
            "</span>"
        )
    return "<br>".join(items)


def sample_table(data: Summary) -> str:
    """各樣本摘要表; 讀數與 NO HIT 讀數取自各步讀數 (summary.xlsx 同一份), 其他取自結果頁的定義"""
    header = [
        (tr("樣本"), False),
        (tr("狀態"), False),
        (tr("讀數"), True),
        (tr("OTU 數"), True),
        (tr("物種數"), True),
        (tr("讀數最多的物種（前 {count} 個）", count=TOP_SHOWN), False),
        (tr("NO HIT 讀數"), True),
        (tr("NO HIT 比例"), True),
    ]
    rows = []
    for sample, steps in zip(data.samples, data.steps, strict=True):
        outcome = sample.outcome
        reads = steps["result_reads"]
        no_hit = steps["no_hit_reads"]
        ok = outcome.status is SampleStatus.OK
        rows.append(
            [
                _esc(sample.name),
                f'<span class="nowrap">{_esc(tr(outcome.status.value))}</span>',
                _esc(_number(reads)),
                _esc(_number(outcome.otus if ok else None)),
                _esc(_number(outcome.species if ok else None)),
                _top_species_cell(sample),
                _esc(_number(no_hit)),
                _esc(
                    percent_text(
                        no_hit if isinstance(no_hit, int) else None,
                        reads if isinstance(reads, int) else None,
                    )
                ),
            ]
        )
    return _table(header, rows, "samples")


def sample_info_table(data: Summary) -> str:
    """樣本資訊表 (同 summary.xlsx 的「樣本資訊」): 一列一個樣本, 欄序相同; 空白是沒有填, 不是 0"""
    info = data.sample_info
    assert info is not None
    numeric = {spec.name for spec in COLUMNS if spec.kind is Kind.NUMBER}
    header = [(SAMPLE_COLUMN, False), *((name, name in numeric) for name in info.columns)]
    rows = [
        [
            _esc(sample.name),
            *(_esc("" if value is None else value) for value in info.row_for(sample.name)),
        ]
        for sample in data.samples
    ]
    return _table(header, rows, "info")


def steps_table(data: Summary) -> str:
    """各步讀數表 (同 summary.xlsx 的「各步讀數」; 原因欄在各樣本摘要表)"""
    header = [(tr("樣本"), False), (tr("狀態"), False)]
    header += [(tr(column.title), True) for column in STEP_COLUMNS]
    rows = [
        [
            _esc(sample.name),
            f'<span class="nowrap">{_esc(tr(sample.outcome.status.value))}</span>',
            *(_esc(_number(steps[column.key])) for column in STEP_COLUMNS),
        ]
        for sample, steps in zip(data.samples, data.steps, strict=True)
    ]
    return _table(header, rows, "steps")


def dupe_table(data: Summary) -> tuple[str, int]:
    """DUPE 同分物種表 (同 summary.xlsx) 與省略的列數"""
    header = [
        (
            title if title in ("OTU", "Reads", "Identity") else tr(title),
            title in ("Reads", "Identity"),
        )
        for title in DUPE_HEADER
    ]
    shown = data.dupes[:DUPE_MAX_ROWS]
    rows = [[_esc(_number(value)) for value in row] for row in shown]
    return _table(header, rows, "dupes"), len(data.dupes) - len(shown)


# ---------- 組頁 ----------

# 樣式表會原樣寫進報告, 裡面不放中文註解 (英文報告不可有中文)。列印的兩條規則:
# - h2 + p: 標題下方的說明要跟著表格, 不可標題與說明留在頁底、表格在下一頁
# - figure svg 的 max-height: 圖連同下方的說明要放得進一頁 (A4 扣掉邊界約 269mm), 太高的圖等比例縮小
#   (實測: 60 列的熱圖原本和它的說明分在兩頁)
_CSS = """
:root { color-scheme: light; }
* { box-sizing: border-box; }
body { margin: 0; background: #FFFFFF; color: #1F2328; line-height: 1.55;
  font-family: system-ui, -apple-system, "Segoe UI", "Microsoft JhengHei", "PingFang TC",
    "Noto Sans CJK TC", "Noto Sans TC", "Heiti TC", sans-serif; font-size: 14px; }
main { max-width: 980px; margin: 0 auto; padding: 32px 24px 48px; }
h1 { font-size: 22px; margin: 0 0 4px; }
h2 { font-size: 17px; margin: 32px 0 8px; padding-bottom: 4px; border-bottom: 1px solid #D0D7DE; }
h3 { font-size: 14px; margin: 16px 0 4px; }
p, li, dd { margin: 4px 0; }
.note { color: #57606A; font-size: 13px; }
dl.facts { display: grid; grid-template-columns: max-content 1fr; gap: 2px 16px; margin: 12px 0; }
dl.facts dt { color: #57606A; }
dl.facts dd { margin: 0; overflow-wrap: anywhere; }
table { border-collapse: collapse; width: 100%; font-size: 13px; margin: 8px 0; }
th, td { border-bottom: 1px solid #D0D7DE; padding: 4px 6px; text-align: left; vertical-align: top; }
th { background: #F6F8FA; font-weight: 600; }
td { overflow-wrap: break-word; }
.nowrap { white-space: nowrap; }
.num { text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }
th.num { white-space: normal; }
table.steps th, table.steps td { font-size: 12px; padding: 4px; }
figure { margin: 20px 0; }
figure svg { display: block; max-width: 100%; height: auto; }
figure svg text { font-family: inherit; }
figcaption { color: #57606A; font-size: 13px; margin-top: 6px; }
.methods p { text-align: justify; }
@page { size: A4 portrait; margin: 14mm; }
@media print {
  body { font-size: 10pt; }
  main { max-width: none; padding: 0; }
  table { font-size: 8.5pt; }
  table.steps th, table.steps td { font-size: 7.5pt; padding: 2px 3px; }
  thead { display: table-header-group; }
  tr, figure, dl.facts { break-inside: avoid; }
  h2, h3 { break-after: avoid; }
  h2 + p { break-after: avoid; }
  figure svg { width: auto; max-height: 225mm; }
}
"""


@dataclass(frozen=True)
class ReportContext:
    """報告頭的事實 (不在 Summary 裡的): 分析開始時間、輸出資料夾"""

    started_at: datetime | None
    generated_at: datetime
    outputs_dir: Path


def _facts_section(data: Summary, context: ReportContext) -> str:
    facts = data.facts
    counts = dict.fromkeys(SampleStatus, 0)
    for sample in data.samples:
        counts[sample.outcome.status] += 1
    breakdown = join_items(f"{tr(status.value)} {count}" for status, count in counts.items())
    tools = join_items(
        f"{name} {version or tr('（版本未取得）')}" for name, version in facts.tool_versions.items()
    )
    when = "%Y-%m-%d %H:%M"
    items: list[tuple[str, str]] = [
        (
            tr("分析開始時間"),
            context.started_at.strftime(when) if context.started_at else NOT_COUNTED,
        ),
        (tr("報告產生時間"), context.generated_at.strftime(when)),
        (
            tr("樣本數"),
            tr("共 {total} 個樣本：{breakdown}", total=len(data.samples), breakdown=breakdown),
        ),
        (tr("BLAST 資料庫"), facts.database_name),
        (
            tr("Primer 組合"),
            tr(
                "{name}（正向 5'-{forward}-3'，反向 5'-{reverse}-3'）",
                name=display_name(facts.primer_set),
                forward=facts.primer_set.forward,
                reverse=facts.primer_set.reverse,
            ),
        ),
        (tr("品質門檻"), str(facts.quality_threshold)),
        (tr("長度門檻"), str(facts.length_threshold)),
        (tr("Identity 門檻（%）"), str(IDENTITY_THRESHOLD)),
        (tr("中文名對照表（ref）"), facts.reference_name or tr("未設定")),
        *(
            [(tr("樣本資訊表"), data.sample_info.filename)]  # 沒有使用時不列, 報告與以前相同
            if data.sample_info is not None
            else []
        ),
        (tr("程式版本"), f"Trim2Sort {facts.app_version or tr('（版本未取得）')}"),
        (tr("工具版本"), tools or NOT_COUNTED),
        (tr("輸出資料夾"), str(context.outputs_dir)),
    ]
    rows = "".join(f"<dt>{_esc(key)}</dt><dd>{_esc(value)}</dd>" for key, value in items)
    return f'<dl class="facts">{rows}</dl>'


def _figure(svg: str, caption: str) -> str:
    return f"<figure>{svg}<figcaption>{_esc(caption)}</figcaption></figure>"


def _files_section() -> str:
    """輸出資料夾裡各檔案是什麼"""
    items = [
        (
            f"{step.folder}/",
            tr("{letter} 步「{label}」的輸出", letter=step.letter, label=tr(step.label)),
        )
        for step in NGS_STEPS
    ]
    items += [
        (
            "I_sorted_blasts/",
            tr(
                "每個樣本的結果檔（樣本.xlsx）；有中文名對照表時另有加上中文名與科的 樣本_zh_added.xlsx"
            ),
        ),
        (SUMMARY_XLSX, tr("跨樣本彙整表：物種×樣本、各步讀數、長表、DUPE 同分物種、方法、說明")),  # noqa: RUF001
        (SUMMARY_CSV, tr("長表的 CSV（UTF-8），可直接給 R 或 phyloseq 讀")),
        ("versions.txt", tr("這次分析使用的程式、工具版本與參數")),
        (REPORT_HTML, tr("這份報告")),
    ]
    rows = "".join(f"<dt>{_esc(name)}</dt><dd>{_esc(text)}</dd>" for name, text in items)
    return f'<dl class="facts">{rows}</dl>'


def render_report(data: Summary, context: ReportContext) -> str:
    """組出整份 report.html 的內容 (文字依目前的介面語言)"""
    language = get_language()
    sheet_wide, sheet_steps, sheet_dupe = tr(_SHEET_WIDE), tr(_SHEET_STEPS), tr(_SHEET_DUPE)
    out: list[str] = [
        "<!DOCTYPE html>",
        f'<html lang="{"zh-Hant" if language == "zh" else "en"}">',
        "<head>",
        '<meta charset="utf-8">',
        '<meta name="viewport" content="width=device-width, initial-scale=1">',
        f"<title>{_esc(tr(_TITLE))}</title>",
        f"<style>{_CSS}</style>",
        "</head>",
        "<body><main>",
        f"<h1>{_esc(tr(_TITLE))}</h1>",
        _facts_section(data, context),
    ]

    out.append(f"<h2>{_esc(tr('各樣本摘要'))}</h2>")
    out.append(
        f'<p class="note">{_esc(tr("讀數、OTU 數、物種數、讀數最多的物種、NO HIT 的定義與結果頁相同；「—」是沒有算到，不是 0。"))}</p>'
    )
    out.append(sample_table(data))

    if data.sample_info is not None:
        info = data.sample_info
        out.append(f"<h2>{_esc(tr(_SHEET_INFO))}</h2>")
        note = tr(
            "取自 {name}，{matched} 個樣本對上，共 {total} 個樣本；空白是表裡沒有填或沒有這個樣本。"
            "欄位原樣帶入，沒有參與任何計算。",
            name=info.filename,
            matched=len(info.matched),
            total=len(info.sample_names),
        )
        out.append(f'<p class="note">{_esc(note)}</p>')
        out.append(sample_info_table(data))

    out.append(f"<h2>{_esc(sheet_steps)}</h2>")
    steps_note = next((text for item, text in data.notes() if item == sheet_steps), "")
    out.append(f'<p class="note">{_esc(steps_note)}</p>')
    out.append(steps_table(data))

    has_result = any(sample.table is not None for sample in data.samples)
    no_result_note = f'<p class="note">{_esc(tr("沒有任何完成的樣本，沒有畫圖。"))}</p>'

    out.append(f"<h2>{_esc(tr(_FIG1))}</h2>")
    if has_result:
        comp = composition(data)
        caption = tr(
            "每條是一個樣本，依讀數比例（%）堆疊；各樣本比例加總最高的前 {top} 個物種各一個顏色，"
            "其餘 {other} 個物種併成「其他物種」；N/A、*FILTERED*、*NO HIT* 用灰階或斜線。"
            "資料來源：summary.xlsx 的「{sheet}」。",
            top=min(STACK_TOP_SPECIES, len(data.species)),
            other=comp.other_count,
            sheet=sheet_wide,
        )
        out.append(_figure(stacked_chart(data), caption))
    else:
        out.append(no_result_note)

    out.append(f"<h2>{_esc(tr(_FIG2))}</h2>")
    if not has_result:
        out.append(no_result_note)
    elif not data.species:
        out.append(f'<p class="note">{_esc(tr("沒有任何物種，沒有畫圖。"))}</p>')
    else:
        heatmap, omitted = heatmap_chart(data)
        caption = tr(
            "列是物種（依出現的樣本數、再依總讀數排序），欄是樣本；"
            "深色是代表列讀數 > 0，白色是讀數 0，交叉線是樣本沒有結果。格子不表示讀數多寡，讀數見表。"
            "右側是出現的樣本數。資料來源：summary.xlsx 的「{sheet}」。",
            sheet=sheet_wide,
        )
        if omitted:
            caption += tr(
                "物種共 {total} 個，只畫出現在最多樣本的前 {shown} 個，省略 {omitted} 個；完整的在 summary.xlsx。",
                total=len(data.species),
                shown=HEATMAP_MAX_SPECIES,
                omitted=omitted,
            )
        out.append(_figure(heatmap, caption))

    out.append(f"<h2>{_esc(tr(_FIG3))}</h2>")
    acc = accumulation(data)
    if len(acc.samples) >= 2:
        caption = tr(
            "x 是樣本數，y 是累積的不同物種數（寬表值 > 0 的學名）；"
            "實線依流程的樣本順序累積，虛線是隨機排列 {times} 次（亂數種子 {seed}）的平均。"
            "只計完成的樣本（{count} 個）。資料來源：summary.xlsx 的「{sheet}」。",
            times=ACCUMULATION_PERMUTATIONS,
            seed=ACCUMULATION_SEED,
            count=len(acc.samples),
            sheet=sheet_wide,
        )
        out.append(_figure(accumulation_chart(acc), caption))
    else:
        text = tr(
            "完成的樣本只有 {count} 個，累積曲線至少要兩個樣本，沒有畫圖。", count=len(acc.samples)
        )
        out.append(f'<p class="note">{_esc(text)}</p>')

    out.append(f"<h2>{_esc(sheet_dupe)}</h2>")
    if data.dupes:
        table, omitted_rows = dupe_table(data)
        out.append(
            f'<p class="note">{_esc(next((t for item, t in data.notes() if item == sheet_dupe), ""))}</p>'
        )
        out.append(table)
        if omitted_rows:
            out.append(
                f'<p class="note">{_esc(tr("共 {total} 列，只列前 {shown} 列；完整的在 summary.xlsx 的「{sheet}」。", total=len(data.dupes), shown=DUPE_MAX_ROWS, sheet=sheet_dupe))}</p>'
            )
    else:
        out.append(f'<p class="note">{_esc(tr("沒有同分物種。"))}</p>')

    out.append(f"<h2>{_esc(tr('方法'))}</h2>")
    out.append('<div class="methods">')
    for code, name in LANGUAGES.items():
        out.append(f'<h3>{_esc(name)}</h3><p lang="{"zh-Hant" if code == "zh" else "en"}">')
        out.append(f"{_esc(methods_text(data.facts, code))}</p>")
    out.append("</div>")

    out.append(f"<h2>{_esc(tr('這份報告怎麼讀'))}</h2>")
    notes = "".join(
        f"<tr><th>{_esc(item)}</th><td>{_esc(text)}</td></tr>" for item, text in data.notes()
    )
    out.append(f'<table class="notes"><tbody>{notes}</tbody></table>')
    out.append(f"<h3>{_esc(tr('輸出資料夾裡的檔案'))}</h3>")
    out.append(_files_section())
    out.append("</main></body></html>")
    return "\n".join(out) + "\n"


def write_report(data: Summary, context: ReportContext) -> Path:
    """寫出 report.html (輸出資料夾根目錄); 失敗丟例外, 由 NGSRun.run 轉成提醒"""
    path = context.outputs_dir / REPORT_HTML
    with atomic_target(path) as temp:  # 不留寫到一半的報告
        temp.write_text(render_report(data, context), encoding="utf-8")
    logger.info(tr("已輸出報告：{path}", path=path))
    return path


def write_ngs_report(summary_data: Summary, outputs_dir: Path, started_at: datetime | None) -> Path:
    """NGSRun.run 的掛接點"""
    return write_report(summary_data, ReportContext(started_at, datetime.now(), outputs_dir))
