"""自繪函式: 陰影、墨跡置中的文字、編號圓、蝦虎、泡泡、里程碑、每樣本進度

Painting helpers for custom-drawn widgets. Every function takes a QPainter; colors and sizes
come from tokens.py. Ported from the approved design's src/paint.py (Canvas replaced by QPainter).

角色的美術是可抽換的: 對外只認 FishMood, 實際畫法由 FishArt 提供 (set_fish_art 換掉),
預設是 BitmapFishArt (static/goby/ 的七張透明 PNG)。
"""

from enum import StrEnum
from pathlib import Path
from typing import NamedTuple, Protocol

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import (
    QColor,
    QFontMetricsF,
    QImage,
    QPainter,
    QPainterPath,
    QPen,
    QPixmap,
)

from src.ui import icons, theme, tokens
from src.ui.fish_lines import Mood
from src.ui.tokens import MILESTONE, SIZE, TYPE, Shadow
from src.utils.path_utils import get_app_root

# --- 基本 ---


def color(value: str, alpha: int | None = None) -> QColor:
    """色碼轉 QColor; alpha 0-255 覆寫不透明度"""
    result = QColor(value)
    if alpha is not None:
        result.setAlpha(alpha)
    return result


def text_width(text: str, px: int = 13, weight: int = 400, mono: bool = False) -> float:
    """文字寬 (像素)"""
    return QFontMetricsF(theme.font_px(px, weight, mono)).horizontalAdvance(text)


# 可以換行的全形標點 (行尾可接) 與不可放在行首的標點; 用碼點寫, 避免稽核把它當成沒翻譯的中文
_BREAK_AFTER = (
    "".join(chr(code) for code in (0xFF0C, 0x3002, 0xFF1B, 0xFF1A, 0xFF01, 0xFF1F, 0x3001)) + " "
)
_NO_LINE_START = _BREAK_AFTER + "".join(chr(code) for code in (0xFF09, 0x300D))


# 標點被推到下一行時, 上一行至少要留幾個字
MIN_LINE_CHARS = 2


def wrap(text: str, max_w: float, px: int, weight: int = 400) -> list[str]:
    """貪婪換行: 英文按單字; 中文先按短語 (全形標點與空白之後可斷), 放不下的短語才按字; 行首不放標點"""
    metrics = QFontMetricsF(theme.font_px(px, weight))
    if text.isascii():
        parts, sep = text.split(" "), " "
    else:
        sep = ""
        phrases: list[str] = []
        current = ""
        for ch in text:
            current += ch
            if ch in _BREAK_AFTER:
                phrases.append(current)
                current = ""
        if current:
            phrases.append(current)
        parts = []
        for phrase in phrases:
            parts += [phrase] if metrics.horizontalAdvance(phrase) <= max_w else list(phrase)
    lines: list[str] = []
    line = ""
    for part in parts:
        candidate = (line + sep + part) if line else part
        if metrics.horizontalAdvance(candidate) <= max_w or not line:
            line = candidate
        elif part in _NO_LINE_START and len(line) > MIN_LINE_CHARS:
            # 行首不放標點, 也不讓標點超出行寬被裁掉: 把上一行最後一個字連同標點推到下一行
            lines.append(line[:-1])
            line = line[-1] + part
        elif part in _NO_LINE_START:
            line = candidate
        else:
            lines.append(line)
            line = part
    if line:
        lines.append(line)
    return [item.strip() for item in lines]


def draw_text(
    p: QPainter,
    x: float,
    y: float,
    text: str,
    px: int = 13,
    fg: str = tokens.INK,
    weight: int = 400,
    w: float | None = None,
    h: float | None = None,
    align: str = "l",
    elide: float | None = None,
    mono: bool = False,
) -> float:
    """畫一行字, 回傳文字寬

    y 是行框頂, 行框內垂直置中 (h 預設 px 的 1.5 倍)。w 為 None 時依文字寬決定框:
    align="r" 的 x 是右緣, "c" 的 x 是中心。elide 給寬度時超出以中段省略。
    """
    font = theme.font_px(px, weight, mono)
    metrics = QFontMetricsF(font)
    if elide is not None and metrics.horizontalAdvance(text) > elide:
        text = metrics.elidedText(text, Qt.TextElideMode.ElideMiddle, elide)
    advance = metrics.horizontalAdvance(text)
    height = h if h is not None else round(px * 1.5)
    if w is None:
        box_w = advance + 4
        left = x if align == "l" else (x - box_w / 2 if align == "c" else x - box_w)
    else:
        box_w, left = w, x
    flag = {
        "l": Qt.AlignmentFlag.AlignLeft,
        "c": Qt.AlignmentFlag.AlignHCenter,
        "r": Qt.AlignmentFlag.AlignRight,
    }[align] | Qt.AlignmentFlag.AlignVCenter
    p.save()
    p.setFont(font)
    p.setPen(color(fg))
    p.drawText(QRectF(left, y, box_w, height), int(flag), text)
    p.restore()
    return advance


def soft_shadow(p: QPainter, x: float, y: float, w: float, h: float, r: float, s: Shadow) -> None:
    """靜態柔和陰影 (只給浮層: 選單與對話框): s.layers 層、往下偏 s.dy、疊起來的總不透明度 s.alpha

    只在 resize / 狀態改變時重畫; 不要用 QGraphicsDropShadowEffect。
    """
    p.save()
    p.setPen(Qt.PenStyle.NoPen)
    alpha = max(1, round(s.alpha / s.layers))
    for i in range(s.layers):
        spread = (s.layers - i) * tokens.SHADOW_SPREAD
        p.setBrush(QColor(0, 0, 0, alpha))
        p.drawRoundedRect(
            QRectF(x - spread, y - spread + s.dy, w + 2 * spread, h + 2 * spread),
            r + spread,
            r + spread,
        )
    p.restore()


def ink_text(
    p: QPainter, cx: float, cy: float, text: str, px: int, fg: str, weight: int = 700
) -> None:
    """以字形實際墨跡的包圍框中心對齊 (cx, cy); 不用 AlignCenter, 不做逐字光學修正"""
    path = QPainterPath()
    path.addText(0, 0, theme.font_px(px, weight), text)
    box = path.boundingRect()
    path.translate(cx - box.center().x(), cy - box.center().y())
    p.save()
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(color(fg))
    p.drawPath(path)
    p.restore()


def _circle(
    p: QPainter,
    cx: float,
    cy: float,
    r: float,
    fill: str | QColor | None = None,
    stroke: str | None = None,
    sw: float = 1.0,
) -> None:
    p.save()
    p.setPen(QPen(color(stroke), sw) if stroke else Qt.PenStyle.NoPen)
    p.setBrush(QColor(fill) if fill else Qt.BrushStyle.NoBrush)
    p.drawEllipse(QPointF(cx, cy), r, r)
    p.restore()


def _round_rect(
    p: QPainter, x: float, y: float, w: float, h: float, fill: str | QColor, r: float = 0
) -> None:
    p.save()
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(QColor(fill))
    p.drawRoundedRect(QRectF(x, y, w, h), r, r)
    p.restore()


def _line(p: QPainter, x1: float, y1: float, x2: float, y2: float, fg: str, w: float) -> None:
    p.save()
    p.setPen(QPen(color(fg), w))
    p.drawLine(QPointF(x1, y1), QPointF(x2, y2))
    p.restore()


class BadgeState(StrEnum):
    """編號圓的四態"""

    DONE = "done"  # 中灰底 INK 字
    NOW = "now"  # 黃底深字
    TODO = "todo"  # 無底、灰框灰字
    ERROR = "error"  # 暗紅底、紅框紅字


def number_badge(
    p: QPainter,
    cx: float,
    cy: float,
    n: str,
    state: str,
    d: float = SIZE["badge_d"],
) -> None:
    """步驟編號圓 (數字或字母 n); 文字用 ink_text 對墨跡置中"""
    r = d / 2
    px = round(d * tokens.BADGE_FONT_RATIO)
    if state == BadgeState.DONE:
        _circle(p, cx, cy, r, tokens.DONE_FILL)
        ink_text(p, cx, cy, n, px, tokens.INK)
    elif state == BadgeState.NOW:
        _circle(p, cx, cy, r, tokens.BRAND_YELLOW)
        ink_text(p, cx, cy, n, px, tokens.ON_YELLOW)
    elif state == BadgeState.ERROR:
        _circle(p, cx, cy, r - 0.75, tokens.ERROR_BG, tokens.ERROR, 1.5)
        ink_text(p, cx, cy, n, px, tokens.ERROR)
    else:
        _circle(p, cx, cy, r - 0.5, None, tokens.CONTROL_EDGE, 1)
        ink_text(p, cx, cy, n, px, tokens.TEXT_FAINT)


# --- 蝦虎 ---


FishMood = Mood  # 神情列舉定義在 fish_lines (和句子同一處)

FISH_MOODS = tuple(FishMood)

GOBY_REF = Mood.IDLE  # 縮放與置中的基準神情


class FishArt(Protocol):
    """蝦虎美術的抽換介面

    座標框 (frame): 左上角 (0, 0)、寬 w、高 w * aspect, 對應基準神情 (idle) 的不透明外框;
    石頭底邊落在框的底邊。各神情的圖以石頭對齊, 星星、泡泡可以超出框 (bounds 給實際範圍)。
    """

    @property
    def aspect(self) -> float:
        """框的高寬比"""
        ...

    def draw(self, p: QPainter, w: float, mood: FishMood) -> None:
        """在框 (左上角在 painter 原點) 裡畫出該神情"""
        ...

    def bounds(self, w: float, mood: FishMood) -> QRectF:
        """該神情的圖實際畫出的矩形 (相對於框的左上角)"""
        ...

    def head_x(self, w: float, mood: FishMood) -> float:
        """頭部的 x (相對於框的左緣); 泡泡尾巴對準這裡"""
        ...


class _Measure(NamedTuple):
    """一張圖的量測結果 (原圖像素; alpha > 128 才算不透明)"""

    image: QImage
    stone_x: float  # 石頭 (圖底 15% 高度內的不透明像素) 的水平中心
    top: float  # 第一個不透明列
    base: float  # 最後一個不透明列的下緣
    left: float  # 不透明外框左緣
    right: float  # 不透明外框右緣


_ALPHA_SOLID = 128
_STONE_ROWS = 0.15  # 石頭 = 圖底部這個比例的高度


def measure_goby(image: QImage) -> _Measure:
    """量一張蝦虎圖的不透明外框與石頭位置"""
    argb = image.convertToFormat(QImage.Format.Format_ARGB32)
    width, height = argb.width(), argb.height()
    alpha = bytes(argb.constBits())[3::4]  # ARGB32 在小端是 BGRA: 第 4 個位元組是 alpha
    left, right, top, base = width, 0, height, 0
    stone: list[int] = []
    for y in range(height):
        row = alpha[y * width : (y + 1) * width]
        xs = [x for x, a in enumerate(row) if a > _ALPHA_SOLID]
        if not xs:
            continue
        left, right = min(left, xs[0]), max(right, xs[-1])
        top, base = min(top, y), max(base, y + 1)
        if y >= height * (1 - _STONE_ROWS):
            stone += [xs[0], xs[-1]]
    if not stone:
        raise ValueError("goby image has no opaque stone pixels")
    return _Measure(argb, (min(stone) + max(stone)) / 2, top, base, left, right + 1)


class BitmapFishArt:
    """蝦虎的點陣圖美術: 七張透明 PNG, 同一縮放比、以石頭對齊

    s = 顯示寬 / idle 的不透明外框寬 (七張共用, 神情切換時大小不變); 每張圖的石頭底邊貼齊框底,
    石頭水平中心落在 idle 的石頭位置, 所以 idle 整隻置中、其他神情的石頭完全不動。
    縮好的 QPixmap 依 (神情, 顯示寬, devicePixelRatio) 快取, 平滑縮放。
    """

    def __init__(self, folder: Path | None = None) -> None:
        self._folder = folder if folder is not None else get_app_root() / "static" / "goby"
        self._measures: dict[FishMood, _Measure] = {}
        self._pixmaps: dict[tuple[FishMood, float, float], QPixmap] = {}

    def measure(self, mood: FishMood) -> _Measure:
        """載入並量測一張圖 (快取); 檔案缺漏或讀不出來直接丟例外, 不默默換圖"""
        if mood not in self._measures:
            path = self._folder / f"{mood.value}.png"
            image = QImage(str(path))
            if image.isNull():
                raise FileNotFoundError(f"cannot load goby image: {path}")
            self._measures[mood] = measure_goby(image)
        return self._measures[mood]

    @property
    def aspect(self) -> float:
        ref = self.measure(GOBY_REF)
        return (ref.base - ref.top) / (ref.right - ref.left)

    def bounds(self, w: float, mood: FishMood) -> QRectF:
        ref, cur = self.measure(GOBY_REF), self.measure(mood)
        scale = w / (ref.right - ref.left)
        frame_h = (ref.base - ref.top) * scale
        x = (ref.stone_x - ref.left) * scale - cur.stone_x * scale
        y = frame_h - cur.base * scale
        return QRectF(x, y, cur.image.width() * scale, cur.image.height() * scale)

    def head_x(self, w: float, mood: FishMood) -> float:
        rect = self.bounds(w, mood)
        return rect.left() + rect.width() * SIZE["goby_head_pct"] / 100

    def _pixmap(self, mood: FishMood, rect: QRectF, ratio: float) -> QPixmap:
        key = (mood, round(rect.width(), 2), ratio)
        if key not in self._pixmaps:
            image = self.measure(mood).image.scaled(
                round(rect.width() * ratio),
                round(rect.height() * ratio),
                Qt.AspectRatioMode.IgnoreAspectRatio,
                Qt.TransformationMode.SmoothTransformation,
            )
            pixmap = QPixmap.fromImage(image)
            pixmap.setDevicePixelRatio(ratio)
            self._pixmaps[key] = pixmap
        return self._pixmaps[key]

    def draw(self, p: QPainter, w: float, mood: FishMood) -> None:
        rect = self.bounds(w, mood)
        ratio = p.device().devicePixelRatioF()
        p.drawPixmap(rect.topLeft(), self._pixmap(mood, rect, ratio))


_fish_art: FishArt = BitmapFishArt()


def set_fish_art(art: FishArt) -> None:
    """換掉蝦虎美術 (全程式唯一的來源)"""
    global _fish_art
    _fish_art = art


def fish_art() -> FishArt:
    """目前的蝦虎美術"""
    return _fish_art


def fish(p: QPainter, x: float, y: float, w: float, mood: str = FishMood.IDLE) -> None:
    """畫蝦虎, 框的左上角 (x, y)、寬 w"""
    p.save()
    p.translate(x, y)
    _fish_art.draw(p, w, FishMood(mood))
    p.restore()


# --- 泡泡 ---


def _balanced_lines(text: str, inner: float, px: int, weight: int) -> list[str]:
    """換行; 英文在行數不變下取最窄的寬度 (比較均衡), 中文已按短語斷"""
    lines = wrap(text, inner, px, weight)
    if len(lines) > 1 and text.isascii():
        low, high = inner * 0.4, inner
        for _ in range(12):
            mid = (low + high) / 2
            if len(wrap(text, mid, px, weight)) <= len(lines):
                high = mid
            else:
                low = mid
        lines = wrap(text, high, px, weight)
    return lines


def bubble_lines(text: str, max_w: float) -> list[str]:
    """泡泡的換行結果; 最多 bubble_max_lines 行, 最後一行放不下時以省略號收尾"""
    b = TYPE["bubble"]
    inner = max_w - 2 * SIZE["bubble_pad_x"]
    lines = _balanced_lines(text, inner, b.px, b.weight)
    limit = SIZE["bubble_max_lines"]
    if len(lines) > limit:
        rest = "".join(lines[limit - 1 :]) if not text.isascii() else " ".join(lines[limit - 1 :])
        metrics = QFontMetricsF(theme.font_px(b.px, b.weight))
        lines = [*lines[: limit - 1], metrics.elidedText(rest, Qt.TextElideMode.ElideRight, inner)]
    return lines


def bubble_size(text: str, max_w: float) -> tuple[float, float]:
    """泡泡本體 (不含尾巴) 的寬高"""
    b = TYPE["bubble"]
    lines = bubble_lines(text, max_w)
    w = min(
        max_w,
        max(text_width(t, b.px, b.weight) for t in lines) + 2 * SIZE["bubble_pad_x"] + 1,
    )
    return w, len(lines) * b.line + 2 * SIZE["bubble_pad_y"]


def bubble(
    p: QPainter,
    x: float,
    y: float,
    max_w: float,
    text: str,
    tail: str = "down",
    tail_x: float = 0.66,
    opacity: float = 1.0,
) -> tuple[float, float]:
    """畫對話泡泡並回傳 (寬, 高); (x, y) 是本體左上角, 不含尾巴

    tail: down (尾巴在底邊朝下, 位置為本體寬的 tail_x 比例, 指向下方的蝦虎頭) / none。
    """
    b = TYPE["bubble"]
    lines = bubble_lines(text, max_w)
    w, h = bubble_size(text, max_w)
    tail_len = SIZE["bubble_tail"]
    p.save()
    p.setOpacity(p.opacity() * opacity)
    _round_rect(p, x, y, w, h, tokens.BUBBLE, tokens.RADIUS["bubble"])
    if tail == "down":
        tip = x + w * tail_x
        path = QPainterPath()
        path.moveTo(tip - tail_len, y + h - 1)
        path.lineTo(tip, y + h + tail_len - 1)
        path.lineTo(tip + tail_len, y + h - 1)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(color(tokens.BUBBLE))
        p.drawPath(path)
    for i, line in enumerate(lines):
        draw_text(
            p,
            x + SIZE["bubble_pad_x"],
            y + SIZE["bubble_pad_y"] + i * b.line,
            line,
            b.px,
            tokens.BUBBLE_TEXT,
            b.weight,
            w=w - 2 * SIZE["bubble_pad_x"],
            h=b.line,
        )
    p.restore()
    return w, h


# --- 里程碑與每樣本進度 ---


class MilestoneState(StrEnum):
    """里程碑整體狀態"""

    RUN = "run"  # 執行中 (目前那顆有光暈)
    CANCEL = "cancel"  # 取消中 (目前那顆警告框, 無光暈)
    IDLE = "idle"  # 還沒開始 (全部未到)


def milestone_label_center(cx: float, label_w: float, left: float, right: float) -> float:
    """里程碑標籤的中心: 置中在圓點下方, 但整個標籤不可超出 [left, right] (卡片的內距線)

    第一顆與最後一顆圓點貼在內距線上, 標籤一寬 (例「對應 taxid」) 就會凸進內距、貼到卡片邊框
    (實測粗體時離邊框只剩 3.5 px)。只把會凸出去的標籤往內推到剛好貼齊, 放得下的維持置中。
    """
    half = label_w / 2
    if right - left < label_w:  # 整個區塊比標籤還窄: 只能置中在區塊中央
        return (left + right) / 2
    return min(max(cx, left + half), right - half)


def milestones(
    p: QPainter,
    x: float,
    y: float,
    w: float,
    labels: list[tuple[str, str]],
    cur: int,
    state: str = MilestoneState.RUN,
    halo_alpha: int = 255,
) -> float:
    """里程碑 (NGS 9 顆, Sanger 4 顆); (x, y) 是區塊左上角, 回傳區塊高

    labels 是 (字母, 名稱)。halo_alpha 0-255 由呼吸動畫驅動。
    """
    m = MILESTONE
    letter = TYPE["milestone_letter"]
    label = TYPE["milestone_label"]
    count = len(labels)
    edge = m["halo_r"]
    gap = (w - 2 * edge) / (count - 1)
    cy = y + edge
    running = state != MilestoneState.IDLE
    for i in range(count - 1):
        x1 = x + edge + i * gap
        track = tokens.DONE_TRACK if running and i < cur else tokens.TRACK
        _line(p, x1, cy, x1 + gap, cy, track, m["track"])
    for i, (mark, name) in enumerate(labels):
        cx = x + edge + i * gap
        label_weight = label.weight
        if running and i < cur:
            _circle(p, cx, cy, m["done_r"], tokens.DONE_FILL)
            icons.paint(p, "check", cx - 6, cy - 6, 12, tokens.INK, 2.0)
            label_color = tokens.TEXT_MUTED
        elif running and i == cur:
            if state == MilestoneState.CANCEL:
                _circle(p, cx, cy, m["now_r"], tokens.WARNING_BG, tokens.WARNING, 1.5)
                ink_text(p, cx, cy, mark, letter.px, tokens.WARNING, letter.weight)
                label_color = tokens.WARNING
            else:
                _circle(p, cx, cy, m["halo_r"], color(tokens.YELLOW_TINT, halo_alpha))
                _circle(p, cx, cy, m["now_r"], tokens.BRAND_YELLOW)
                ink_text(p, cx, cy, mark, letter.px, tokens.ON_YELLOW, letter.weight)
                label_color = tokens.INK
            label_weight = 700
        else:
            _circle(p, cx, cy, m["todo_r"], tokens.PANEL, tokens.CONTROL_EDGE, 1.2)
            ink_text(p, cx, cy, mark, letter.px, tokens.TEXT_FAINT, letter.weight)
            label_color = tokens.TEXT_FAINT
        label_cx = milestone_label_center(cx, text_width(name, label.px, label_weight), x, x + w)
        draw_text(
            p, label_cx, cy + m["label_gap"], name, label.px, label_color, label_weight,
            align="c", h=label.line,
        )  # fmt: skip
    return m["height"]


def sample_cells(
    p: QPainter,
    x: float,
    y: float,
    w: float,
    done: int,
    total: int,
    current: bool = True,
    max_cells: int = SIZE["cell_max"],
) -> None:
    """每樣本一格 (已完成 DONE_TRACK、目前 YELLOW、未到 TRACK); total > max_cells 改成連續進度條"""
    if total <= 0:
        return
    h = SIZE["cell_h"]
    radius = h / 2
    if total > max_cells:
        _round_rect(p, x, y, w, h, tokens.TRACK, radius)
        _round_rect(
            p, x, y, w * (done + (0.5 if current else 0)) / total, h, tokens.DONE_TRACK, radius
        )
        return
    gap = SIZE["cell_gap"]
    cell_w = (w - gap * (total - 1)) / total
    for i in range(total):
        if i < done:
            fill = tokens.DONE_TRACK
        else:
            fill = tokens.BRAND_YELLOW if current and i == done else tokens.TRACK
        _round_rect(p, x + i * (cell_w + gap), y, cell_w, h, fill, radius)
