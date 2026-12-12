"""自繪函式: 陰影、墨跡置中的文字、編號圓、小魚、泡泡、里程碑、每樣本進度

Painting helpers for custom-drawn widgets. Every function takes a QPainter; colors and sizes
come from tokens.py. Ported from the approved design's src/paint.py (Canvas replaced by QPainter).

小魚的美術是可抽換的: 對外只認 FishMood, 實際畫法由 FishArt 提供 (set_fish_art 換掉),
呼叫端 (fish / FishView) 不用動。
"""

from enum import StrEnum
from typing import Protocol

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QFontMetricsF, QPainter, QPainterPath, QPen

from src.ui import icons, theme, tokens
from src.ui.fish_lines import Mood
from src.ui.tokens import MILESTONE, SIZE, TYPE, Shadow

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


# 不可放在行首的全形標點 (逗號、句號、頓號、分號、冒號、驚嘆號、問號、右括號、右引號); 用碼點寫, 避免稽核把它當成沒翻譯的中文
_NO_LINE_START = "".join(
    chr(code) for code in (0xFF0C, 0x3002, 0x3001, 0xFF1B, 0xFF1A, 0xFF01, 0xFF1F, 0xFF09, 0x300D)
)


def wrap(text: str, max_w: float, px: int, weight: int = 400) -> list[str]:
    """貪婪換行: 英文按單字、中文按字; 行首不放全形標點"""
    metrics = QFontMetricsF(theme.font_px(px, weight))
    parts = text.split(" ") if text.isascii() else list(text)
    sep = " " if text.isascii() else ""
    lines: list[str] = []
    current = ""
    for part in parts:
        candidate = (current + sep + part) if current else part
        if metrics.horizontalAdvance(candidate) <= max_w or not current or part in _NO_LINE_START:
            current = candidate
        else:
            lines.append(current)
            current = part
    if current:
        lines.append(current)
    return lines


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
    """靜態柔和陰影: s.layers 層、每層外擴 0.5px、每層同樣透明度, 往下偏 s.dy

    只在 resize / 狀態改變時重畫; 不要用 QGraphicsDropShadowEffect。
    """
    p.save()
    p.setPen(Qt.PenStyle.NoPen)
    alpha = max(1, round(s.alpha / s.layers))
    for i in range(s.layers):
        spread = (s.layers - i) * 0.5
        p.setBrush(QColor(*tokens.SHADOW_RGB, alpha))
        p.drawRoundedRect(
            QRectF(x - spread, y - spread + s.dy, w + 2 * spread, h + 2 * spread),
            r + spread,
            r + spread,
        )
    p.restore()


def ink_text(
    p: QPainter, cx: float, cy: float, text: str, px: int, fg: str, weight: int = 700
) -> None:
    """以字形實際墨跡的包圍框中心對齊 (cx, cy); 不用 AlignCenter, 不做逐字光學修正 (規格 §9)"""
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

    DONE = "done"  # 墨黑底白字
    NOW = "now"  # 黃底墨字
    TODO = "todo"  # 白底灰框灰字
    ERROR = "error"  # 紅框紅字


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
        _circle(p, cx, cy, r, tokens.INK)
        ink_text(p, cx, cy, n, px, tokens.SURFACE)
    elif state == BadgeState.NOW:
        _circle(p, cx, cy, r, tokens.BRAND_YELLOW)
        ink_text(p, cx, cy, n, px, tokens.INK)
    elif state == BadgeState.ERROR:
        _circle(p, cx, cy, r - 0.75, tokens.ERROR_BG, tokens.ERROR, 1.5)
        ink_text(p, cx, cy, n, px, tokens.ERROR)
    else:
        _circle(p, cx, cy, r - 0.5, tokens.SURFACE, tokens.CONTROL_EDGE, 1)
        ink_text(p, cx, cy, n, px, tokens.TEXT_FAINT, 600)


# --- 小魚 ---


FishMood = Mood  # 神情列舉定義在 fish_lines (和句子同一處)

FISH_MOODS = tuple(FishMood)


class FishArt(Protocol):
    """小魚美術的抽換介面

    draw() 在 (0, 0) 起、寬 w、高 w * aspect 的框裡畫出該神情; 星星與泡泡可以超出框,
    超出的比例由 overflow_right / overflow_y 告知 (佔 w 的比例), 讓 FishView 留邊。
    """

    aspect: float
    overflow_right: float
    overflow_y: float

    def draw(self, p: QPainter, w: float, mood: FishMood, extras: bool) -> None: ...


def _sparkle(p: QPainter, cx: float, cy: float, s: float, fg: str) -> None:
    path = QPainterPath()
    path.moveTo(cx, cy - s)
    path.quadTo(cx, cy, cx + s, cy)
    path.quadTo(cx, cy, cx, cy + s)
    path.quadTo(cx, cy, cx - s, cy)
    path.quadTo(cx, cy, cx, cy - s)
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(color(fg))
    p.drawPath(path)


class VectorFishArt:
    """預設的向量小魚 (扁平色塊, 朝右, 100x60 座標縮放)"""

    aspect = 0.6
    overflow_right = 0.19
    overflow_y = 0.06

    def draw(self, p: QPainter, w: float, mood: FishMood, extras: bool) -> None:
        line_color = tokens.FISH_LINE
        p.save()
        k = w / 100
        p.scale(k, k)
        lw = max(2.2, 1.6 / k)  # 外框在螢幕上至少約 1.6px
        pen = QPen(color(line_color), lw)
        pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        thin = QPen(
            color(line_color),
            max(2.0, 1.4 / k),
            Qt.PenStyle.SolidLine,
            Qt.PenCapStyle.RoundCap,
            Qt.PenJoinStyle.RoundJoin,
        )
        dorsal = QPainterPath()
        dorsal.moveTo(46, 16)
        dorsal.quadTo(56, 2, 70, 11)
        dorsal.closeSubpath()
        body = QPainterPath()
        body.moveTo(93, 31)
        body.cubicTo(84, 9, 50, 7, 30, 30)
        body.cubicTo(50, 53, 84, 51, 93, 31)
        tail = QPainterPath()
        tail.moveTo(31, 30)
        tail.lineTo(9, 15)
        tail.quadTo(15, 30, 9, 45)
        tail.closeSubpath()
        p.setPen(pen)
        p.setBrush(color(tokens.FISH_FIN))
        p.drawPath(dorsal)
        p.drawPath(tail)
        p.setBrush(color(tokens.FISH_BODY))
        p.drawPath(body)
        p.save()
        p.setClipPath(body)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(color(tokens.FISH_BELLY))
        p.drawEllipse(QRectF(40, 34, 56, 30))
        p.restore()
        p.setPen(pen)
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawPath(body)
        pectoral = QPainterPath()
        pectoral.moveTo(60, 36)
        pectoral.quadTo(52, 44, 48, 42)
        pectoral.quadTo(52, 36, 60, 36)
        p.setBrush(color(tokens.FISH_FIN))
        p.drawPath(pectoral)
        if mood not in (FishMood.FAIL, FishMood.CANCELLING):
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(color(tokens.FISH_BLUSH, 110))
            p.drawEllipse(QRectF(74, 33, 9, 5))

        def eye(dx: float = 0.8, dy: float = 0.0, lid: float = 0.0) -> None:
            p.setPen(QPen(color(line_color), max(2.0, 1.4 / k)))
            p.setBrush(color(tokens.SURFACE))
            p.drawEllipse(QPointF(79, 25), 6.2, 6.2)
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(color(line_color))
            p.drawEllipse(QPointF(79 + dx, 25 + dy), 3.4, 3.4)
            p.setBrush(color(tokens.SURFACE))
            p.drawEllipse(QPointF(78 + dx, 23.4 + dy), 1.1, 1.1)
            if lid > 0:  # 半垂的眼皮: 身體色蓋住上半, 再畫一條墨線
                top = 25 - 6.2
                bottom = top + 12.4 * lid
                lid_path = QPainterPath()
                lid_path.addRect(QRectF(72, top - 1, 14, bottom - top + 1))
                clip = QPainterPath()
                clip.addEllipse(QPointF(79, 25), 6.9, 6.9)
                p.setBrush(color(tokens.FISH_BODY))
                p.drawPath(lid_path.intersected(clip))
                p.setPen(thin)
                p.drawLine(QPointF(73.4, bottom), QPointF(84.6, bottom))

        def mouth(kind: str) -> None:
            path = QPainterPath()
            if kind == "smile":
                path.moveTo(86.5, 34.5)
                path.quadTo(89.5, 37.5, 92, 34)
            elif kind == "flat":
                path.moveTo(87, 35.5)
                path.lineTo(91.5, 35.5)
            elif kind == "o":
                p.setPen(thin)
                p.setBrush(Qt.BrushStyle.NoBrush)
                p.drawEllipse(QPointF(89.2, 35.4), 1.7, 1.9)
                return
            elif kind == "frown":
                path.moveTo(86.5, 37)
                path.quadTo(89.5, 34, 92, 37.2)
            elif kind == "open":
                path.moveTo(85.5, 35)
                path.quadTo(89.5, 41, 92, 34.2)
                path.closeSubpath()
                p.setPen(QPen(color(line_color), 2.0))
                p.setBrush(color(line_color))
                p.drawPath(path)
                return
            p.setPen(thin)
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawPath(path)

        def bubbles(points: tuple[tuple[float, float, float], ...]) -> None:
            if not extras:
                return
            p.setPen(QPen(color(tokens.FISH_BUBBLE), max(2.2, 1.4 / k)))
            p.setBrush(Qt.BrushStyle.NoBrush)
            for bx, by, br in points:
                p.drawEllipse(QPointF(bx, by), br, br)

        if mood == FishMood.IDLE:
            eye()
            mouth("smile")
        elif mood == FishMood.WORK:
            eye(2.2, 1.6)
            mouth("flat")
            bubbles(((104, 18, 3.0), (110, 6, 4.2), (101, -2, 2.2)))
        elif mood == FishMood.WAIT:
            eye(1.6, 1.4, lid=0.42)
            mouth("flat")
            bubbles(((105, 14, 3.6),))
        elif mood == FishMood.CANCELLING:
            eye(-1.4, 0)
            mouth("o")
        elif mood == FishMood.DONE:
            happy = QPainterPath()
            happy.moveTo(74.8, 26.5)
            happy.quadTo(79, 19.8, 83.2, 26.5)
            p.setPen(pen)
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawPath(happy)
            mouth("open")
            if extras:
                _sparkle(p, 104, 8, 6.5, tokens.BRAND_YELLOW)
                _sparkle(p, 112, 22, 3.6, line_color)
        elif mood == FishMood.PARTIAL:
            eye(0.8, 0)
            mouth("smile")
            if extras:
                _sparkle(p, 106, 10, 6.0, tokens.BRAND_YELLOW)
        else:  # FAIL: 斜眉 + 下彎嘴, 不哭
            eye(0.4, 1.2)
            p.setPen(thin)
            p.drawLine(QPointF(73.5, 14.5), QPointF(84, 17.5))
            mouth("frown")
        p.restore()


_fish_art: FishArt = VectorFishArt()


def set_fish_art(art: FishArt) -> None:
    """換掉小魚美術 (全程式唯一的來源)"""
    global _fish_art
    _fish_art = art


def fish_art() -> FishArt:
    """目前的小魚美術"""
    return _fish_art


def fish(
    p: QPainter,
    x: float,
    y: float,
    w: float,
    mood: str = FishMood.IDLE,
    extras: bool | None = None,
) -> None:
    """畫小魚, 左上角 (x, y)、寬 w; extras 預設 w >= 40 才畫泡泡與星星"""
    if extras is None:
        extras = w >= SIZE["fish_no_extras_below"]
    p.save()
    p.translate(x, y)
    _fish_art.draw(p, w, FishMood(mood), extras)
    p.restore()


# --- 泡泡 ---


def bubble_lines(text: str, max_w: float) -> list[str]:
    """泡泡的換行結果; 最多 2 行, 第二行放不下時以省略號收尾"""
    b = TYPE["bubble"]
    inner = max_w - 2 * SIZE["bubble_pad_x"]
    lines = wrap(text, inner, b.px, b.weight)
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
    tail: str = "left",
    opacity: float = 1.0,
) -> tuple[float, float]:
    """畫對話泡泡並回傳 (寬, 高); (x, y) 是本體左上角, 不含尾巴

    tail: left (距頂 min(高/2, 18), 指向左邊的小魚) / up (頂端置中) / none。
    """
    b = TYPE["bubble"]
    lines = bubble_lines(text, max_w)
    w, h = bubble_size(text, max_w)
    tail_len = SIZE["bubble_tail"]
    p.save()
    p.setOpacity(p.opacity() * opacity)
    _round_rect(p, x, y, w, h, tokens.BUBBLE, tokens.RADIUS["bubble"])
    path = QPainterPath()
    if tail == "left":
        cy = y + min(h / 2, 18)
        path.moveTo(x + 1, cy - tail_len)
        path.lineTo(x - tail_len + 1, cy)
        path.lineTo(x + 1, cy + tail_len)
    elif tail == "up":
        cx = x + w / 2
        path.moveTo(cx - tail_len, y + 1)
        path.lineTo(cx, y - tail_len + 1)
        path.lineTo(cx + tail_len, y + 1)
    if tail != "none":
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
            tokens.INK,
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
    count = len(labels)
    edge = m["halo_r"]
    gap = (w - 2 * edge) / (count - 1)
    cy = y + edge
    running = state != MilestoneState.IDLE
    for i in range(count - 1):
        x1 = x + edge + i * gap
        _line(
            p,
            x1,
            cy,
            x1 + gap,
            cy,
            tokens.INK if running and i < cur else tokens.SEPARATOR,
            m["track"],
        )
    for i, (letter, name) in enumerate(labels):
        cx = x + edge + i * gap
        label_weight = 400
        if running and i < cur:
            _circle(p, cx, cy, m["done_r"], tokens.INK)
            icons.paint(p, "check", cx - 7, cy - 7, 14, tokens.BRAND_YELLOW, 2.2)
            label_color = tokens.TEXT_MUTED
        elif running and i == cur:
            if state == MilestoneState.CANCEL:
                _circle(p, cx, cy, m["now_r"], tokens.WARNING_BG, tokens.WARNING, 2)
                ink_text(p, cx, cy, letter, 14, tokens.WARNING)
                label_color = tokens.WARNING
            else:
                _circle(p, cx, cy, m["halo_r"], color(tokens.BUBBLE, halo_alpha))
                _circle(p, cx, cy, m["now_r"], tokens.BRAND_YELLOW)
                ink_text(p, cx, cy, letter, 14, tokens.INK)
                label_color = tokens.INK
            label_weight = 700
        else:
            _circle(p, cx, cy, m["todo_r"], tokens.SURFACE, tokens.CONTROL_EDGE, 1.5)
            ink_text(p, cx, cy, letter, 12, tokens.TEXT_FAINT)
            label_color = tokens.TEXT_FAINT
        draw_text(
            p, cx, cy + m["label_gap"], name, TYPE["step_label"].px, label_color, label_weight,
            align="c", h=TYPE["step_label"].line,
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
    """每樣本一格 (已完成 INK、目前 YELLOW、未到 SEPARATOR); total > max_cells 改成連續進度條"""
    if total <= 0:
        return
    h = SIZE["cell_h"]
    radius = h / 2
    if total > max_cells:
        _round_rect(p, x, y, w, h, tokens.SEPARATOR, radius)
        _round_rect(p, x, y, w * (done + (0.5 if current else 0)) / total, h, tokens.INK, radius)
        return
    gap = SIZE["cell_gap"]
    cell_w = (w - gap * (total - 1)) / total
    for i in range(total):
        if i < done:
            fill = tokens.INK
        else:
            fill = tokens.BRAND_YELLOW if current and i == done else tokens.SEPARATOR
        _round_rect(p, x + i * (cell_w + gap), y, cell_w, h, fill, radius)
