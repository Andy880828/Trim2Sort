"""圖示: 16x16 格、1.5px 線、圓端, 以 SVG path 儲存, 依指定顏色用 QSvgRenderer 繪製

Icons stored as SVG paths and rendered in the requested color at the screen's pixel density.

不使用 Unicode 符號當圖示。新介面用到的圖示 (規格 §2-§10) 與舊名稱並存; 舊名稱隨舊介面移除時再刪。
"""

from functools import lru_cache

from PySide6.QtCore import QByteArray, QRectF, Qt
from PySide6.QtGui import QGuiApplication, QIcon, QImage, QPainter, QPixmap
from PySide6.QtSvg import QSvgRenderer

from src.ui import tokens

# 圖示名稱 → SVG path (viewBox 0 0 16 16)
ICON_PATHS: dict[str, str] = {
    "ngs": "M2 5.5h9M5 10.5h9M11 5.5l-1.5-1.5M5 10.5l1.5 1.5",  # 左欄 NGS (兩條配對讀序)
    "sanger": "M1.5 12c1.5 0 1.5-7 3-7s1.5 7 3 7 1.5-4 3-4 1.5 4 3 4",  # 左欄 Sanger (層析峰)
    "file": "M4 2h5l3 3v9H4zM9 2v3h3",  # 開啟檔案
    "check": "M3.5 8.5l3 3 6-7",  # 回饋 OK
    "cross": "M4 4l8 8M12 4l-8 8",  # 回饋錯誤、關閉橫幅
    "alert": "M8 2.5l6 11H2zM8 7v3M8 11.8v.2",  # 警告
    "chevron": "M6 4l4 4-4 4",  # 展開 (朝右; 已展開時旋轉 90 度)
    "log": "M3 4h10M3 8h10M3 12h6",  # Log 開關、列按鈕
    # --- 第二版圖示 (規格 §2-§10) ---
    "folder": "M1.75 3.5H6l1.5 1.5h6.75v7.75H1.75z",  # 資料夾、結果路徑
    "sliders": (
        "M2 5h6.1M11.9 5H14M2 11h2.1M7.9 11H14"
        "M12 5a1.9 1.9 0 1 0-3.8 0a1.9 1.9 0 1 0 3.8 0"
        "M7.9 11a1.9 1.9 0 1 0-3.8 0a1.9 1.9 0 1 0 3.8 0"
    ),  # 參數 (滑桿; 圓圈處線斷開, 不需底色)
    "table": (
        "M3.6 2.5h8.8A1.6 1.6 0 0 1 14 4.1v7.8a1.6 1.6 0 0 1-1.6 1.6H3.6A1.6 1.6 0 0 1 2 11.9V4.1"
        "A1.6 1.6 0 0 1 3.6 2.5zM2 6.5h12M6.5 6.5v7"
    ),  # 中文名對照表
    "help": (
        "M14.5 8a6.5 6.5 0 1 1-13 0a6.5 6.5 0 1 1 13 0z"
        "M6.1 6.3C6.1 5 7 4.4 8 4.4C9.1 4.4 9.9 5.1 9.9 6C9.9 7.3 8 7.5 8 9"
    ),  # 使用說明 (問號)
    "globe": (
        "M14.5 8a6.5 6.5 0 1 1-13 0a6.5 6.5 0 1 1 13 0z"
        "M10.7 8a2.7 6.5 0 1 1-5.4 0a2.7 6.5 0 1 1 5.4 0zM1.5 8h13"
    ),  # 語言
    "more": "",  # 更多 (三點, 只有 dots)
    "warn": "M8 2l6.6 11.6H1.4zM8 6.3v3.1",  # 警告 (另有一點)
    "x": "M4 4l8 8M12 4l-8 8",  # 關閉
    "xcircle": "M14.5 8a6.5 6.5 0 1 1-13 0a6.5 6.5 0 1 1 13 0zM5.7 5.7l4.6 4.6M10.3 5.7l-4.6 4.6",  # 錯誤
    "minuscircle": "M14.5 8a6.5 6.5 0 1 1-13 0a6.5 6.5 0 1 1 13 0zM5.2 8h5.6",  # 沒有結果
    "info": "M14.5 8a6.5 6.5 0 1 1-13 0a6.5 6.5 0 1 1 13 0zM8 7.3v3.9",  # 資訊 (另有一點)
    "clock": "M14.5 8a6.5 6.5 0 1 1-13 0a6.5 6.5 0 1 1 13 0zM8 4.6V8l2.4 1.6",  # 已執行時間
    "chev_r": "M6 3.5l4.5 4.5L6 12.5",  # 右箭頭
    "chev_d": "M3.5 6L8 10.5L12.5 6",  # 下箭頭
    "chev_u": "M3.5 10L8 5.5L12.5 10",  # 上箭頭
    "updown": "M5 6l3-3l3 3M5 10l3 3l3-3",  # 下拉 (上下箭頭)
    "open": "M9 2.5h4.5V7M13.5 2.5l-6 6M11.5 9.5v4h-9v-9h4",  # 開啟 (外連)
    "copy": "M7 5.5h6a1.5 1.5 0 0 1 1.5 1.5v6A1.5 1.5 0 0 1 13 14.5H7A1.5 1.5 0 0 1 5.5 13V7A1.5 1.5 0 0 1 7 5.5zM2.5 10.5v-8h8",  # 複製
    "flask": "M6 1.75h4M6.75 1.75V6L2.5 13h11L9.25 6V1.75M4.4 10h7.2",  # 側邊欄: 分析
    "grid": (
        "M3.6 2.5h8.8A1.6 1.6 0 0 1 14 4.1v7.8a1.6 1.6 0 0 1-1.6 1.6H3.6A1.6 1.6 0 0 1 2 11.9V4.1"
        "A1.6 1.6 0 0 1 3.6 2.5zM2 6.2h12M2 9.8h12M6 2.5v11"
    ),  # 側邊欄: 結果
    "reset": "M13.5 8a5.5 5.5 0 1 1-1.9-4.15M13.5 2.5v3h-3",  # 還原預設 (循環箭頭)
    "wave": "M1 12C3 12 3.4 3 5 3S6.6 12 8 12S9.4 6.5 11 6.5S13 12 15 12",  # 切換到 Sanger (層析峰)
    "dna": "M4 1.5C4 6 12 10 12 14.5M12 1.5C12 6 4 10 4 14.5M5.2 4h5.6M5.2 12h5.6",  # 切換到 NGS
}

# 圖示 → 實心小圓點 (cx, cy, r); 圖示線稿畫完後以同色填滿
ICON_DOTS: dict[str, tuple[tuple[float, float, float], ...]] = {
    "help": ((8, 11.4, 0.85),),
    "warn": ((8, 11.5, 0.85),),
    "info": ((8, 5.0, 0.85),),
    "more": ((3.5, 8, 1.25), (8, 8, 1.25), (12.5, 8, 1.25)),
}

_VIEWBOX = 16  # SVG 的 viewBox 邊長
_STROKE_WIDTH = 1.5  # 線寬 (viewBox 單位)
# QIcon 預先備好的像素密度 (涵蓋 100% 到 200% 縮放), Qt 會挑最接近的
_ICON_SCALES = (1.0, 1.25, 1.5, 2.0, 3.0)


def _svg(name: str, color: str, stroke: float = _STROKE_WIDTH) -> bytes:
    path = ICON_PATHS[name]
    dots = "".join(
        f'<circle cx="{x}" cy="{y}" r="{r}" fill="{color}"/>' for x, y, r in ICON_DOTS.get(name, ())
    )
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {_VIEWBOX} {_VIEWBOX}">'
        f'<path d="{path}" fill="none" stroke="{color}" stroke-width="{stroke}" '
        f'stroke-linecap="round" stroke-linejoin="round"/>{dots}</svg>'
    ).encode()


@lru_cache(maxsize=256)
def _renderer(name: str, color: str, stroke: float) -> QSvgRenderer:
    return QSvgRenderer(QByteArray(_svg(name, color, stroke)))


def paint(
    painter: QPainter,
    name: str,
    x: float,
    y: float,
    size: float = tokens.SIZE["icon"],
    color: str = tokens.INK,
    stroke: float = _STROKE_WIDTH,
) -> None:
    """直接畫在 QPainter 上 (向量, 任何縮放都清晰); (x, y) 是圖示左上角"""
    _renderer(name, color, stroke).render(painter, QRectF(x, y, size, size))


def _render(name: str, color: str, size: int, scale: float) -> QPixmap:
    pixels = round(size * scale)
    image = QImage(pixels, pixels, QImage.Format.Format_ARGB32_Premultiplied)
    image.fill(Qt.GlobalColor.transparent)
    renderer = QSvgRenderer(QByteArray(_svg(name, color)))
    painter = QPainter(image)
    renderer.render(painter, QRectF(0, 0, pixels, pixels))
    painter.end()
    pixmap = QPixmap.fromImage(image)
    pixmap.setDevicePixelRatio(scale)
    return pixmap


def screen_scale() -> float:
    screen = QGuiApplication.primaryScreen()
    return screen.devicePixelRatio() if screen is not None else 1.0


@lru_cache(maxsize=256)
def _cached_pixmap(name: str, color: str, size: int, scale: float) -> QPixmap:
    return _render(name, color, size, scale)


def pixmap(name: str, color: str, size: int = tokens.SIZE["icon"]) -> QPixmap:
    """指定顏色的圖示點陣圖 (依主螢幕的像素密度繪製, 高 DPI 下清晰)"""
    return _cached_pixmap(name, color, size, screen_scale())


@lru_cache(maxsize=256)
def _cached_icon(name: str, color: str, size: int, disabled_color: str) -> QIcon:
    result = QIcon()
    for scale in _ICON_SCALES:
        result.addPixmap(_render(name, color, size, scale), QIcon.Mode.Normal)
        result.addPixmap(_render(name, disabled_color, size, scale), QIcon.Mode.Disabled)
    return result


def icon(
    name: str,
    color: str = tokens.INK,
    size: int = tokens.SIZE["icon"],
    disabled_color: str = tokens.TEXT_DISABLED,
) -> QIcon:
    """指定顏色的 QIcon (停用狀態自動換成 disabled_color)"""
    return _cached_icon(name, color, size, disabled_color)
