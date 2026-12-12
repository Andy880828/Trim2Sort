"""圖示: 16x16 格、1.5px 線、圓端, 以 SVG path 儲存, 依指定顏色用 QSvgRenderer 繪製

Icons stored as SVG paths and rendered in the requested color at the screen's pixel density.

規格 §8.1 的 11 個圖示; 不使用 Unicode 符號當圖示。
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
    "folder": "M2 4.5h4l1.5 1.5H14v6.5H2z",  # 選擇、開啟資料夾
    "file": "M4 2h5l3 3v9H4zM9 2v3h3",  # 開啟檔案
    "check": "M3.5 8.5l3 3 6-7",  # 回饋 OK
    "cross": "M4 4l8 8M12 4l-8 8",  # 回饋錯誤、關閉橫幅
    "alert": "M8 2.5l6 11H2zM8 7v3M8 11.8v.2",  # 警告
    "chevron": "M6 4l4 4-4 4",  # 展開 (朝右; 已展開時旋轉 90 度)
    "sliders": "M3 4.5h10M3 11.5h10M6 3v3M10 10v3",  # 設定
    "copy": "M5.5 5.5h7v7h-7zM3.5 10.5v-7h7",  # 複製路徑、回報問題
    "log": "M3 4h10M3 8h10M3 12h6",  # Log 開關、列按鈕
}

_VIEWBOX = 16  # SVG 的 viewBox 邊長
_STROKE_WIDTH = 1.5  # 線寬 (viewBox 單位)
# QIcon 預先備好的像素密度 (涵蓋 100% 到 200% 縮放), Qt 會挑最接近的
_ICON_SCALES = (1.0, 1.25, 1.5, 2.0, 3.0)


def _svg(name: str, color: str) -> bytes:
    path = ICON_PATHS[name]
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {_VIEWBOX} {_VIEWBOX}">'
        f'<path d="{path}" fill="none" stroke="{color}" stroke-width="{_STROKE_WIDTH}" '
        f'stroke-linecap="round" stroke-linejoin="round"/></svg>'
    ).encode()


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
