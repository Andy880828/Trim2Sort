"""重繪高解析度的 Trim2Sort 標誌

Redraw the Trim2Sort logo in high resolution.

原本的標誌只有 160x90 像素, 在高 DPI 螢幕上放大後是糊的。這支腳本以相同的構圖
(黑底橢圓、黃色外框、白色粗體字) 用向量的方式重畫, 輸出:
    static/Trim2Sort_icon.png   1600x900, 透明背景 (程式內顯示用; 長寬比與原圖相同)
    static/Trim2Sort.ico        16 到 256 像素的多尺寸圖示 (視窗與捷徑用)

構圖的數值是量自原圖 (以 160x90 為單位), 要調整外觀改下面的常數後重新執行:
    uv run python scripts/draw_logo.py
"""

from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent

# 以原圖的 160x90 為單位
BASE_SIZE = (160, 90)
ELLIPSE_BOX = (29, 20, 129, 69)  # 橢圓外緣 (左、上、右、下)
RING_WIDTH = 3.0  # 黃色外框的粗細
TEXT = "Trim2Sort"
TEXT_WIDTH = 61.0  # 文字的總寬度
TEXT_CENTER = (79.5, 44.5)

YELLOW = (255, 242, 0, 255)
BLACK = (0, 0, 0, 255)
WHITE = (255, 255, 255, 255)
FONT_FILE = Path("C:/Windows/Fonts/arialbd.ttf")  # Arial Bold, 與原圖的字型最接近

# 先以 SUPERSAMPLE 倍的大小繪製再縮小, 邊緣才會平滑
SUPERSAMPLE = 4
PNG_SCALE = 10  # 輸出 PNG 相對於原圖的倍率
ICO_SIZES = (16, 24, 32, 40, 48, 64, 96, 128, 192, 256)


def _fit_font(target_width: float) -> ImageFont.FreeTypeFont:
    """找出讓文字寬度最接近 target_width 的字級"""
    size = 10
    font = ImageFont.truetype(str(FONT_FILE), size)
    while font.getlength(TEXT) < target_width:
        size += 1
        font = ImageFont.truetype(str(FONT_FILE), size)
    return font


def draw_logo(scale: float, canvas: tuple[int, int], offset: tuple[float, float]) -> Image.Image:
    """以指定倍率把標誌畫在透明畫布上

    Args:
        scale (float): 相對於 160x90 構圖的倍率 / Scale relative to the 160x90 layout.
        canvas (tuple[int, int]): 輸出畫布大小 / Output canvas size.
        offset (tuple[float, float]): 構圖原點在畫布上的位置 / Where the layout origin goes.

    Returns:
        Image.Image: RGBA 影像 / RGBA image.
    """
    s = scale * SUPERSAMPLE
    ox, oy = offset[0] * SUPERSAMPLE, offset[1] * SUPERSAMPLE
    image = Image.new("RGBA", (canvas[0] * SUPERSAMPLE, canvas[1] * SUPERSAMPLE), (0, 0, 0, 0))
    draw = ImageDraw.Draw(image)

    left, top, right, bottom = ELLIPSE_BOX
    draw.ellipse((ox + left * s, oy + top * s, ox + right * s, oy + bottom * s), fill=YELLOW)
    ring = RING_WIDTH * s
    draw.ellipse(
        (ox + left * s + ring, oy + top * s + ring, ox + right * s - ring, oy + bottom * s - ring),
        fill=BLACK,
    )

    font = _fit_font(TEXT_WIDTH * s)
    draw.text(
        (ox + TEXT_CENTER[0] * s, oy + TEXT_CENTER[1] * s), TEXT, font=font, fill=WHITE, anchor="mm"
    )
    return image.resize(canvas, Image.Resampling.LANCZOS)


def main() -> None:
    """輸出 PNG 與 ICO"""
    static = ROOT / "static"
    png_size = (BASE_SIZE[0] * PNG_SCALE, BASE_SIZE[1] * PNG_SCALE)
    draw_logo(PNG_SCALE, png_size, (0, 0)).save(static / "Trim2Sort_icon.png", optimize=True)

    # 圖示是正方形: 把橢圓放大到佔滿寬度 (留 4% 邊界) 並垂直置中
    left, top, right, bottom = ELLIPSE_BOX
    side = 1024
    scale = side * 0.92 / (right - left)
    offset = (
        side / 2 - (left + right) / 2 * scale,
        side / 2 - (top + bottom) / 2 * scale,
    )
    square = draw_logo(scale, (side, side), offset)
    square.save(static / "Trim2Sort.ico", sizes=[(n, n) for n in ICO_SIZES])
    print(f"{static / 'Trim2Sort_icon.png'}: {png_size[0]}x{png_size[1]}")
    print(f"{static / 'Trim2Sort.ico'}: {', '.join(str(n) for n in ICO_SIZES)}")


if __name__ == "__main__":
    main()
