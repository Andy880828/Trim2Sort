"""第二版共用元件的測試: tokens 對比度、墨跡置中、小魚、泡泡、卡片、路徑欄、分段控制、選單、小魚選句

外殼 (頂端列、主視窗骨架) 還在改, 它的測試留在 test_ui_shell.py; 這裡只放與骨架無關的元件。
需要真實字型的量測 (墨跡置中、泡泡行數) 在真實視窗平台的子行程裡做 (offscreen 沒有字型)。
"""
# ruff: noqa: RUF001

import ast
from collections.abc import Iterator
import json
import os
from pathlib import Path
import random
import re
import subprocess
import sys
from typing import cast

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QMimeData, QPoint, QPointF, Qt, QUrl
from PySide6.QtGui import QColor, QDropEvent, QImage, QPainter
from PySide6.QtWidgets import QApplication, QWidget

from src.ui import fish_lines, paint, theme, tokens
from src.ui.fish_lines import Mood
from src.ui.paint import FishMood
from src.ui.theme import apply_theme
from src.ui.widgets import (
    Banner,
    Bubble,
    Button,
    ButtonKind,
    FishLine,
    FishView,
    GroupCard,
    IconButton,
    PathField,
    PopupMenu,
    SegControl,
    ShadowHost,
)
from src.utils import i18n
from src.utils.translations import EN

ROOT = Path(__file__).resolve().parent.parent


@pytest.fixture(scope="session")
def app() -> QApplication:
    existing = QApplication.instance()
    application = existing if isinstance(existing, QApplication) else QApplication([])
    apply_theme(application)
    return application


@pytest.fixture(autouse=True)
def _restore_language() -> Iterator[None]:
    yield
    i18n.set_language("zh")


@pytest.fixture
def no_motion(monkeypatch: pytest.MonkeyPatch) -> None:
    """關掉動畫 (所有 motion_ms 為 0), 狀態改變立即完成"""
    monkeypatch.setattr(theme, "animations_enabled", lambda: False)


# --- tokens 對比度 (規格 §4 表內的值) ---


def luminance(color: str) -> float:
    def channel(value: int) -> float:
        c = value / 255
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    q = QColor(color)
    return 0.2126 * channel(q.red()) + 0.7152 * channel(q.green()) + 0.0722 * channel(q.blue())


def contrast(a: str, b: str) -> float:
    la, lb = sorted((luminance(a), luminance(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


SPEC_PAIRS = [
    (tokens.INK, tokens.SURFACE, 17.9),
    (tokens.TEXT_FAINT, tokens.SURFACE, 5.2),
    (tokens.INK, tokens.SEG_TRACK, 14.2),
    (tokens.INK, tokens.BRAND_YELLOW, 12.7),
    (tokens.INK, tokens.YELLOW_HOVER, 14.1),
    (tokens.INK, tokens.YELLOW_PRESS, 10.7),
    (tokens.INK, tokens.BUBBLE, 16.1),
    (tokens.SUCCESS, tokens.SURFACE, 6.5),
    (tokens.INPUT_EDGE, tokens.SURFACE, 3.05),
]


@pytest.mark.parametrize(("fg", "bg", "expected"), SPEC_PAIRS)
def test_spec_contrast_values(fg: str, bg: str, expected: float) -> None:
    ratio = contrast(fg, bg)
    assert abs(ratio - expected) < 0.15, f"規格記錄 {expected}, 實測 {ratio:.2f}"


def test_text_tokens_meet_wcag_on_their_backgrounds() -> None:
    for fg in (tokens.INK, tokens.TEXT_FAINT, tokens.SUCCESS, tokens.WARNING, tokens.ERROR):
        assert contrast(fg, tokens.SURFACE) >= 4.5, fg
    assert contrast(tokens.TEXT_FAINT, tokens.BG) >= 4.5


# --- 墨跡置中與泡泡行數 (真實字型, 子行程) ---

REAL_FONT_SCAN = r"""
import json, sys
root = sys.argv[1]
sys.path.insert(0, root)
from PySide6.QtGui import QColor, QGuiApplication, QImage, QPainter
app = QGuiApplication([])
from src.ui import fish_lines, paint, tokens
from src.utils import i18n

result = {"badge": {}, "ink": {}, "bubble": {}, "ink_pixels": 0}

def dark_center(image, cx, cy, r, threshold=110):
    xs, ys = [], []
    for y in range(image.height()):
        for x in range(image.width()):
            if (x + 0.5 - cx) ** 2 + (y + 0.5 - cy) ** 2 > (r - 2.5) ** 2:
                continue
            if QColor(image.pixel(x, y)).lightness() < threshold:
                xs.append(x); ys.append(y)
    if not xs:
        return None
    return ((min(xs) + max(xs) + 1) / 2, (min(ys) + max(ys) + 1) / 2, len(xs))

d = 20
for text in "123456789ABCDEFGHI":
    image = QImage(60, 60, QImage.Format.Format_ARGB32_Premultiplied)
    image.fill(QColor("white"))
    painter = QPainter(image)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    paint.number_badge(painter, 30, 30, text, "now", d)
    painter.end()
    found = dark_center(image, 30, 30, d / 2)
    result["badge"][text] = found
    image2 = QImage(60, 60, QImage.Format.Format_ARGB32_Premultiplied)
    image2.fill(QColor("white"))
    painter = QPainter(image2)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    paint.ink_text(painter, 30, 30, text, 14, tokens.INK)
    painter.end()
    result["ink"][text] = dark_center(image2, 30, 30, 30)

widths = [578, 640]  # 內容欄 640、小魚 44 的泡泡最大寬; 空白大插圖用整欄寬
for language in ("zh", "en"):
    i18n.set_language(language)
    for line_id in fish_lines.LINES:
        text = fish_lines.line_text(line_id, n=10, ok=7)
        for width in widths:
            lines = paint.bubble_lines(text, width)
            joined = "".join(lines) if not text.isascii() else " ".join(lines)
            full = paint.wrap(text, width - 2 * 12, 13, 600)
            result["bubble"][f"{language}:{line_id}:{width}"] = [len(full), joined == text]
print("RESULT=" + json.dumps(result))
"""


@pytest.fixture(scope="module")
def real_font_result() -> dict[str, dict]:
    env = {k: v for k, v in os.environ.items() if k != "QT_QPA_PLATFORM"}
    run = subprocess.run(
        [sys.executable, "-X", "utf8", "-c", REAL_FONT_SCAN, str(ROOT)],
        cwd=ROOT,
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=180,
        check=False,
    )
    if run.returncode != 0:
        pytest.skip(f"真實視窗平台不可用: {run.stderr[-200:]}")
    line = next(ln for ln in run.stdout.splitlines() if ln.startswith("RESULT="))
    return json.loads(line.removeprefix("RESULT="))


def test_badge_and_ink_text_are_centered_within_one_pixel(
    real_font_result: dict[str, dict],
) -> None:
    """編號 1-9 與字母 A-I: 墨跡包圍框中心與圓心距離 <= 1px (規格 §9, 不做逐字光學修正)"""
    for key in ("badge", "ink"):
        found = real_font_result[key]
        assert len(found) == 18, "沒量到全部 18 個字: 檢查可能沒有真的在量"
        for text, box in found.items():
            assert box is not None and box[2] > 5, f"{key} {text}: 沒有量到墨跡 {box}"
            offset = ((box[0] - 30) ** 2 + (box[1] - 30) ** 2) ** 0.5
            assert offset <= 1.0, f"{key} {text}: 偏離圓心 {offset:.2f}px"


def test_every_fish_line_fits_two_bubble_lines_in_both_languages(
    real_font_result: dict[str, dict],
) -> None:
    """全部小魚句子 (中英文) 在最小內容欄下排得進泡泡的 2 行, 沒有被省略"""
    found = real_font_result["bubble"]
    assert len(found) == len(fish_lines.LINES) * 2 * 2
    for key, (rows, intact) in found.items():
        assert rows <= tokens.SIZE["bubble_max_lines"], f"{key}: 要 {rows} 行"
        assert intact, f"{key}: 被省略了"


def test_bubble_lines_never_exceed_two_and_elide_the_rest(app: QApplication) -> None:
    text = "很長的一句話" * 60
    lines = paint.bubble_lines(text, 300)
    assert paint.text_width("很", 13, 600) > 0, "字型寬度為 0: 這個測試沒有意義"
    assert len(lines) == tokens.SIZE["bubble_max_lines"]
    assert lines[-1].endswith("…")


# --- 小魚 ---


def render_fish(mood: str, extras: bool = True) -> QImage:
    image = QImage(120, 80, QImage.Format.Format_ARGB32_Premultiplied)
    image.fill(QColor("white"))
    painter = QPainter(image)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    paint.fish(painter, 6, 12, 84, mood, extras)
    painter.end()
    return image


def test_all_seven_moods_draw_and_differ(app: QApplication) -> None:
    images = {mood: render_fish(mood) for mood in paint.FISH_MOODS}
    assert len(images) == 7
    for mood, image in images.items():
        dark = sum(
            1
            for y in range(image.height())
            for x in range(image.width())
            if QColor(image.pixel(x, y)).lightness() < 128
        )
        assert dark > 100, f"{mood} 畫不出東西"
    moods = list(images)
    for i, a in enumerate(moods):
        for b in moods[i + 1 :]:
            assert images[a] != images[b], f"{a} 與 {b} 畫得一模一樣"


def test_small_fish_drop_bubbles_and_sparkles(app: QApplication) -> None:
    with_extras = render_fish("work", True)
    without = render_fish("work", False)
    assert with_extras != without


def test_fish_art_is_swappable(app: QApplication) -> None:
    calls: list[tuple[float, str, bool]] = []

    class StubArt:
        aspect = 0.5
        overflow_right = 0.1
        overflow_y = 0.0

        def draw(self, p: QPainter, w: float, mood: FishMood, extras: bool) -> None:
            calls.append((w, str(mood), extras))

    original = paint.fish_art()
    paint.set_fish_art(StubArt())
    try:
        view = FishView(100, FishMood.FAIL)
        assert (view.width(), view.height()) == (110, 50)
        view.grab()
    finally:
        paint.set_fish_art(original)
    assert calls == [(100, "fail", True)]


def test_path_field_error_frame_shows_without_hover(app: QApplication) -> None:
    field = PathField()
    field.set_path("D:\\a")
    field.resize(200, 28)
    field.show()
    assert pixel(field.grab().toImage(), 100, 0).name().upper() != tokens.ERROR
    field.set_error(True)
    assert pixel(field.grab().toImage(), 100, 0).name().upper() == tokens.ERROR


def test_fish_view_cross_fades_on_mood_change(app: QApplication) -> None:
    view = FishView(56, FishMood.IDLE)
    view.set_mood(FishMood.WORK)
    if theme.animations_enabled():
        assert view.fading
    view.set_mood(FishMood.WORK, animate=False)
    view.set_mood(FishMood.DONE, animate=False)
    assert not view.fading and view.mood == FishMood.DONE


def test_fish_mood_is_the_single_enum() -> None:
    assert paint.FishMood is fish_lines.Mood
    assert [m.value for m in paint.FISH_MOODS] == [
        "idle",
        "work",
        "wait",
        "cancelling",
        "done",
        "partial",
        "fail",
    ]


# --- 泡泡與小魚列 ---


def test_bubble_widget_fades_between_sentences(app: QApplication) -> None:
    bubble = Bubble()
    bubble.set_text("第一句")
    assert bubble.text == "第一句" and not bubble.fading
    bubble.set_text("第二句")
    assert bubble.text == "第二句"
    if theme.animations_enabled():
        assert bubble.fading
    bubble.set_text("第二句")  # 相同句子不重新動畫


def test_fish_line_row_geometry_and_compact_switch(app: QApplication) -> None:
    line = FishLine("hero")
    line.resize(640, 200)
    line.set_say(Mood.IDLE, "先從步驟 1 開始，選資料庫。", animate=False)
    assert line.is_hero and line.bubble.tail == "up"
    hero_h = line.heightForWidth(640)
    assert line.fish_view.fish_width == tokens.SIZE["fish_hero"]
    line.set_compact(True)
    assert not line.is_hero and line.bubble.tail == "left"
    assert line.fish_view.fish_width == tokens.SIZE["fish_row_compact"]
    assert line.heightForWidth(640) < hero_h
    body_left = line.bubble.geometry().x() + tokens.SIZE["bubble_tail"]
    assert body_left == line.fish_view.fish_width + tokens.SIZE["fish_gap"]


def test_fish_line_rejects_unknown_kind(app: QApplication) -> None:
    with pytest.raises(ValueError):
        FishLine("banner")


# --- 按鈕 ---


def test_button_sizes_follow_spec(app: QApplication) -> None:
    primary = Button("開始", ButtonKind.PRIMARY)
    assert primary.sizeHint().width() == tokens.SIZE["primary_min_w"]
    assert primary.sizeHint().height() == 36
    small = Button("選擇", ButtonKind.SMALL)
    assert small.sizeHint().height() == 28
    assert small.sizeHint().width() >= paint.text_width("選擇", 12, 600) + 24
    secondary = Button("取消", ButtonKind.SECONDARY)
    assert secondary.sizeHint().width() >= tokens.SIZE["btn_secondary_min_w"]


def test_disabled_button_does_not_click(app: QApplication) -> None:
    from PySide6.QtTest import QTest

    button = Button("選擇", ButtonKind.SMALL)
    button.show()
    clicked: list[bool] = []
    button.clicked.connect(lambda: clicked.append(True))
    button.setEnabled(False)
    QTest.mouseClick(button, Qt.MouseButton.LeftButton)
    assert not clicked
    button.setEnabled(True)
    QTest.mouseClick(button, Qt.MouseButton.LeftButton)
    assert clicked == [True]


def test_icon_button_name_is_tooltip_and_accessible_name(app: QApplication) -> None:
    button = IconButton("help", "使用說明")
    assert button.toolTip() == button.accessibleName() == "使用說明"
    assert (button.width(), button.height()) == (32, 32)


# --- 卡片 ---


def test_group_card_separators_skip_first_and_hidden_rows(app: QApplication) -> None:
    host = ShadowHost()
    card = GroupCard(host)
    rows = [QWidget() for _ in range(4)]
    for row in rows:
        row.setFixedHeight(56)
        card.add_row(row)
    card.resize(400, 224)
    host.resize(440, 260)
    host.show()
    assert card.separator_ys() == [56, 112, 168]
    rows[0].hide()
    card.card_layout().activate()
    assert card.separator_ys() == [rows[2].y(), rows[3].y()]
    rows[0].show()
    rows[1].hide()
    card.card_layout().activate()
    assert len(card.separator_ys()) == 2


def pixel(image: QImage, x: int, y: int) -> QColor:
    return QColor(image.pixel(x, y))


def test_card_shadow_is_painted_by_host_and_absent_without_host(app: QApplication) -> None:
    host = ShadowHost()
    host.setAutoFillBackground(True)
    palette = host.palette()
    palette.setColor(host.backgroundRole(), QColor(tokens.BG))
    host.setPalette(palette)
    host.resize(200, 140)
    card = GroupCard(host)
    card.setGeometry(30, 30, 140, 70)
    host.show()
    image = host.grab().toImage()
    below = pixel(image, 100, 30 + 70 + 2)  # 卡片下緣外 2px: 有陰影, 比底色暗
    far = pixel(image, 100, 125)
    assert below.lightness() < far.lightness(), "卡片下方沒有陰影"
    assert pixel(image, 100, 60).name().upper() == tokens.CARD_BG
    # 沒有 ShadowHost 的卡片不畫陰影 (陰影是祖先的責任)
    plain = QWidget()
    plain.setAutoFillBackground(True)
    plain.setPalette(palette)
    plain.resize(200, 140)
    bare = GroupCard(plain)
    bare.setGeometry(30, 30, 140, 70)
    plain.show()
    image2 = plain.grab().toImage()
    assert pixel(image2, 100, 102).name().upper() == tokens.BG


def test_shadow_uses_no_graphics_effect() -> None:
    source = (ROOT / "src" / "ui" / "widgets.py").read_text(encoding="utf-8")
    imported = [
        alias.name
        for node in ast.walk(ast.parse(source))
        if isinstance(node, ast.ImportFrom)
        for alias in node.names
    ]
    assert "QGraphicsDropShadowEffect" not in imported


# --- 路徑欄 ---

LONG_PATH = "D:\\" + "\\".join(["eDNA_Data_with_a_long_folder_name"] * 6) + "\\run_1203"


def test_path_field_elides_and_tooltip_only_when_elided(app: QApplication) -> None:
    field = PathField()
    field.resize(200, 28)
    field.show()
    field.set_path(LONG_PATH)
    assert field.is_elided() and field.toolTip() == field.text() == LONG_PATH
    field.resize(4000, 28)
    assert not field.is_elided() and field.toolTip() == ""
    field.resize(200, 28)
    assert field.toolTip() == LONG_PATH
    field.set_path("D:\\a")
    assert field.toolTip() == ""
    assert field.minimumWidth() == tokens.SIZE["path_min_w"]


def test_path_field_committed_and_backslash_normalizing(app: QApplication) -> None:
    from PySide6.QtCore import QDir

    field = PathField()
    committed: list[str] = []
    field.committed.connect(committed.append)
    field.set_path("D:/data/run")  # 程式填值不發訊號
    assert committed == [] and field.path() == QDir.toNativeSeparators("D:/data/run")
    field.setText('  "D:/other/run"  ')
    field.returnPressed.emit()
    assert committed == [QDir.toNativeSeparators("D:/other/run")]
    assert field.text() == QDir.toNativeSeparators("D:/other/run")
    field.editingFinished.emit()  # 內容沒改: 不重複發
    assert len(committed) == 1
    field.setText("D:/third")
    field.editingFinished.emit()
    assert committed[-1] == QDir.toNativeSeparators("D:/third")


def drop(field: PathField, mime: QMimeData) -> None:
    event = QDropEvent(
        QPointF(5, 5),
        Qt.DropAction.CopyAction,
        mime,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
    )
    field.dropEvent(event)


def test_path_field_accepts_dropped_folder_only(app: QApplication, tmp_path: Path) -> None:
    from PySide6.QtCore import QDir

    field = PathField()
    committed: list[str] = []
    field.committed.connect(committed.append)
    folder = QMimeData()
    folder.setUrls([QUrl.fromLocalFile(str(tmp_path))])
    drop(field, folder)
    assert committed == [QDir.toNativeSeparators(str(tmp_path))]
    file = tmp_path / "a.txt"
    file.write_text("x")
    only_file = QMimeData()
    only_file.setUrls([QUrl.fromLocalFile(str(file))])
    drop(field, only_file)
    assert len(committed) == 1, "檔案不該被當成資料夾收下"


def test_disabled_path_field_has_no_hover_frame(app: QApplication) -> None:
    field = PathField()
    field.set_path("D:\\a")
    field.resize(200, 28)
    field.setEnabled(False)
    image = field.grab().toImage()
    assert all(
        pixel(image, x, 0).alpha() == 0 or pixel(image, x, 0).name() != tokens.INPUT_EDGE.lower()
        for x in range(200)
    )


# --- 分段控制 ---


def test_seg_control_width_and_disabled_item(app: QApplication) -> None:
    from PySide6.QtTest import QTest

    seg = SegControl()
    seg.set_items([("分析", True), ("結果", False)], 0)
    assert seg.width() == tokens.SIZE["seg_min_w"] and seg.height() == tokens.SIZE["seg_track_h"]
    seg.show()
    picked: list[int] = []
    seg.selected.connect(picked.append)
    QTest.mouseClick(seg, Qt.MouseButton.LeftButton, pos=QPoint(seg.width() - 10, 15))
    assert picked == [] and seg.current() == 0, "停用的項目不可選"
    seg.set_items([("分析", True), ("結果  10", True)], 0)
    QTest.mouseClick(seg, Qt.MouseButton.LeftButton, pos=QPoint(seg.width() - 10, 15))
    assert picked == [1] and seg.current() == 1
    seg.set_items([("A" * 60, True), ("B", True)], 0)
    longest = paint.text_width("A" * 60, 13, 700)
    assert seg.width() >= 2 * longest + tokens.SIZE["seg_extra_w"] - 1


def test_seg_control_programmatic_change_is_silent(app: QApplication) -> None:
    seg = SegControl()
    seg.set_items([("分析", True), ("結果", True)], 0)
    picked: list[int] = []
    seg.selected.connect(picked.append)
    seg.set_current(1, animate=False)
    assert picked == [] and seg.current() == 1


# --- 彈出選單 ---


def test_popup_menu_triggers_enabled_item_after_fade_out(
    app: QApplication, no_motion: None
) -> None:
    menu = PopupMenu()
    menu.add_item("ngs", "NGS", "eDNA", checked=True)
    menu.add_separator()
    menu.add_item("off", "停用", enabled=False)
    menu.add_note("版本", bold=True)
    got: list[str] = []
    menu.triggered.connect(got.append)
    host = QWidget()
    host.resize(100, 40)
    host.show()
    menu.popup(host)
    assert menu.isVisible()
    menu._activate(2)  # 停用項
    assert got == []
    menu._activate(0)
    assert got == ["ngs"] and not menu.isVisible()
    sizes = [e.kind for e in menu.entries()]
    assert sizes == ["item", "separator", "item", "note"]


def test_popup_menu_row_heights_follow_spec(app: QApplication) -> None:
    menu = PopupMenu()
    menu.add_item("a", "NGS", "副標")
    menu.add_item("b", "更新日誌")
    body = menu.body_size()
    expected = (
        tokens.SIZE["menu_item_h2"] + tokens.SIZE["menu_item_h"] + 2 * tokens.SIZE["menu_pad"]
    )
    assert body.height() == expected and body.width() >= tokens.SIZE["menu_min_w"]


# --- 橫幅 ---


def test_banner_single_line_height_and_detail_toggle(app: QApplication) -> None:
    banner = Banner("warning", "程式不是最新版本", "細節\n兩行", message="多半是沒網路。")
    banner.resize(640, banner.sizeHint().height())
    assert banner.minimumHeight() == tokens.SIZE["banner_h"]
    assert not banner.expanded
    banner.toggle_detail()
    assert banner.expanded
    assert banner.close_button is not None and banner.close_button.toolTip() == ""
    with pytest.raises(ValueError):
        Banner("info", "x")


def test_new_widgets_carry_no_stray_tooltips(app: QApplication) -> None:
    widgets: list[QWidget] = [
        Button("x", ButtonKind.PRIMARY),
        FishLine("row"),
        SegControl(),
        PathField(),
        GroupCard(),
        Banner("error", "t", "d"),
    ]
    for root in widgets:
        for node in [root, *root.findChildren(QWidget)]:
            assert node.toolTip() == "", f"{type(node).__name__} 有多餘的 tooltip"


# --- 小魚選句 ---


class FakeRng:
    def __init__(self, value: float, pick: int = 0) -> None:
        self.value, self.pick = value, pick

    def random(self) -> float:
        return self.value

    def randrange(self, stop: int, /) -> int:
        assert 0 <= self.pick < stop
        return self.pick


F = fish_lines


def test_pick_form_by_missing_fields() -> None:
    allf = set(F.FORM_FIELDS)
    assert F.pick_form("ngs", allf).line_id == "blank-1"
    assert F.pick_form("ngs", set()).line_id == "ready-1"
    assert F.pick_form("ngs", {F.FIELD_DATABASE, F.FIELD_SAMPLES}).line_id == "half-3"
    assert F.pick_form("ngs", {F.FIELD_OUTPUTS}).line_id == "half-4"
    assert F.pick_form("ngs", {F.FIELD_SAMPLES}).line_id == "half-1"
    # Sanger 的資料庫是下拉, 不適用「路徑不能有中文」
    assert F.pick_form("sanger", {F.FIELD_DATABASE}).line_id == "half-1"
    assert F.pick_form("sanger", {F.FIELD_DATABASE, F.FIELD_OUTPUTS}).line_id == "half-4"
    assert F.pick_form("ngs", set()).mood == Mood.IDLE
    with pytest.raises(ValueError):
        F.pick_form("ngs", {"nonsense"})


def run(step: str = "A", run_e: float = 30, step_e: float = 5, idle: float = 5, cancel=None):
    return F.pick_running("ngs", step, run_e, step_e, idle, cancel)


def test_running_start_line_then_step_explanations() -> None:
    assert run(run_e=0, step_e=0).line_id == "start-1"
    assert run(run_e=7.9, step_e=7.9).line_id == "start-1"
    assert run(run_e=8, step_e=8).line_id == "A-1"
    assert run(run_e=19.9, step_e=19.9).line_id == "A-1"
    assert run(run_e=20, step_e=20).line_id == "A-2"
    # 之後的步驟: 進入步驟就是 -1, 這一步滿 20 秒才換 -2
    assert run("H", run_e=600, step_e=1).line_id == "H-1"
    assert run("H", run_e=620, step_e=20).line_id == "H-2"
    assert run(run_e=0, step_e=0).mood == Mood.WORK


def test_running_wait_lines_rotate_every_minute_and_loop() -> None:
    assert run(idle=59.9).mood == Mood.WORK
    ids = [run(idle=sec).line_id for sec in (60, 119, 120, 180, 240, 300)]
    assert ids == ["wait-1", "wait-1", "wait-2", "wait-3", "wait-4", "wait-1"]
    assert run(idle=60).mood == Mood.WAIT
    # 久等優先於步驟說明, 也優先於開跑句
    assert run(run_e=1, step_e=1, idle=60).mood == Mood.WAIT


def test_cancelling_lines_change_every_30_seconds() -> None:
    ids = [run(cancel=sec).line_id for sec in (0, 29.9, 30, 59.9, 60, 600)]
    assert ids == [
        "cancelling-1",
        "cancelling-1",
        "cancelling-2",
        "cancelling-2",
        "cancelling-3",
        "cancelling-3",
    ]
    assert run(cancel=0).mood == Mood.CANCELLING
    # 取消中優先於久等
    assert run(idle=500, cancel=0).line_id == "cancelling-1"
    assert F.pick_cancelled().line_id == "cancelled-1"


def test_sanger_steps_have_single_explanation() -> None:
    assert F.pick_running("sanger", "2", 30, 5, 0).line_id == "S2-1"
    assert F.pick_running("sanger", "2", 300, 100, 0).line_id == "S2-1"
    with pytest.raises(ValueError):
        F.pick_running("sanger", "A", 30, 5, 0)
    with pytest.raises(ValueError):
        F.pick_running("ngs", "1", 30, 5, 0)


def test_every_ngs_step_has_two_explanations() -> None:
    for letter in "ABCDEFGHI":
        assert f"{letter}-1" in F.LINES and f"{letter}-2" in F.LINES
    for n in "1234":
        assert f"S{n}-1" in F.LINES


def test_finished_easter_egg_with_injected_rng() -> None:
    normal = F.pick_finished(10, 10, 0, FakeRng(0.5))
    assert (normal.line_id, normal.mood) == ("done-1", Mood.DONE) and "10" in normal.text
    egg = F.pick_finished(10, 10, 0, FakeRng(F.EASTER_EGG_RATE - 0.001, pick=2))
    assert egg.line_id == "egg-3" and egg.mood == Mood.DONE
    edge = F.pick_finished(10, 10, 0, FakeRng(F.EASTER_EGG_RATE))  # 剛好等於機率: 不出現
    assert edge.line_id == "done-1"
    assert pytest.approx(0.1) == F.EASTER_EGG_RATE


def test_easter_egg_rate_is_about_one_in_ten_with_real_rng() -> None:
    rng = random.Random(7)
    hits = sum(F.pick_finished(5, 5, 0, rng).line_id.startswith("egg") for _ in range(4000))
    assert 0.07 < hits / 4000 < 0.13


def test_easter_egg_only_when_everything_succeeded() -> None:
    always = FakeRng(0.0)
    assert F.pick_finished(10, 7, 2, always).line_id == "partial-1"
    assert F.pick_finished(10, 0, 10, always).line_id == "fail-4"
    assert F.pick_finished(10, 0, 10, always).mood == Mood.FAIL
    partial = F.pick_finished(10, 7, 0, always)  # 3 個沒有結果
    assert partial.mood == Mood.PARTIAL and "7" in partial.text
    assert F.pick_flow_error().line_id == "fail-2"


def test_notice_lines_exist() -> None:
    for key, line_id in F.NOTICE_LINES.items():
        assert line_id in F.LINES, key
        assert F.notice_text(key)


def test_wrap_never_starts_a_line_with_fullwidth_punctuation() -> None:
    for width in range(60, 200, 7):
        for line in paint.wrap(
            "資料庫路徑不能有中文，貼之前看一眼。我們開始吧！好嗎？", width, 13, 600
        )[1:]:
            assert line[0] not in "，。、；：！？）」", (width, line)


def test_every_line_has_english_with_matching_placeholders() -> None:
    placeholder = re.compile(r"\{\w+\}")
    for line_id, zh in F.LINES.items():
        assert zh in EN, f"{line_id} 沒有英文翻譯"
        assert sorted(placeholder.findall(zh)) == sorted(placeholder.findall(EN[zh])), line_id
    i18n.set_language("en")
    assert F.pick_form("ngs", set()).text == "All set. Press start and I'm in the water."
    assert "Gaoping River Boy Band" in F.line_text("egg-1")
    assert not any(line_id.startswith("remind") for line_id in F.LINES), "品質提醒整節已取消"


def test_line_ids_are_unique_in_source_and_translation_table() -> None:
    for relative, name in (
        ("src/ui/fish_lines.py", "LINES"),
        ("src/utils/translations/fish.py", "FISH"),
    ):
        tree = ast.parse((ROOT / relative).read_text(encoding="utf-8"))
        node = next(
            n.value
            for n in ast.walk(tree)
            if isinstance(n, ast.AnnAssign)
            and isinstance(n.target, ast.Name)
            and n.target.id == name
        )
        keys = [cast("ast.Constant", k).value for k in cast("ast.Dict", node).keys]
        assert len(keys) == len(set(keys)) > 70, f"{name} 有重複或太少"
    from src.utils.translations import MODULES

    zh_keys = set(MODULES["fish"])
    for module, table in MODULES.items():
        if module != "fish":
            assert not (zh_keys & set(table)), f"同一個中文鍵不可出現在兩個翻譯檔: {module}"
