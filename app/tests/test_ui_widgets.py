"""共用元件的測試: tokens 對比度、墨跡置中、小魚、泡泡、卡片、路徑欄、分段控制、選單、小魚選句

外殼 (側邊欄、標頭、主視窗骨架) 的測試在 test_ui_shell.py; 這裡只放與骨架無關的元件。
需要真實字型的量測 (墨跡置中、泡泡行數) 在真實視窗平台的子行程裡做 (offscreen 沒有字型)。
"""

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

from PySide6.QtCore import QMimeData, QPointF, QRectF, Qt, QUrl
from PySide6.QtGui import QColor, QDropEvent, QImage, QPainter
from PySide6.QtWidgets import QApplication, QWidget

from src.ui import fish_lines, paint, theme, tokens
from src.ui.fish_lines import Mood
from src.ui.paint import FishMood
from src.ui.theme import apply_theme
from src.ui.widgets import (
    Banner,
    Button,
    ButtonKind,
    GroupCard,
    IconButton,
    PathField,
    PopupMenu,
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


# --- tokens 對比度 (記錄值) ---


def luminance(color: str) -> float:
    def channel(value: int) -> float:
        c = value / 255
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    q = QColor(color)
    return 0.2126 * channel(q.red()) + 0.7152 * channel(q.green()) + 0.0722 * channel(q.blue())


def contrast(a: str, b: str) -> float:
    la, lb = sorted((luminance(a), luminance(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


RECORDED_PAIRS = [
    (tokens.INK, tokens.PANEL, 14.0),
    (tokens.TEXT_FAINT, tokens.PANEL, 5.5),
    (tokens.ON_YELLOW, tokens.BRAND_YELLOW, 12.7),
    (tokens.ON_YELLOW, tokens.YELLOW_HOVER, 14.1),
    (tokens.ON_YELLOW, tokens.YELLOW_PRESS, 10.2),
    (tokens.BUBBLE_TEXT, tokens.BUBBLE, 11.6),
    (tokens.SUCCESS, tokens.PANEL, 9.1),
    (tokens.INPUT_EDGE, tokens.PANEL, 3.6),
]


@pytest.mark.parametrize(("fg", "bg", "expected"), RECORDED_PAIRS)
def test_spec_contrast_values(fg: str, bg: str, expected: float) -> None:
    ratio = contrast(fg, bg)
    assert abs(ratio - expected) < 0.15, f"記錄 {expected}, 實測 {ratio:.2f}"


def test_text_tokens_meet_wcag_on_their_backgrounds() -> None:
    for fg in (tokens.INK, tokens.TEXT_FAINT, tokens.SUCCESS, tokens.WARNING, tokens.ERROR):
        assert contrast(fg, tokens.PANEL) >= 4.5, fg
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
    paint.ink_text(painter, 30, 30, text, 14, tokens.ON_YELLOW)
    painter.end()
    result["ink"][text] = dark_center(image2, 30, 30, 30)

widths = [168]  # 側邊欄泡泡最大寬 (側邊欄寬扣掉左右內距各 16)
for language in ("zh", "en"):
    i18n.set_language(language)
    for line_id in fish_lines.LINES:
        text = fish_lines.line_text(line_id, n=10, ok=7)
        for width in widths:
            lines = paint.bubble_lines(text, width)
            joined = "".join(lines) if not text.isascii() else " ".join(lines)
            full = paint.wrap(text, width - 2 * 12, 13, 400)
            result["bubble"][f"{language}:{line_id}:{width}"] = [len(full), joined.replace(" ", "") == text.replace(" ", "")]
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
    """編號 1-9 與字母 A-I: 墨跡包圍框中心與圓心距離 <= 1px (不做逐字光學修正)"""
    for key in ("badge", "ink"):
        found = real_font_result[key]
        assert len(found) == 18, "沒量到全部 18 個字：檢查可能沒有真的在量"
        for text, box in found.items():
            assert box is not None and box[2] > 5, f"{key} {text}: 沒有量到墨跡 {box}"
            offset = ((box[0] - 30) ** 2 + (box[1] - 30) ** 2) ** 0.5
            assert offset <= 1.0, f"{key} {text}: 偏離圓心 {offset:.2f}px"


def test_every_fish_line_fits_the_bubble_in_both_languages(
    real_font_result: dict[str, dict],
) -> None:
    """全部蝦虎句子 (中英文) 在側邊欄泡泡的最大寬下排得進最多行數, 沒有被省略"""
    found = real_font_result["bubble"]
    assert len(found) == len(fish_lines.LINES) * 2
    for key, (rows, intact) in found.items():
        assert rows <= tokens.SIZE["bubble_max_lines"], f"{key}: 要 {rows} 行"
        assert intact, f"{key}: 被省略了"


def test_bubble_lines_never_exceed_the_limit_and_elide_the_rest(app: QApplication) -> None:
    text = "很長的一句話" * 60
    lines = paint.bubble_lines(text, 300)
    assert paint.text_width("很", 13, 400) > 0, "字型寬度為 0：這個測試沒有意義"
    assert len(lines) == tokens.SIZE["bubble_max_lines"]
    assert lines[-1].endswith("…")


# --- 蝦虎美術 ---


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


def test_all_seven_moods_draw_and_differ(app: QApplication) -> None:
    images = {}
    for mood in paint.FISH_MOODS:
        image = QImage(260, 160, QImage.Format.Format_ARGB32_Premultiplied)
        image.fill(QColor("white"))
        painter = QPainter(image)
        paint.fish(painter, 40, 30, 150, mood)
        painter.end()
        images[mood] = image
        covered = sum(
            1
            for y in range(0, 160, 2)
            for x in range(0, 260, 2)
            if QColor(image.pixel(x, y)) != QColor("white")
        )
        assert covered > 500, f"{mood} 畫不出東西"
    moods = list(images)
    for i, a in enumerate(moods):
        for b in moods[i + 1 :]:
            assert images[a] != images[b], f"{a} 與 {b} 畫得一模一樣"


def test_fish_art_is_swappable(app: QApplication) -> None:
    calls: list[tuple[float, str]] = []

    class StubArt:
        aspect = 0.5

        def draw(self, p: QPainter, w: float, mood: FishMood) -> None:
            calls.append((w, str(mood)))

        def bounds(self, w: float, mood: FishMood) -> QRectF:
            return QRectF(0, 0, w, w * self.aspect)

        def head_x(self, w: float, mood: FishMood) -> float:
            return w * 0.8

    original = paint.fish_art()
    paint.set_fish_art(StubArt())
    try:
        image = QImage(40, 40, QImage.Format.Format_ARGB32_Premultiplied)
        painter = QPainter(image)
        paint.fish(painter, 0, 0, 100, FishMood.FAIL)
        painter.end()
    finally:
        paint.set_fish_art(original)
    assert calls == [(100, "fail")]


def test_path_field_error_has_no_frame_but_red_text(app: QApplication) -> None:
    """錯誤只靠編號圓、紅字回饋行與路徑文字色表示, 不另外畫外框"""
    field = PathField()
    field.set_path("D:\\a")
    field.resize(200, 28)
    field.show()
    before = field.grab().toImage()
    field.set_error(True)
    after = field.grab().toImage()
    assert pixel(after, 100, 0).name().upper() != tokens.ERROR  # 上緣沒有紅框
    assert pixel(after, 0, 14).name().upper() != tokens.ERROR
    red = [
        after.pixelColor(x, y).name().upper()
        for x in range(after.width())
        for y in range(after.height())
    ]
    assert any(c != "#000000" and c == tokens.ERROR for c in red) or before != after


# --- 按鈕 ---


def test_button_sizes_follow_spec(app: QApplication) -> None:
    primary = Button("開始", ButtonKind.PRIMARY)
    assert primary.sizeHint().width() == tokens.SIZE["primary_min_w"]
    assert primary.sizeHint().height() == 30
    small = Button("選擇", ButtonKind.SMALL)
    assert small.sizeHint().height() == 28
    assert small.sizeHint().width() >= paint.text_width("選擇", 12, 400) + 28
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
    assert (button.width(), button.height()) == (28, 28)


# --- 卡片 ---


def test_group_card_separators_skip_first_and_hidden_rows(app: QApplication) -> None:
    host = QWidget()
    card = GroupCard(host)
    rows = [QWidget() for _ in range(4)]
    for row in rows:
        row.setFixedHeight(56)
        card.add_row(row)
    card.resize(400, 224)
    host.resize(440, 260)
    host.show()
    assert card.separator_ys() == [row.y() for row in rows[1:]]
    assert rows[0].y() == 1, "面板外框 1px 內縮"
    rows[0].hide()
    card.card_layout().activate()
    assert card.separator_ys() == [rows[2].y(), rows[3].y()]
    rows[0].show()
    rows[1].hide()
    card.card_layout().activate()
    assert len(card.separator_ys()) == 2


def pixel(image: QImage, x: int, y: int) -> QColor:
    return QColor(image.pixel(x, y))


def test_group_card_is_a_flat_panel_without_shadow(app: QApplication) -> None:
    host = QWidget()
    host.setAutoFillBackground(True)
    palette = host.palette()
    palette.setColor(host.backgroundRole(), QColor(tokens.BG))
    host.setPalette(palette)
    host.resize(200, 140)
    card = GroupCard(host)
    card.setGeometry(30, 30, 140, 70)
    host.show()
    image = host.grab().toImage()
    assert pixel(image, 100, 60).name().upper() == tokens.PANEL
    assert pixel(image, 100, 30).name().upper() == tokens.EDGE, "上緣要有 1px 外框"
    assert pixel(image, 100, 30 + 70 + 2).name().upper() == tokens.BG, "面板不可有陰影"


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
        PathField(),
        GroupCard(),
        Banner("error", "t", "d"),
    ]
    for root in widgets:
        for node in [root, *root.findChildren(QWidget)]:
            assert node.toolTip() == "", f"{type(node).__name__} 有多餘的 tooltip"


# --- 小魚選句 ---


class FakeRng:
    """固定亂數: random() 回傳 value; randrange 依序回傳 picks (用完後回傳 0)"""

    def __init__(self, value: float = 0.5, *picks: int) -> None:
        self.value, self.picks = value, list(picks)

    def random(self) -> float:
        return self.value

    def randrange(self, stop: int, /) -> int:
        pick = self.picks.pop(0) if self.picks else 0
        assert 0 <= pick < stop
        return pick


F = fish_lines
ALL_FIELDS = set(F.FORM_FIELDS)


def test_form_candidates_follow_the_conditions() -> None:
    blank_ngs = F.form_candidates("ngs", ALL_FIELDS)
    assert blank_ngs == ["blank-1", "blank-2", "blank-3", "blank-4", "blank-5"]
    assert "blank-3" not in F.form_candidates("sanger", ALL_FIELDS)  # 成對的 R1 / R2 只有 NGS
    ready = F.form_candidates("ngs", set(), samples=5)
    assert ready == ["ready-1", "ready-3", "ready-4", "ready-2"]
    assert "ready-2" not in F.form_candidates("ngs", set())  # 沒有樣本數就不說 n 個樣本
    half = F.form_candidates("ngs", {F.FIELD_DATABASE, F.FIELD_SAMPLES})
    assert half == ["half-1", "half-2", "half-3"]  # 資料庫欄未填才說路徑不能有中文
    assert F.form_candidates("ngs", {F.FIELD_OUTPUTS}) == ["half-1", "half-2", "half-4"]
    assert F.form_candidates("ngs", {F.FIELD_SAMPLES}) == ["half-1", "half-2"]
    # Sanger 的 BLAST 資料庫也改成選資料夾 (5.0): 同樣適用「路徑不能有中文」
    assert "half-3" in F.form_candidates("sanger", {F.FIELD_DATABASE})
    assert F.form_candidates("ngs", {F.FIELD_SAMPLES}, errors={F.FIELD_SAMPLES}) == ["form-error-1"]
    with pytest.raises(ValueError):
        F.form_candidates("ngs", {"nonsense"})


def test_pick_form_uses_the_injected_rng_and_returns_idle_mood() -> None:
    said = F.pick_form("ngs", ALL_FIELDS, rng=FakeRng(0.5, 3))
    assert (said.line_id, said.mood) == ("blank-4", Mood.IDLE)
    ready = F.pick_form("ngs", set(), samples=12, rng=FakeRng(0.5, 3))
    assert ready.line_id == "ready-2" and "12" in ready.text


def test_chosen_line_stays_while_the_moment_stays_the_same() -> None:
    """同一個狀態期間不換句 (每次重繪、每秒計時都會重算, 不可跟著換); 狀態變了才重抽"""
    first = F.pick_form("ngs", ALL_FIELDS, rng=FakeRng(0.5, 1))
    assert first.line_id == "blank-2"
    for pick in range(5):
        again = F.pick_form("ngs", ALL_FIELDS, rng=FakeRng(0.5, pick), held=first)
        assert again.line_id == "blank-2"
    # 條件改變: 之前那句不再是候選 (填了資料庫, half-3 消失), 就重抽
    half = F.pick_form("ngs", {F.FIELD_DATABASE}, rng=FakeRng(0.5, 2))
    assert half.line_id == "half-3"
    moved = F.pick_form("ngs", {F.FIELD_SAMPLES}, rng=FakeRng(0.5, 1), held=half)
    assert moved.line_id == "half-2"


def test_clicking_asks_for_a_different_line_from_the_same_moment() -> None:
    held = F.pick_form("ngs", ALL_FIELDS, rng=FakeRng(0.5, 0))
    assert held.line_id == "blank-1"
    for pick in range(4):
        other = F.pick_form("ngs", ALL_FIELDS, rng=FakeRng(0.5, pick), held=held, avoid="blank-1")
        assert other.line_id != "blank-1"
        assert other.line_id in F.form_candidates("ngs", ALL_FIELDS)
    # 只有一句可用時維持原句
    only = F.pick_form("ngs", {F.FIELD_SAMPLES}, errors={F.FIELD_SAMPLES})
    assert (
        F.pick_form("ngs", {F.FIELD_SAMPLES}, errors={F.FIELD_SAMPLES}, avoid=only.line_id).line_id
        == only.line_id
    )


def run(step="A", run_e=30, step_e=5, idle=5, cancel=None, samples=None, held=None, rng=None):
    rng = rng or FakeRng(0.5, 0)
    return F.pick_running("ngs", step, run_e, step_e, idle, cancel, samples, rng, held)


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


def test_start_line_rotates_and_start_4_needs_many_samples() -> None:
    few = {
        run(run_e=0, rng=FakeRng(0.5, pick), samples=F.MANY_SAMPLES - 1).line_id
        for pick in range(3)
    }
    assert few == {"start-1", "start-2", "start-3"}
    many = run(run_e=0, rng=FakeRng(0.5, 3), samples=F.MANY_SAMPLES)
    assert many.line_id == "start-4"
    held = run(run_e=2, rng=FakeRng(0.5, 1), samples=3)
    assert run(run_e=3, rng=FakeRng(0.5, 2), samples=3, held=held).line_id == held.line_id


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


def test_cancelled_lines_rotate_and_stay() -> None:
    first = F.pick_cancelled(FakeRng(0.5, 2))
    assert first.line_id == "cancelled-3" and first.mood == Mood.CANCELLING
    assert F.pick_cancelled(FakeRng(0.5, 0), held=first).line_id == "cancelled-3"
    assert (
        F.pick_cancelled(FakeRng(0.5, 0), held=first, avoid="cancelled-3").line_id != "cancelled-3"
    )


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
    normal = F.pick_finished(10, 10, 0, FakeRng(0.5, 0))
    assert (normal.line_id, normal.mood) == ("done-1", Mood.DONE) and "10" in normal.text
    egg = F.pick_finished(10, 10, 0, FakeRng(F.EASTER_EGG_RATE - 0.001, 2))
    assert egg.line_id == "egg-3" and egg.mood == Mood.DONE
    edge = F.pick_finished(10, 10, 0, FakeRng(F.EASTER_EGG_RATE, 0))  # 剛好等於機率: 不出現
    assert edge.line_id == "done-1"
    assert pytest.approx(0.3) == F.EASTER_EGG_RATE
    assert len(F._EGG_IDS) == 8  # 出現時從 8 句裡挑


def test_easter_egg_rate_follows_the_constant_with_real_rng() -> None:
    rng = random.Random(7)
    hits = sum(F.pick_finished(5, 5, 0, rng).line_id.startswith("egg") for _ in range(4000))
    assert abs(hits / 4000 - F.EASTER_EGG_RATE) < 0.03


def test_clicking_never_draws_an_easter_egg_and_leaves_one_for_a_normal_line() -> None:
    """點擊換句只在一般完成句之間換; 已經顯示彩蛋時點擊換回一般完成句"""
    always = FakeRng(0.0)  # random() 一律小於機率: 若允許彩蛋, 每次都會抽到
    for _ in range(50):
        said = F.pick_finished(10, 10, 0, always, avoid="done-1", allow_egg=False)
        assert said.line_id.startswith("done-") and said.line_id != "done-1"
    egg = F.pick_finished(10, 10, 0, FakeRng(0.0, 4))
    assert egg.line_id.startswith("egg-")
    back = F.pick_finished(10, 10, 0, FakeRng(0.0, 0), avoid=egg.line_id, allow_egg=False)
    assert back.line_id.startswith("done-") and back.mood == Mood.DONE


def test_finished_branches_and_their_conditions() -> None:
    always = FakeRng(0.0)
    assert F.pick_finished(10, 0, 10, always).mood == Mood.FAIL
    assert F.pick_finished(10, 0, 10, FakeRng(0.0, 1)).line_id == "fail-4"  # 全部樣本失敗
    partial = F.pick_finished(10, 7, 0, FakeRng(0.0, 0))  # 3 個沒有結果
    assert partial.mood == Mood.PARTIAL and partial.line_id == "partial-1" and "7" in partial.text
    # partial-2 只在問題樣本是少數時
    few = [F.pick_finished(10, 8, 2, FakeRng(0.5, i)).line_id for i in range(4)]
    assert "partial-2" in few
    many = [F.pick_finished(10, 3, 7, FakeRng(0.5, i)).line_id for i in range(3)]
    assert "partial-2" not in many
    assert F.pick_flow_error(FakeRng(0.5, 1)).line_id == "fail-2"
    assert F.pick_flow_error().mood == Mood.FAIL


def test_notice_lines_exist() -> None:
    for key, line_ids in F.NOTICE_LINES.items():
        assert line_ids, key
        for line_id in line_ids:
            assert line_id in F.LINES, key
        assert F.notice_text(key, FakeRng(0.5, len(line_ids) - 1))


def test_every_manuscript_section_is_present_and_the_dropped_one_is_not() -> None:
    """文稿第 1 至 11、13 至 15 節的每一句都在; 第 12 節 (品質提醒) 作廢不收"""
    counts = {
        "blank": 5, "half": 4, "ready": 4, "start": 4, "wait": 4, "cancelling": 3, "cancelled": 4,
        "done": 5, "partial": 4, "fail": 4, "ref": 3, "egg": 8,
    }  # fmt: skip
    for prefix, count in counts.items():
        for n in range(1, count + 1):
            assert f"{prefix}-{n}" in F.LINES, f"{prefix}-{n}"
    assert {"update-1", "update-2", "tools-1", "tools-2", "tools-3"} <= set(F.LINES)
    assert not any(line_id.startswith("remind") for line_id in F.LINES)
    assert not any("數字偏怪" in text or "NO HIT 偏多" in text for text in F.LINES.values())


def test_milestone_labels_stay_centred_unless_they_would_leave_the_card_inset() -> None:
    """里程碑標籤置中在圓點下方; 第一個或最後一個太寬時只往內推到貼齊內距線, 不凸到卡片邊框"""
    left, right = 16.0, 616.0
    assert paint.milestone_label_center(31, 24, left, right) == 31  # 放得下: 維持置中
    assert paint.milestone_label_center(31, 56, left, right) == left + 28  # 第一個太寬: 左緣貼齊
    assert (
        paint.milestone_label_center(601, 46, left, right) == right - 23
    )  # 最後一個太寬: 右緣貼齊
    assert paint.milestone_label_center(300, 200, left, right) == 300  # 中間的不受影響
    assert paint.milestone_label_center(31, 900, left, right) == (left + right) / 2  # 區塊比標籤窄


def test_milestones_draw_every_label_inside_the_block(
    app: QApplication, monkeypatch: pytest.MonkeyPatch
) -> None:
    """實際的繪製路徑: 每個標籤 (含粗體的目前步驟) 的左右緣都在區塊內, 放得下的仍以圓點為中心"""
    widths = {"對應 taxid": 55.0, "整理標頭": 48.0, "建庫": 24.0, "別名檔的長標籤": 90.0}
    drawn: list[tuple[str, float]] = []

    def fake_draw_text(_p, x, _y, text, *_args, **kwargs):
        if kwargs.get("align") == "c" and text in widths:
            drawn.append((text, x))
        return widths.get(text, 10.0)

    monkeypatch.setattr(paint, "text_width", lambda text, *_a, **_k: widths[text])
    monkeypatch.setattr(paint, "draw_text", fake_draw_text)
    image = QImage(700, 120, QImage.Format.Format_ARGB32_Premultiplied)
    painter = QPainter(image)
    x, w = 16.0, 600.0
    labels = [(str(i + 1), name) for i, name in enumerate(widths)]
    for current in range(len(labels)):
        drawn.clear()
        paint.milestones(painter, x, 46, w, labels, current)
        assert [name for name, _ in drawn] == list(widths)
        for name, cx in drawn:
            half = widths[name] / 2
            assert cx - half >= x and cx + half <= x + w, (name, cx)
        edge = paint.MILESTONE["halo_r"]
        gap = (w - 2 * edge) / (len(labels) - 1)
        assert drawn[1][1] == x + edge + gap and drawn[2][1] == x + edge + 2 * gap  # 中間兩個置中
        assert drawn[0][1] == x + widths["對應 taxid"] / 2  # 第一個: 左緣貼齊內距線
        assert drawn[3][1] == x + w - widths["別名檔的長標籤"] / 2  # 最後一個: 右緣貼齊
    painter.end()


def test_wrap_never_starts_a_line_with_fullwidth_punctuation() -> None:
    for width in range(60, 200, 7):
        for line in paint.wrap(
            "資料庫路徑不能有中文，貼之前看一眼。我們開始吧！好嗎？", width, 13, 400
        )[1:]:
            assert line[0] not in "，。、；：！？）」", (width, line)


def test_every_line_has_english_with_matching_placeholders() -> None:
    placeholder = re.compile(r"\{\w+\}")
    for line_id, zh in F.LINES.items():
        assert zh in EN, f"{line_id} 沒有英文翻譯"
        assert sorted(placeholder.findall(zh)) == sorted(placeholder.findall(EN[zh])), line_id
    i18n.set_language("en")
    assert F.pick_form("ngs", set(), rng=FakeRng(0.5, 0)).text == (
        "All set. Press start and let the data flow."
    )
    assert "Gaoping River Boy Band" in F.line_text("egg-1")
    assert F.line_text("done-4") == "This batch is done. Over to you."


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
        assert len(keys) == len(set(keys)) > 50, f"{name} 有重複或太少"
    from src.utils.translations import MODULES

    zh_keys = set(MODULES["fish"])
    for module, table in MODULES.items():
        if module != "fish":
            assert not (zh_keys & set(table)), f"同一個中文鍵不可出現在兩個翻譯檔: {module}"
