"""說明卡片 (區塊標題旁的「?」) 的測試: 內容檔、連結格式、翻譯、互動、位置計算、真實字型下的版面

內容在 src/ui/help_cards.py; 元件 (HelpButton、HelpPopup、place_card) 在 src/ui/widgets.py。
需要真實字型的版面量測在真實視窗平台的子行程裡做 (offscreen 沒有字型); 沒有桌面可用時略過。
"""

import ast
from collections.abc import Iterator
import importlib
import json
import os
from pathlib import Path
import re
from string import Formatter
import subprocess
import sys
from urllib.parse import urlparse

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QPoint, QRect, QSize, Qt, QUrl
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QScrollArea, QVBoxLayout, QWidget

from src.ui import help_cards, widgets
from src.ui.help_cards import CARDS, LONG_CARDS, RESULTS_FILE, RESULTS_TABLE, HelpEntry, HelpLink
from src.ui.theme import apply_theme
from src.ui.widgets import HelpButton, HelpPopup, SectionHeader, place_card
from src.utils import i18n
from src.utils.translations import EN

ROOT = Path(__file__).resolve().parent.parent
MAX_BODY_CHARS = 120  # 規格約 120 個中文字 (只算中文字與全形標點, 不算英數); 流程類 LONG_CARDS 例外
CJK_CHARS = re.compile(r"[\u3400-\u9fff\u3000-\u303f\uff00-\uffef]")
MAX_LINKS = 3
# 連結的主機清單: 只放官方文件、原始論文與規定要連的資料庫; 新增主機要在這裡寫理由
LINK_HOSTS: dict[str, str] = {
    "cutadapt.readthedocs.io": "cutadapt 官方文件",
    "github.com": "VSEARCH 官方專案頁",
    "doi.org": "論文 DOI",
    "ftp.ncbi.nlm.nih.gov": "NCBI 官方 FTP 的說明檔與下載位置",
    "www.ncbi.nlm.nih.gov": "NCBI 官方文件",
    "www.fishbase.se": "FishBase",
    "taicol.tw": "TaiCOL",
    "fishdb.sinica.edu.tw": "臺灣魚類資料庫",
}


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


def all_links() -> list[HelpLink]:
    return [link for entry in CARDS.values() for link in entry.links]


# --- 內容檔 ---


def _id_literals() -> set[str]:
    """src/ui 底下 (除了內容檔本身) 出現的字串常值中, 是說明卡片編號的那些"""
    found: set[str] = set()
    for path in (ROOT / "src" / "ui").glob("*.py"):
        if path.name == "help_cards.py":
            continue
        for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
            if isinstance(node, ast.Constant) and isinstance(node.value, str):
                found.add(node.value)
    return found & set(CARDS)


def test_every_card_is_used_and_every_used_id_exists(app: QApplication) -> None:
    """內容檔沒有死條目: 每則都被某個「?」用到 (程式裡的字串或結果頁的對照表); 缺的編號在建立時就會 KeyError"""
    used = _id_literals() | set(RESULTS_TABLE.values()) | set(RESULTS_FILE.values())
    assert len(CARDS) >= 15, "卡片數量不合理: 內容檔可能被清空"
    assert set(CARDS) == used, f"沒被用到: {set(CARDS) - used}"
    with pytest.raises(KeyError, match="unknown help card"):
        HelpButton("no-such-card")


def test_ids_have_the_screen_that_shows_them() -> None:
    """ui_preview 的每個 help- 狀態對應一則卡片, 反過來每則卡片都有狀態 (狀態會斷言畫面上恰好一個「?」)"""
    sys.path.insert(0, str(ROOT / "scripts"))
    ui_preview = importlib.import_module("ui_preview")

    assert {n.removeprefix("help-") for n in ui_preview.STATES if n.startswith("help-")} == set(
        CARDS
    )


def test_links_are_https_well_formed_and_few() -> None:
    links = all_links()
    assert len(links) >= 20, "連結太少: 內容檔可能被清空"
    for card_id, entry in CARDS.items():
        assert len(entry.links) <= MAX_LINKS, card_id
        assert len({link.url for link in entry.links}) == len(entry.links), f"{card_id} 連結重複"
    for link in links:
        parts = urlparse(link.url)
        assert parts.scheme == "https", link.url
        assert parts.hostname in LINK_HOSTS, f"未列入主機清單: {link.url}"
        assert not re.search(r"\s", link.url), link.url
        assert link.label.strip(), link.url
    assert not re.search(r"[！!]", "".join(e.body for e in CARDS.values())), "不用驚嘆號"


def test_link_rule_detects_bad_urls() -> None:
    """偵測規則自身的反例 (規則寫壞時這裡先紅)"""
    bad = [
        "http://cutadapt.readthedocs.io/",
        "https://example.com/x",
        "https://doi.org/10.1/ x",
    ]
    for url in bad:
        parts = urlparse(url)
        ok = parts.scheme == "https" and parts.hostname in LINK_HOSTS and not re.search(r"\s", url)
        assert not ok, url


# 外部檔案的大小會變 (NCBI 的 accession2taxid 與 taxdb 每週更新): 卡片與連結不寫死「約 2.7 GB」這類數字
FILE_SIZE = re.compile(r"\d[\d.,]*\s*(?:[KMGT]i?B)\b")


def test_cards_do_not_hardcode_download_sizes() -> None:
    """中英文的卡片內文與連結文字都不可有檔案大小的數字 (過期了沒有人會發現)"""
    texts = [entry.body for entry in CARDS.values()] + [link.label for link in all_links()]
    assert len(texts) > len(CARDS), "空跑防護: 要掃得到內文與連結"
    for text in texts:
        assert not FILE_SIZE.search(text), text
        assert text in EN, text
        assert not FILE_SIZE.search(EN[text]), EN[text]


def test_size_rule_detects_hardcoded_sizes() -> None:
    """偵測規則自身的正反例"""
    for text in ("檔案很大（約 2.7 GB）", "taxdb.tar.gz (about 66 MB)", "about 1,024 KB", "4.4GiB"):
        assert FILE_SIZE.search(text), text
    for text in ("檔案有數 GB，NCBI 每週更新。", "several GB", "Q30", "150 bp", "MiFish-U"):
        assert not FILE_SIZE.search(text), text


def test_link_host_list_has_no_dead_entries() -> None:
    hosts = {urlparse(link.url).hostname for link in all_links()}
    assert set(LINK_HOSTS) == hosts


def test_body_length_and_fields() -> None:
    for card_id, entry in CARDS.items():
        assert entry.title and entry.body, card_id
        if card_id in LONG_CARDS:
            assert "\n" in entry.body, f"{card_id}: 流程類應逐步驟分行"
        else:
            count = len(CJK_CHARS.findall(entry.body))
            assert count <= MAX_BODY_CHARS, (card_id, count)
            assert "\n" not in entry.body, card_id
    assert set(CARDS) >= LONG_CARDS


def _fields(text: str) -> set[str]:
    return {name for _, name, _, _ in Formatter().parse(text) if name}


def test_every_card_text_has_an_english_translation() -> None:
    keys: list[str] = []
    for entry in CARDS.values():
        keys += [entry.title, entry.body, *(link.label for link in entry.links)]
    keys += ["說明：{title}", "無法開啟瀏覽器，網址：{url}"]
    for key in keys:
        assert key in EN, f"沒有英文翻譯: {key[:30]}"
        assert _fields(EN[key]) == _fields(key), key
        assert not re.search(r"[㐀-鿿]", EN[key]), f"英文裡有中文: {key[:30]}"


def test_translation_check_detects_missing_entry(monkeypatch: pytest.MonkeyPatch) -> None:
    """探針: 拿掉一則翻譯, 上面的檢查要紅"""
    entry = CARDS["db-taxdb"]
    patched = {k: v for k, v in EN.items() if k != entry.body}
    monkeypatch.setattr(sys.modules[__name__], "EN", patched)
    with pytest.raises(AssertionError, match="沒有英文翻譯"):
        test_every_card_text_has_an_english_translation()


# --- 內文引用的介面名稱 ---

QUOTED = re.compile(r"「([^」]+)」")
# 內文用「」引用、但不是介面字串的詞 (資料值或檔名格式); 每筆附理由, 沒被任何卡片引用的是死條目
QUOTE_EXEMPT: dict[str, str] = {
    "—": "結果表裡「沒有算」的資料值, 不是介面名稱",
    "月.日_N=樣本數": "Sanger 結果檔的檔名格式, 不是介面名稱",
}
MIN_QUOTES = 6  # 空跑防護: 全部卡片至少要掃到這麼多處引用


def _quote_problems(cards: dict[str, HelpEntry], en: dict[str, str]) -> list[str]:
    """卡片內文引用的介面名稱: 中文必須是介面字串 (EN 的鍵), 英文卡片必須逐字含對應的英文"""
    problems: list[str] = []
    for card_id, entry in cards.items():
        for name in QUOTED.findall(entry.body):
            if name in QUOTE_EXEMPT:
                continue
            if name not in en:
                problems.append(f"{card_id}: 「{name}」不是介面上的字串")
            elif en[name] not in en.get(entry.body, ""):
                problems.append(f"{card_id}: 英文卡片沒有逐字含「{name}」的英文 {en[name]!r}")
    return problems


def test_quoted_names_are_real_ui_strings_in_both_languages() -> None:
    quotes = [name for entry in CARDS.values() for name in QUOTED.findall(entry.body)]
    assert len(quotes) >= MIN_QUOTES, "掃到的引用太少: 檢查可能沒有真的在掃"
    assert _quote_problems(CARDS, EN) == []
    assert set(QUOTE_EXEMPT) <= set(quotes), f"豁免清單有死條目: {set(QUOTE_EXEMPT) - set(quotes)}"


def test_quote_rule_detects_wrong_names() -> None:
    """偵測規則自身的反例: 不存在的介面名稱、英文卡片與按鈕名不一致, 都要被抓到"""
    en = {"確認學名": "Check names", "介面例句「確認學名」": "Press Check species."}
    cards = {
        "a": HelpEntry("t", "介面例句「確認學名」"),
        "b": HelpEntry("t", "介面例句「不存在的按鈕」"),
    }
    problems = _quote_problems(cards, en | {"介面例句「不存在的按鈕」": "x"})
    assert len(problems) == 2
    assert "a:" in problems[0] and "Check names" in problems[0]
    assert "b:" in problems[1] and "不是介面上的字串" in problems[1]


# --- 位置計算 (純函式) ---

BOUNDS = QRect(0, 0, 1000, 600)
CARD = QSize(340, 200)


def test_place_card_prefers_below_and_aligns_left_edges() -> None:
    anchor = QRect(300, 100, 16, 16)
    assert place_card(CARD, anchor, BOUNDS, 4) == (QPoint(300, 120), 200)


def test_place_card_goes_above_when_no_room_below() -> None:
    anchor = QRect(300, 500, 16, 16)
    spot, height = place_card(CARD, anchor, BOUNDS, 4)
    assert (spot, height) == (QPoint(300, 500 - 4 - 200), 200)


def test_place_card_is_clamped_horizontally() -> None:
    right, _ = place_card(CARD, QRect(950, 100, 16, 16), BOUNDS, 4)
    assert right.x() + CARD.width() <= BOUNDS.right() + 1 - 4
    left, _ = place_card(CARD, QRect(-20, 100, 16, 16), BOUNDS, 4)
    assert left.x() >= BOUNDS.left() + 4


@pytest.mark.parametrize("y", [0, 60, 200, 290, 400, 560, 584])
def test_place_card_never_covers_the_anchor_when_a_side_fits(y: int) -> None:
    anchor = QRect(400, y, 16, 16)
    spot, height = place_card(CARD, anchor, BOUNDS, 4)
    body = QRect(spot, QSize(CARD.width(), height))
    assert height == CARD.height()
    assert not body.intersects(anchor)
    assert BOUNDS.contains(body)


@pytest.mark.parametrize("x", [-20, 0, 500, 950, 990])
@pytest.mark.parametrize("y", [0, 200, 584])
def test_place_card_keeps_the_edge_distance_to_the_window(x: int, y: int) -> None:
    """卡片距視窗四邊至少 edge (與 anchor 的間距 gap 另計)"""
    spot, height = place_card(CARD, QRect(x, y, 16, 16), BOUNDS, 4, 12)
    body = QRect(spot, QSize(CARD.width(), height))
    assert body.left() - BOUNDS.left() >= 12
    assert body.top() - BOUNDS.top() >= 12
    assert BOUNDS.right() - body.right() >= 12
    assert BOUNDS.bottom() - body.bottom() >= 12


def test_place_card_region_anchor_puts_the_card_below_the_whole_block() -> None:
    region = QRect(300, 100, 400, 150)
    spot, height = place_card(CARD, region, BOUNDS, 4, 12)
    assert spot == QPoint(300, region.bottom() + 1 + 4)
    assert height == CARD.height()


@pytest.mark.parametrize("y", [0, 150, 290, 400, 584])
def test_place_card_caps_the_height_when_neither_side_fits(y: int) -> None:
    """上下都放不下整張卡片: 取空間較大的一側並縮短高度, 仍不蓋住 anchor、不超出視窗"""
    tall = QSize(340, 700)
    anchor = QRect(400, y, 16, 16)
    spot, height = place_card(tall, anchor, BOUNDS, 4)
    body = QRect(spot, QSize(tall.width(), height))
    assert height < tall.height()
    assert not body.intersects(anchor)
    assert BOUNDS.contains(body)


# --- 互動 (offscreen) ---


@pytest.fixture
def host(app: QApplication) -> Iterator[tuple[QWidget, SectionHeader]]:
    window = QWidget()
    window.resize(900, 540)
    header = SectionHeader("標題", "db-taxdb", window)
    header.move(120, 80)
    window.show()
    QTest.qWait(30)
    yield window, header
    for top in QApplication.topLevelWidgets():
        top.close()


def test_section_header_keeps_its_height_and_title_position(
    host: tuple[QWidget, SectionHeader],
) -> None:
    """放了「?」之後標題列高度與標題位置不變 (只佔標題右側的空位)"""
    _window, header = host
    bare = SectionHeader("標題", None)
    bare.move(120, 80)
    bare.resize(header.size())
    assert header.height() == bare.height() == widgets.SIZE["section_h"]
    assert header.title.pos() == bare.title.pos()
    assert header.help_button is not None and bare.help_button is None
    button = header.help_button
    assert button.x() > header.title.x() + header.title.sizeHint().width() - 1
    assert button.height() <= header.height()


def test_click_toggles_one_card(host: tuple[QWidget, SectionHeader]) -> None:
    _window, header = host
    button = header.help_button
    assert button is not None
    assert not button.is_open()
    button.click()
    assert button.is_open()
    popup = button.popup
    assert isinstance(popup, HelpPopup)
    assert popup.title_label.text() == CARDS["db-taxdb"].title
    assert len(popup.link_buttons) == len(CARDS["db-taxdb"].links)
    button.click()
    assert not button.is_open()


def test_press_that_just_closed_the_card_does_not_reopen_it(
    host: tuple[QWidget, SectionHeader],
) -> None:
    """卡片開著時點「?」: 同一下點擊先讓卡片關閉 (點卡片外), 不可緊接著又被按鈕重新打開"""
    _window, header = host
    button = header.help_button
    assert button is not None
    button.click()
    assert button.popup is not None
    button.popup.close()  # 模擬: 點到卡片外, 卡片先關
    QTest.mousePress(button, Qt.MouseButton.LeftButton)
    QTest.mouseRelease(button, Qt.MouseButton.LeftButton)
    assert not button.is_open(), "剛關閉就被同一下點擊重開"
    # 過了寬限時間後的點擊照常打開
    button._closed_at -= HelpButton.CLOSE_GRACE + 0.1
    QTest.mouseClick(button, Qt.MouseButton.LeftButton)
    assert button.is_open()


def test_escape_closes_and_returns_focus_to_the_button(
    host: tuple[QWidget, SectionHeader],
) -> None:
    window, header = host
    button = header.help_button
    assert button is not None
    button.setFocus()
    QTest.keyClick(button, Qt.Key.Key_Return)  # 鍵盤開啟
    assert button.is_open()
    popup = button.popup
    assert popup is not None
    QTest.keyClick(popup, Qt.Key.Key_Escape)
    assert not button.is_open()
    assert window.focusWidget() is button


def test_space_also_opens(host: tuple[QWidget, SectionHeader]) -> None:
    _window, header = host
    button = header.help_button
    assert button is not None
    button.setFocus()
    QTest.keyClick(button, Qt.Key.Key_Space)
    assert button.is_open()


def test_help_button_is_a_tab_stop_with_names(host: tuple[QWidget, SectionHeader]) -> None:
    _window, header = host
    button = header.help_button
    assert button is not None
    assert button.focusPolicy() == Qt.FocusPolicy.TabFocus
    assert button.toolTip() == "", "懸停提示只留三種，「?」不加"
    assert CARDS["db-taxdb"].title in button.accessibleName()


def test_link_opens_with_the_shared_open_function(
    host: tuple[QWidget, SectionHeader], monkeypatch: pytest.MonkeyPatch
) -> None:
    _window, header = host
    opened: list[str] = []
    monkeypatch.setattr(widgets, "open_url", lambda url: opened.append(url.toString()) or True)
    button = header.help_button
    assert button is not None
    button.click()
    assert button.popup is not None
    link = button.popup.link_buttons[0]
    QTest.keyClick(link, Qt.Key.Key_Return)  # Enter 也能開連結
    assert opened == [CARDS["db-taxdb"].links[0].url]
    assert not button.is_open()


def test_link_failure_is_shown_with_the_url(
    host: tuple[QWidget, SectionHeader], monkeypatch: pytest.MonkeyPatch
) -> None:
    """開不了瀏覽器時不可無聲: 卡片裡寫出網址, 卡片保持開啟"""
    _window, header = host
    monkeypatch.setattr(widgets, "open_url", lambda _url: False)
    button = header.help_button
    assert button is not None
    button.click()
    popup = button.popup
    assert popup is not None
    popup.link_buttons[0].click()
    assert button.is_open()
    assert popup.error_label.isVisibleTo(popup)
    assert CARDS["db-taxdb"].links[0].url in popup.error_label.text()


def test_card_is_translated_in_english(host: tuple[QWidget, SectionHeader]) -> None:
    window, _header = host
    i18n.set_language("en")
    english = SectionHeader("Title", "db-taxdb", window)
    button = english.help_button
    assert button is not None
    popup = HelpPopup("db-taxdb", window)
    assert popup.title_label.text() == EN[CARDS["db-taxdb"].title]
    assert popup.link_buttons[0].text() == EN[CARDS["db-taxdb"].links[0].label]
    assert button.toolTip() == ""
    assert isinstance(CARDS["db-taxdb"], HelpEntry)
    assert QUrl(CARDS["db-taxdb"].links[0].url).isValid()
    assert help_cards.CARDS is CARDS


def test_region_of_a_section_header_is_the_header_plus_the_block_under_it(
    app: QApplication,
) -> None:
    """SectionHeader 的區塊 = 標題列加同一個版面裡緊接在下面的元件 (卡片、面板)"""
    window = QWidget()
    layout = QVBoxLayout(window)
    header = SectionHeader("標題", "db-taxdb")
    block = QWidget()
    block.setFixedHeight(120)
    layout.addWidget(header)
    layout.addSpacing(8)
    layout.addWidget(block)
    layout.addWidget(QWidget())  # 再下一個不算
    window.resize(500, 400)
    window.show()
    QTest.qWait(30)
    assert header.help_button is not None and header.help_button.region is not None
    region = header.help_button.region()
    assert region is not None
    expected = QRect(header.mapToGlobal(QPoint(0, 0)), header.size()).united(
        QRect(block.mapToGlobal(QPoint(0, 0)), block.size())
    )
    assert region == expected
    window.close()


def test_click_scrolls_the_button_into_view_first(app: QApplication) -> None:
    """「?」被捲出可視範圍時 (只可能是程式點擊), 開卡前先把它捲進來"""
    scroll = QScrollArea()
    scroll.setWidgetResizable(True)
    body = QWidget()
    layout = QVBoxLayout(body)
    layout.addSpacing(900)
    header = SectionHeader("標題", "db-taxdb")
    layout.addWidget(header)
    layout.addSpacing(900)
    scroll.setWidget(body)
    scroll.resize(500, 300)
    scroll.show()
    QTest.qWait(30)
    button = header.help_button
    assert button is not None
    assert scroll.verticalScrollBar().value() == 0 and button.visibleRegion().isEmpty()
    button.click()
    assert scroll.verticalScrollBar().value() > 0
    assert not button.visibleRegion().isEmpty()
    assert button.popup is not None and button.popup.isVisible()
    button.popup.close()
    scroll.close()


@pytest.mark.parametrize("card_id", sorted(LONG_CARDS))
def test_capped_card_body_never_cuts_a_line_in_half(app: QApplication, card_id: str) -> None:
    """內文要捲動 (卡片被限制高度) 時, 可見高度落在整行邊界, 最後一行不被切半; 各行 (步驟) 之間有段距"""
    popup = HelpPopup(card_id)
    popup.ensurePolished()
    inner = widgets.SIZE["help_w"] - 2 * widgets.SIZE["help_pad"]
    assert len(popup.body_labels) == CARDS[card_id].body.count("\n") + 1
    cuts = popup._line_bottoms(inner)
    full = popup.body_scroll.height()
    assert full == cuts[-1]
    gap = popup._body_layout.spacing()
    assert gap > 0
    popup._sync_size(max_height=popup.body_size().height() - 61)  # 比完整內文少 61px
    shown = popup.body_scroll.height()
    assert shown < full and shown in cuts, (shown, cuts)
    popup.deleteLater()


# --- 真實字型下的版面 ---

LAYOUT_SCAN = r"""
import json, sys, tempfile
from pathlib import Path

root = Path(sys.argv[1])
sys.path.insert(0, str(root))
sys.path.insert(0, str(root / "scripts"))
import ui_preview

from PySide6.QtCore import QPoint, QRect
from PySide6.QtWidgets import QApplication

from src.ui.theme import apply_theme
from src.ui.widgets import HelpButton, HelpPopup, SectionHeader
from src.utils import i18n, ui_state

ui_state.STATE_FILE = Path(tempfile.mkdtemp()) / "ui_state.json"
app = QApplication([])
apply_theme(app)
MARGIN = 20
out = {}
names = sorted(n for n in ui_preview.STATES if n.startswith("help-"))
for language, size in json.loads(sys.argv[2]):
    i18n.set_language(language)
    for name in names:
        window, target = ui_preview.open_state(name, size)
        ui_preview.render_state(name, window, target)
        popups = [w for w in app.topLevelWidgets() if isinstance(w, HelpPopup) and w.isVisible()]
        info = {"popups": len(popups)}
        if len(popups) == 1:
            popup = popups[0]
            body = QRect(popup.x() + MARGIN, popup.y() + MARGIN, popup.width() - 2 * MARGIN,
                         popup.height() - 2 * MARGIN)
            origin = window.mapToGlobal(QPoint(0, 0))
            win = QRect(origin, window.size())
            button = next(b for b in app.allWidgets() if isinstance(b, HelpButton) and b.popup is popup)
            brect = QRect(button.mapToGlobal(QPoint(0, 0)), button.size())
            parent = button.parentWidget()
            row = QRect(parent.mapToGlobal(QPoint(0, 0)), parent.size()) if isinstance(parent, SectionHeader) else brect
            region = button.region() if button.region is not None else None
            gaps = [body.left() - win.left(), body.top() - win.top(),
                    win.right() - body.right(), win.bottom() - body.bottom()]
            link_w = max([b.width() for b in popup.link_buttons], default=0)
            info.update(
                inside=win.contains(body),
                hits_button=body.intersects(brect),
                hits_row=body.intersects(row),
                used_region=popup.used_region,
                has_region=region is not None,
                hits_region=region is not None and body.intersects(region),
                region=None if region is None else [region.x(), region.y(), region.width(), region.height()],
                edge_gap=min(gaps),
                scrolls=popup.body_scroll.verticalScrollBar().maximum() > 0,
                body=[body.x(), body.y(), body.width(), body.height()],
                window=[win.x(), win.y(), win.width(), win.height()],
                button=[brect.x(), brect.y(), brect.width(), brect.height()],
                row=[row.x(), row.y(), row.width(), row.height()],
                button_visible=not button.visibleRegion().isEmpty(),
                link_fits=link_w <= body.width() - 2 * 16,
                body_h=body.height(),
            )
        out[f"{language}:{size}:{name}"] = info
        for top in app.topLevelWidgets():
            if top is window:
                window._rebuilding = True
            top.close()
        app.processEvents()
print("RESULT=" + json.dumps(out))
"""

# 沒有桌面時 Qt 印在 stderr 的訊息 (Linux 容器實測); 只有這種情況才略過版面掃描
NO_DISPLAY = ("no Qt platform plugin could be initialized", "could not connect to display")
MIN_EDGE = 12  # 卡片距視窗邊緣的下限 (寫死: 不跟 tokens 連動, 才抓得到有人把 help_edge 改小)
SCAN_COMBOS = [["zh", "1040x660"], ["zh", "900x540"], ["en", "900x540"]]


@pytest.fixture(scope="module")
def layout_result() -> dict[str, dict]:
    env = {k: v for k, v in os.environ.items() if k != "QT_QPA_PLATFORM"}
    # 卡片是彈出視窗: 掃描途中別的視窗搶走焦點 (同時在跑別的截圖、使用者點了別的視窗) 就會被關掉,
    # 所以失敗時重跑一次。仍然失敗就是真的壞了, 不可以當成「平台不可用」略過 (曾因此漏看)。
    for _attempt in range(2):
        run = subprocess.run(
            [sys.executable, "-X", "utf8", "-c", LAYOUT_SCAN, str(ROOT), json.dumps(SCAN_COMBOS)],
            cwd=ROOT,
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=600,
            check=False,
        )
        if run.returncode == 0:
            break
    if run.returncode != 0:
        if any(text in run.stderr for text in NO_DISPLAY):
            pytest.skip(f"真實視窗平台不可用: {run.stderr[-300:]}")
        pytest.fail(f"版面掃描連續兩次失敗 (不是平台不可用):\n{run.stderr[-1500:]}")
    line = next(ln for ln in run.stdout.splitlines() if ln.startswith("RESULT="))
    return json.loads(line.removeprefix("RESULT="))


def test_cards_stay_inside_the_window_and_off_their_title(
    layout_result: dict[str, dict],
) -> None:
    """每則卡片在中文 1040x660、中文 900x540 與英文 900x540 下: 完整在視窗內, 不蓋住「?」與它的標題列"""
    assert len(layout_result) == len(CARDS) * len(SCAN_COMBOS), (
        "沒量到全部組合：檢查可能沒有真的在量"
    )
    for key, info in layout_result.items():
        assert info["popups"] == 1, (key, info)
        assert info["inside"], (key, info["body"], info["window"])
        assert not info["hits_button"], key
        assert not info["hits_row"], key
        assert info["link_fits"], key
        assert info["edge_gap"] >= MIN_EDGE, (key, "距視窗邊緣", info["edge_gap"])
        if info["used_region"]:
            assert not info["hits_region"], (
                key,
                "卡片蓋住它說明的區塊",
                info["body"],
                info["region"],
            )
        assert info["button_visible"], f"{key}: 「?」不在可見範圍內"


# 區塊上下都放不下整張卡片、退回貼著「?」的卡片 (組合: 卡片): 視窗矮 (540) 而區塊高。
# 卡片內文已精簡到資訊不減的最短 (2026-12 逐則改寫, 7 則減為 2 則), 剩下的兩則在英文 900x540 差:
# ngs-flow 51px (九步驟已一步一段, 區塊是整個進度面板), ngs-primer 22px (區塊是設定對話框的整組欄位)。
# 兩則退回後都不必捲動。新增卡片或改版面讓清單變動時, 先確認是正常的退回再改這份清單。
EXPECTED_FALLBACKS = {
    "en:900x540:help-ngs-flow",
    "en:900x540:help-ngs-primer",
}


def test_cards_use_their_region_unless_it_cannot_fit(layout_result: dict[str, dict]) -> None:
    """每則卡片以它說明的區塊為參考 (不蓋住區塊); 退回貼著「?」的只能是清單內的那幾則"""
    with_region = {k: v for k, v in layout_result.items() if v["has_region"]}
    assert len(with_region) >= len(layout_result) - 4 * len(SCAN_COMBOS), "大部分卡片都該有區塊"
    fallbacks = {k for k, v in with_region.items() if not v["used_region"]}
    assert fallbacks == EXPECTED_FALLBACKS, sorted(fallbacks ^ EXPECTED_FALLBACKS)


# 內文要在卡片裡捲動的組合 (卡片連貼著「?」都放不下): 目前沒有; 變多會紅, 變少要把這裡清掉
EXPECTED_SCROLLS: set[str] = set()


def test_cards_need_no_scrolling_in_the_scanned_windows(layout_result: dict[str, dict]) -> None:
    """中文 1040x660、中文與英文 900x540 下, 每則卡片都一次看完 (不在卡片內捲動)"""
    scrolls = {k for k, v in layout_result.items() if v["scrolls"]}
    assert scrolls == EXPECTED_SCROLLS, sorted(scrolls ^ EXPECTED_SCROLLS)
