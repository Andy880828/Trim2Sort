"""說明視窗 (doc_viewer.py) 與 Markdown 轉換 (doc_markdown.py) 的測試

不需要人操作: offscreen 平台 (沒有系統字型, 排版數值照樣有效)。連結一律換掉 open_url,
不會真的開啟瀏覽器或檔案。
"""

from collections.abc import Iterator
import os
from pathlib import Path
import re

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QCoreApplication, Qt, QUrl
from PySide6.QtGui import QTextCursor
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QWidget

from src.ui import doc_markdown, doc_viewer, tokens
from src.ui.doc_viewer import DocSource, DocViewer
from src.ui.theme import apply_theme
from src.ui.widgets import IconButton
from src.utils import i18n
from src.utils.i18n import tr
from src.utils.path_utils import get_changelog_path, get_readme_path, get_workspace_root

GUIDE = """# 標題

開頭一段。

## 第一章

第一章的內容，
接著第二行。

### 第一節

- 項目一
- 項目二
  接續行

| 欄位 | 說明 |
| --- | --- |
| `code` | 表格內容 |

> 注意事項

```bash
# 不是標題
uv run pytest
```

## 第二章

連結：[說明](https://example.com/page)、[日誌](CHANGELOG.md)、[本章](#第一章)、
[文件](notes.txt)、[不存在](missing.txt)。

### 第二節

最後一節。
""" + "\n".join(f"填充第 {i} 行。\n" for i in range(120))

CHANGELOG = """# 更新日誌

## v2.0.0 - 2026-12-12

新版。

**介面**

- 變更一

## v1.0.0 - 2026-01-01

舊版。
"""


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


class Recorder:
    """替身: 記下被開啟的網址與顯示的錯誤"""

    def __init__(self) -> None:
        self.opened: list[str] = []
        self.errors: list[tuple[str, str]] = []

    def open_url(self, url: QUrl) -> bool:
        self.opened.append(url.toString())
        return True

    def error(self, title: str, message: str) -> None:
        self.errors.append((title, message))


@pytest.fixture
def docs(tmp_path: Path) -> Path:
    (tmp_path / "GUIDE.md").write_text(GUIDE, encoding="utf-8")
    (tmp_path / "CHANGELOG.md").write_text(CHANGELOG, encoding="utf-8")
    (tmp_path / "notes.txt").write_text("notes", encoding="utf-8")
    return tmp_path


@pytest.fixture
def recorder(monkeypatch: pytest.MonkeyPatch) -> Recorder:
    rec = Recorder()
    monkeypatch.setattr(doc_viewer, "open_url", rec.open_url)
    return rec


def make_viewer(docs: Path, rec: Recorder) -> DocViewer:
    sources = (
        DocSource("guide", tr("使用說明"), docs / "GUIDE.md", (2, 3)),
        DocSource("changelog", tr("更新日誌"), docs / "CHANGELOG.md", (2,)),
    )
    viewer = DocViewer(sources, rec.error)
    viewer.resize(880, 640)
    return viewer


@pytest.fixture
def viewer(app: QApplication, docs: Path, recorder: Recorder) -> Iterator[DocViewer]:
    v = make_viewer(docs, recorder)
    assert v.open("guide")
    settle()
    yield v
    v.close()


def settle() -> None:
    for _ in range(4):
        QCoreApplication.processEvents()


def toc_texts(v: DocViewer) -> list[str]:
    return [v.toc.item(i).text() for i in range(v.toc.count())]


# --- Markdown 轉換 ---


def test_headings_have_levels_slugs_and_ignore_code_fences() -> None:
    result = doc_markdown.render(GUIDE)
    assert [(h.level, h.text) for h in result.headings] == [
        (1, "標題"),
        (2, "第一章"),
        (3, "第一節"),
        (2, "第二章"),
        (3, "第二節"),
    ]
    assert result.headings[1].slug == "第一章"
    assert "# 不是標題" in result.html, "圍欄程式碼裡的 # 是程式碼, 不是標題"


def test_duplicate_headings_get_unique_slugs() -> None:
    result = doc_markdown.render("## 步驟\n\n## 步驟\n\n## 步驟\n")
    assert [h.slug for h in result.headings] == ["步驟", "步驟-1", "步驟-2"]


def test_markdown_elements_become_styled_html() -> None:
    html = doc_markdown.render(GUIDE).html
    assert html.count("<table") == 2 + 1  # 表格、引言、程式碼區塊
    assert doc_markdown.QUOTE_ICON_RESOURCE in html and tokens.WARNING_BG in html
    assert tokens.LOG_BG in html, "程式碼區塊用 Log 同色的底"
    assert f"background-color: {tokens.PANEL}" in html, "表頭底色"
    assert "<code>" in html and "<ul>" in html


def test_inline_markup_and_urls() -> None:
    html = doc_markdown.inline_html("**粗** *斜* `a<b` https://doi.org/10.1/x。 [t](https://e.com)")
    assert "<b>粗</b>" in html and "<i>斜</i>" in html
    assert "a&lt;b" in html
    assert '<a href="https://doi.org/10.1/x">https://doi.org/10.1/x</a>。' in html
    assert '<a href="https://e.com">t</a>' in html


def test_code_span_keeps_markup_characters_literal() -> None:
    html = doc_markdown.inline_html("`*DUPE*` 與 `**x**`")
    assert "<i>" not in html and "<b>" not in html
    assert "*DUPE*" in html


def test_cjk_line_breaks_do_not_become_spaces() -> None:
    html = doc_markdown.render("中文第一行，\n接著第二行\nEnglish line\nanother").html
    assert "中文第一行，接著第二行" in html
    assert "English line another" in html


def test_nested_list_item_can_hold_a_code_fence() -> None:
    html = doc_markdown.render("- 步驟：\n\n  ```bash\n  uv run x\n  ```\n- 下一項\n").html
    assert html.count("<li>") == 2 and "uv run x" in html
    first, second = html.index("<li>"), html.rindex("<li>")
    assert first < html.index("<pre") < second, "圍欄要在第一個項目裡面, 不是接在清單後面"
    assert html.count("<ul>") == 1, "圍欄不可把清單切成兩份"


def test_ordered_list_keeps_numbering_start() -> None:
    assert 'start="3"' in doc_markdown.render("3. 三\n4. 四\n").html


# --- 真正的文件 ---


@pytest.mark.parametrize("path", [get_readme_path(), get_changelog_path()])
def test_real_documents_render_with_headings_laid_out_as_headings(
    app: QApplication, path: Path, recorder: Recorder
) -> None:
    """轉換出的標題數要與排版後文件裡的標題區塊數相同, 否則目錄會指錯位置"""
    source = DocSource("doc", "doc", path, (2, 3))
    v = DocViewer((source,), recorder.error)
    assert v.open("doc")
    expected = list(doc_markdown.render(path.read_text(encoding="utf-8")).headings)
    assert expected, "文件沒有任何標題: 測試可能沒有真的在驗"
    assert len(v.headings()) == len(expected), "標題數不一致時視窗會放棄目錄"
    assert recorder.errors == []
    v.close()


def test_real_guide_toc_has_two_levels_and_changelog_only_versions(
    app: QApplication, recorder: Recorder
) -> None:
    guide = DocSource("guide", "g", get_readme_path(), (2, 3))
    changelog = DocSource("changelog", "c", get_changelog_path(), (2,))
    v = DocViewer((guide, changelog), recorder.error)
    assert v.open("guide")
    levels = {v.toc.item(i).data(doc_viewer.LEVEL_ROLE) for i in range(v.toc.count())}
    assert levels == {2, 3}
    top = [
        v.toc.item(i).text()
        for i in range(v.toc.count())
        if v.toc.item(i).data(doc_viewer.LEVEL_ROLE) == 2
    ]
    assert top[0] == "快速開始" and top[-1] == "引用" and "常見問題" in top
    assert "未來規劃" not in top
    assert v.show_document("changelog")
    versions = toc_texts(v)
    assert versions and all(
        re.fullmatch(r"v\d+\.\d+\.\d+ - \d{4}-\d{2}-\d{2}", t) for t in versions
    )
    v.close()


def test_readme_has_no_dangling_links_or_removed_sections() -> None:
    """文件內的連結: 相對路徑指向存在的檔案、錨點對得到標題 (引用已刪除章節的連結會在這裡紅)"""
    root = get_workspace_root()
    for path in (
        get_readme_path(),
        get_changelog_path(),
        root / "app" / "docs" / "ARCHITECTURE.md",
    ):
        text = path.read_text(encoding="utf-8")
        slugs = {h.slug for h in doc_markdown.render(text).headings}
        for target in re.findall(r"\]\(([^)\s]+)\)", text):
            if target.startswith(("http://", "https://", "mailto:")):
                continue
            file_part, _, fragment = target.partition("#")
            if file_part:
                assert (path.parent / file_part).exists(), f"{path.name}: 連結的檔案不存在 {target}"
            if fragment and not file_part:
                assert fragment in slugs, f"{path.name}: 錨點對不到標題 {target}"
        assert "未來規劃" not in text, f"{path.name} 還有「未來規劃」"


# --- 目錄 ---


def test_toc_comes_from_headings_with_levels(viewer: DocViewer) -> None:
    assert toc_texts(viewer) == ["第一章", "第一節", "第二章", "第二節"]
    levels = [viewer.toc.item(i).data(doc_viewer.LEVEL_ROLE) for i in range(viewer.toc.count())]
    assert levels == [2, 3, 2, 3]
    assert "標題" not in toc_texts(viewer), "一級標題是文件名稱, 不進目錄"


def test_last_short_section_is_highlighted_when_scrolled_to_the_bottom(
    app: QApplication, docs: Path, recorder: Recorder
) -> None:
    """最後一節太短、捲到底也到不了畫面上緣時, 仍要標示它 (不然它永遠點不亮)"""
    (docs / "GUIDE.md").write_text(
        "## 長章\n\n" + "\n\n".join(f"第 {i} 段。" for i in range(150)) + "\n\n## 末章\n\n短。\n",
        encoding="utf-8",
    )
    v = make_viewer(docs, recorder)
    assert v.open("guide")
    bar = v.browser.verticalScrollBar()
    bar.setValue(bar.maximum())
    assert v.heading_top(1) > bar.value() + tokens.SPACE["lg"], "前提: 末章的標題沒有到畫面上緣"
    assert v.active_heading_text() == "末章"
    bar.setValue(bar.maximum() // 2)
    assert v.active_heading_text() == "長章"
    v.close()


def test_toc_width_is_fixed(viewer: DocViewer) -> None:
    assert viewer.toc.width() == tokens.SIZE["doc_toc_w"]
    viewer.resize(1100, 700)
    settle()
    assert viewer.toc.width() == tokens.SIZE["doc_toc_w"]


def test_click_toc_scrolls_to_that_section_and_highlights_it(viewer: DocViewer) -> None:
    item = viewer.toc.item(2)  # 第二章
    viewer._on_toc_clicked(item)
    bar = viewer.browser.verticalScrollBar()
    assert bar.maximum() > 0
    expected = min(bar.maximum(), viewer.heading_top(3) - tokens.SPACE["lg"])
    assert bar.value() == expected
    assert viewer.active_heading_text() == "第二章"


def test_click_on_toc_item_widget_uses_the_same_path(viewer: DocViewer) -> None:
    """真的以滑鼠點目錄項目 (不是直接呼叫處理函式)"""
    rect = viewer.toc.visualItemRect(viewer.toc.item(2))
    QTest.mouseClick(viewer.toc.viewport(), Qt.MouseButton.LeftButton, pos=rect.center())
    assert viewer.active_heading_text() == "第二章"
    assert viewer.browser.verticalScrollBar().value() > 0


def test_scrolling_updates_the_highlighted_section(viewer: DocViewer) -> None:
    bar = viewer.browser.verticalScrollBar()
    bar.setValue(0)
    assert viewer.active_heading_text() == "第一章", "文件開頭標示第一節"
    for index, expected in ((2, "第一節"), (3, "第二章"), (4, "第二節")):
        bar.setValue(max(0, viewer.heading_top(index) - tokens.SPACE["lg"] + 1))
        assert viewer.active_heading_text() == expected, index
    bar.setValue(bar.maximum())
    assert viewer.active_heading_text() == "第二節", "捲到底時標示最後一節"
    bar.setValue(max(0, viewer.heading_top(3) - 100))
    assert viewer.active_heading_text() == "第一節"


def test_active_child_also_brightens_its_parent(viewer: DocViewer) -> None:
    viewer.goto_heading(2)
    parent, child = viewer.toc.item(0), viewer.toc.item(1)
    assert child.data(doc_viewer.ACTIVE_ROLE) and parent.data(doc_viewer.ANCESTOR_ROLE)
    assert not parent.data(doc_viewer.ACTIVE_ROLE)


def test_long_toc_titles_wrap_and_make_taller_items(
    app: QApplication, docs: Path, recorder: Recorder
) -> None:
    (docs / "GUIDE.md").write_text("## 短\n\n## " + "很長的標題" * 12 + "\n", encoding="utf-8")
    v = make_viewer(docs, recorder)
    assert v.open("guide")
    short, long = (v.toc.sizeHintForRow(i) for i in range(2))
    assert long > short, "長標題要換行, 不可截斷"
    v.close()


# --- 連結 ---


def click_link(v: DocViewer, target: str) -> None:
    v._on_link(QUrl(target))


def test_external_link_opens_in_system_browser(viewer: DocViewer, recorder: Recorder) -> None:
    click_link(viewer, "https://example.com/page")
    assert recorder.opened == ["https://example.com/page"]
    assert viewer.current_key == "guide"


def test_anchor_link_scrolls_to_the_heading(viewer: DocViewer, recorder: Recorder) -> None:
    click_link(viewer, "#第二章")
    assert viewer.active_heading_text() == "第二章"
    assert viewer.browser.verticalScrollBar().value() > 0
    assert recorder.opened == [] and recorder.errors == []


def test_relative_link_to_changelog_switches_documents(
    viewer: DocViewer, recorder: Recorder
) -> None:
    click_link(viewer, "CHANGELOG.md")
    assert viewer.current_key == "changelog"
    assert toc_texts(viewer) == ["v2.0.0 - 2026-12-12", "v1.0.0 - 2026-01-01"]
    assert recorder.opened == []


def test_relative_link_to_other_file_opens_with_default_program(
    viewer: DocViewer, recorder: Recorder, docs: Path
) -> None:
    click_link(viewer, "notes.txt")
    assert recorder.opened == [QUrl.fromLocalFile(str((docs / "notes.txt").resolve())).toString()]
    assert viewer.current_key == "guide"


def test_link_to_missing_file_reports_instead_of_doing_nothing(
    viewer: DocViewer, recorder: Recorder
) -> None:
    click_link(viewer, "missing.txt")
    assert recorder.opened == []
    assert len(recorder.errors) == 1 and "missing.txt" in recorder.errors[0][1]


def test_failure_to_launch_the_default_program_is_reported(
    viewer: DocViewer, recorder: Recorder, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(doc_viewer, "open_url", lambda _url: False)
    click_link(viewer, "https://example.com")
    assert len(recorder.errors) == 1 and "example.com" in recorder.errors[0][1]


def test_clicking_a_rendered_link_reaches_the_handler(
    viewer: DocViewer, recorder: Recorder
) -> None:
    """連結在文件裡真的是可點的 (anchorClicked 有接上, 且不讓 QTextBrowser 自己導航)"""
    assert not viewer.browser.openLinks()
    assert not viewer.browser.openExternalLinks()
    viewer.browser.anchorClicked.emit(QUrl("https://example.com/page"))
    assert recorder.opened == ["https://example.com/page"]


# --- 切換文件 ---


def test_segments_switch_documents_and_title(viewer: DocViewer) -> None:
    assert viewer.windowTitle().startswith("使用說明")
    viewer._segments["changelog"].click()
    assert viewer.current_key == "changelog"
    assert viewer.windowTitle().startswith("更新日誌")
    assert viewer._segments["changelog"].isChecked() and not viewer._segments["guide"].isChecked()
    assert toc_texts(viewer) == ["v2.0.0 - 2026-12-12", "v1.0.0 - 2026-01-01"]
    viewer._segments["guide"].click()
    assert toc_texts(viewer)[0] == "第一章"


def test_each_document_keeps_its_scroll_position(viewer: DocViewer) -> None:
    bar = viewer.browser.verticalScrollBar()
    viewer.goto_heading(3)
    position = bar.value()
    assert position > 0
    viewer.show_document("changelog")
    assert bar.value() == 0
    viewer.show_document("guide")
    assert bar.value() == position


def test_open_picks_the_requested_document(
    app: QApplication, docs: Path, recorder: Recorder
) -> None:
    v = make_viewer(docs, recorder)
    assert v.open("changelog")
    assert v.current_key == "changelog" and v.isVisible()
    assert v.open("guide")
    assert v.current_key == "guide"
    v.close()


def test_unreadable_document_reports_and_keeps_the_window_closed(
    app: QApplication, docs: Path, recorder: Recorder
) -> None:
    (docs / "GUIDE.md").unlink()
    v = make_viewer(docs, recorder)
    assert not v.open("guide")
    assert not v.isVisible()
    assert len(recorder.errors) == 1
    title, message = recorder.errors[0]
    assert title == "無法開啟文件" and "GUIDE.md" in message


def test_failing_to_load_the_other_document_keeps_the_current_one(
    viewer: DocViewer, docs: Path, recorder: Recorder
) -> None:
    (docs / "CHANGELOG.md").unlink()
    assert not viewer.show_document("changelog")
    assert viewer.current_key == "guide"
    assert viewer._segments["guide"].isChecked(), "分段選項要回到實際顯示的那份"
    assert len(recorder.errors) == 1


# --- 搜尋 ---


def open_search(v: DocViewer, text: str) -> None:
    v.open_search()
    v.search_edit.setText(text)
    settle()


def test_search_finds_all_matches_and_steps_through_them(viewer: DocViewer) -> None:
    open_search(viewer, "填充")
    current, total = viewer.search_status()
    assert total == 120 and current >= 1
    assert viewer.search_count.text() == f"{current} / {total}"
    assert len(viewer.browser.extraSelections()) == total
    first = current
    viewer.find_next()
    assert viewer.search_status()[0] == first % total + 1
    viewer.find_previous()
    assert viewer.search_status()[0] == first
    for _ in range(total):
        viewer.find_next()
    assert viewer.search_status()[0] == first, "繞一圈回到原處"


def test_search_previous_wraps_to_the_last_match(viewer: DocViewer) -> None:
    open_search(viewer, "第一章")
    assert viewer.search_status() == (1, 2)
    viewer.find_previous()
    assert viewer.search_status() == (2, 2)


def test_search_scrolls_the_current_match_into_view(viewer: DocViewer) -> None:
    open_search(viewer, "填充第 100 行")
    assert viewer.browser.verticalScrollBar().value() > 0
    cursor: QTextCursor = viewer._matches[0]
    assert viewer._cursor_top(cursor) >= viewer.browser.verticalScrollBar().value()


def test_search_without_results_says_so(viewer: DocViewer) -> None:
    open_search(viewer, "完全不存在的字串")
    assert viewer.search_status() == (0, 0)
    assert viewer.search_count.text() == "沒有符合的內容"
    assert viewer.search_count.property("role") == "error"
    assert viewer.search_edit.property("error") is True
    assert viewer.browser.extraSelections() == []
    viewer.find_next()  # 沒有結果時按下一個不可出錯
    viewer.search_edit.setText("第二章")
    assert viewer.search_edit.property("error") is False
    assert viewer.search_status()[1] >= 1


def test_search_is_case_insensitive_and_clears_when_emptied(viewer: DocViewer) -> None:
    open_search(viewer, "UV RUN")
    assert viewer.search_status()[1] == 1
    viewer.search_edit.setText("")
    assert viewer.search_status() == (0, 0)
    assert viewer.search_count.text() == ""
    assert viewer.browser.extraSelections() == []


def test_search_follows_the_document_switch(viewer: DocViewer) -> None:
    open_search(viewer, "新版")
    assert viewer.search_status() == (0, 0)
    viewer.show_document("changelog")
    assert viewer.search_status()[1] >= 1, "搜尋列開著時切文件要重新搜尋新文件"


def test_enter_and_shift_enter_step_through_matches(viewer: DocViewer) -> None:
    open_search(viewer, "填充")  # 120 個: 兩個方向走一步才分得出來
    start = viewer.search_status()[0]
    QTest.keyClick(viewer.search_edit, Qt.Key.Key_Return)
    assert viewer.search_status()[0] == start + 1
    QTest.keyClick(viewer.search_edit, Qt.Key.Key_Return, Qt.KeyboardModifier.ShiftModifier)
    assert viewer.search_status()[0] == start


def test_ctrl_f_opens_search_with_focus_and_selects_old_text(viewer: DocViewer) -> None:
    open_search(viewer, "abc")
    viewer.close_search()
    assert not viewer.search_is_open()
    QTest.keyClick(viewer.browser, Qt.Key.Key_F, Qt.KeyboardModifier.ControlModifier)
    settle()
    assert viewer.search_is_open()
    assert viewer.search_edit.hasFocus() or viewer.search_edit.selectedText() == "abc"
    assert viewer.search_edit.selectedText() == "abc"


# --- 鍵盤 ---


def test_escape_closes_search_first_then_the_window(viewer: DocViewer) -> None:
    open_search(viewer, "第一章")
    assert viewer.search_is_open() and viewer.search_status()[1] == 2
    QTest.keyClick(viewer.search_edit, Qt.Key.Key_Escape)
    assert not viewer.search_is_open()
    assert viewer.isVisible(), "第一次 Esc 只關搜尋列"
    assert viewer.browser.extraSelections() == [], "關搜尋列要清掉標示"
    QTest.keyClick(viewer.browser, Qt.Key.Key_Escape)
    assert not viewer.isVisible(), "第二次 Esc 關視窗"


def test_arrow_and_page_keys_scroll_the_body(viewer: DocViewer) -> None:
    bar = viewer.browser.verticalScrollBar()
    viewer.browser.setFocus()
    bar.setValue(0)
    assert bar.maximum() > 0
    QTest.keyClick(viewer.browser, Qt.Key.Key_PageDown)
    after_page = bar.value()
    assert after_page > 0
    QTest.keyClick(viewer.browser, Qt.Key.Key_Down)
    assert bar.value() > after_page
    before_up = bar.value()
    QTest.keyClick(viewer.browser, Qt.Key.Key_PageUp)
    assert bar.value() < before_up
    QTest.keyClick(viewer.browser, Qt.Key.Key_End)
    assert bar.value() == bar.maximum()
    QTest.keyClick(viewer.browser, Qt.Key.Key_Home)
    assert bar.value() == 0


def test_focus_returns_to_the_body_after_choosing_a_toc_entry(viewer: DocViewer) -> None:
    viewer._on_toc_clicked(viewer.toc.item(1))
    assert (
        viewer.browser.hasFocus()
        or viewer.browser.viewport().hasFocus()
        or viewer.focusWidget() is viewer.browser
    )


# --- 窄視窗 ---


def test_narrow_window_collapses_the_toc_behind_a_button(viewer: DocViewer) -> None:
    assert viewer.toc.isVisible() and not viewer.toc_button.isVisible()
    viewer.resize(tokens.SIZE["viewer_min_w"], 520)
    settle()
    assert not viewer.toc.isVisible()
    assert viewer.toc_button.isVisible()
    viewer.toc_button.click()
    settle()
    assert viewer.toc.isVisible(), "按鈕展開目錄"
    assert viewer.toc.width() == tokens.SIZE["doc_toc_w"]
    viewer._on_toc_clicked(viewer.toc.item(2))
    assert not viewer.toc.isVisible(), "選了章節就收起"
    assert viewer.active_heading_text() == "第二章"
    viewer.resize(980, 640)
    settle()
    assert viewer.toc.isVisible() and not viewer.toc_button.isVisible()


def test_escape_closes_the_floating_toc_before_the_window(viewer: DocViewer) -> None:
    viewer.resize(tokens.SIZE["viewer_min_w"], 520)
    settle()
    viewer.toc_button.click()
    assert viewer.toc.isVisible()
    QTest.keyClick(viewer.browser, Qt.Key.Key_Escape)
    assert not viewer.toc.isVisible() and viewer.isVisible()
    QTest.keyClick(viewer.browser, Qt.Key.Key_Escape)
    assert not viewer.isVisible()


def test_window_size_limits(viewer: DocViewer) -> None:
    assert (viewer.minimumWidth(), viewer.minimumHeight()) == (
        tokens.SIZE["viewer_min_w"],
        tokens.SIZE["viewer_min_h"],
    )
    assert tokens.SIZE["viewer_min_w"] >= 640 and tokens.SIZE["viewer_min_h"] >= 480
    assert (tokens.SIZE["viewer_w"], tokens.SIZE["viewer_h"]) == (880, 640)


def test_window_is_centered_on_the_main_window(
    app: QApplication, docs: Path, recorder: Recorder
) -> None:
    anchor = QWidget()
    anchor.setGeometry(80, 60, 640, 480)
    anchor.show()
    v = make_viewer(docs, recorder)
    v.resize(640, 480)
    assert v.open("guide", anchor=anchor)
    assert v.frameGeometry().center() == anchor.frameGeometry().center() or (
        abs(v.frameGeometry().center().x() - anchor.frameGeometry().center().x()) <= 2
        and abs(v.frameGeometry().center().y() - anchor.frameGeometry().center().y()) <= 2
    )
    v.close()
    anchor.close()


# --- 排版 ---


def test_prose_is_narrower_than_tables_and_code(viewer: DocViewer) -> None:
    """正文右側留邊 (限制行寬約 38 個全形字); 表格與程式碼區塊內的文字不受限制, 用整個文件欄"""
    document = viewer.browser.document()
    margins_prose: set[float] = set()
    margins_cell: set[float] = set()
    block = document.begin()
    while block.isValid():
        in_table = QTextCursor(block).currentTable() is not None
        (margins_cell if in_table else margins_prose).add(block.blockFormat().rightMargin())
        block = block.next()
    assert margins_cell == {0.0}
    text_w = viewer.browser.viewport().width()
    prose_w = tokens.SIZE["doc_prose_chars"] * tokens.TYPE["doc_body"].px
    assert margins_prose == {float(max(0, text_w - prose_w))}
    assert 36 <= tokens.SIZE["doc_prose_chars"] <= 40


def test_column_is_capped_and_centered(viewer: DocViewer) -> None:
    viewer.resize(1400, 800)
    settle()
    margins = viewer.browser.viewportMargins()
    assert margins.left() == margins.right() > tokens.SPACE["xxl"]
    assert viewer.browser.viewport().width() <= tokens.SIZE["doc_col_w"] + 1


def test_headings_have_a_clear_hierarchy_and_more_space_above_than_below() -> None:
    sheet = doc_markdown.default_stylesheet()
    sizes = [tokens.TYPE[k].px for k in ("doc_h1", "doc_h2", "doc_h3", "doc_body")]
    assert sizes == sorted(sizes, reverse=True) and len(set(sizes)) == 4
    for tag in ("h2", "h3"):
        rule = re.search(rf"{tag} \{{[^}}]*\}}", sheet)
        assert rule
        top = re.search(r"margin-top: (\d+)px", rule.group(0))
        bottom = re.search(r"margin-bottom: (\d+)px", rule.group(0))
        assert top and bottom
        assert int(top.group(1)) > int(bottom.group(1)), tag


def test_stylesheet_colors_come_from_tokens() -> None:
    allowed = {
        v.lower() for k, v in vars(tokens).items() if isinstance(v, str) and v.startswith("#")
    }
    for text in (doc_markdown.default_stylesheet(), doc_markdown.render(GUIDE).html):
        for color in re.findall(r"#[0-9a-fA-F]{6}\b", text):
            assert color.lower() in allowed, color


# --- 英文介面與 tooltip ---


def test_english_interface_has_no_chinese_outside_the_document(
    app: QApplication, docs: Path, recorder: Recorder
) -> None:
    i18n.set_language("en")
    v = make_viewer(docs, recorder)
    assert v.open("guide")
    cjk = re.compile(r"[㐀-鿿　-〿＀-￯]")
    chrome: list[str] = [v.windowTitle()]
    for widget in v.findChildren(QWidget):
        if widget is v.browser or widget.parent() is v.browser or widget is v.toc:
            continue
        if widget is v.toc.viewport() or widget.parent() is v.toc:
            continue
        chrome += [widget.toolTip(), widget.accessibleName()]
        text = getattr(widget, "text", None)
        if callable(text):
            chrome.append(str(text()))
        placeholder = getattr(widget, "placeholderText", None)
        if callable(placeholder):
            chrome.append(str(placeholder()))
    assert any(t == "Guide" for t in chrome) and any(t == "Changelog" for t in chrome)
    assert any(t == "Search in document" for t in chrome)
    assert [t for t in chrome if cjk.search(t) and not t.startswith(("使用", "Guide"))] == []
    assert not cjk.search(v.windowTitle())
    v.close()


def test_only_icon_buttons_have_tooltips(viewer: DocViewer) -> None:
    for widget in viewer.findChildren(QWidget):
        if widget.toolTip():
            assert isinstance(widget, IconButton), f"{type(widget).__name__} 不該有 tooltip"
    assert viewer.search_button.toolTip() and viewer.close_search_button.toolTip()
    assert viewer.toc_button.toolTip() == ""
    assert all(seg.toolTip() == "" for seg in viewer._segments.values())
    for i in range(viewer.toc.count()):
        assert viewer.toc.item(i).toolTip() == ""
