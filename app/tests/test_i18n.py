"""語言切換的守門測試

靜態稽核: 原始碼裡給使用者看的中文字串都必須經過 tr() / N_(), 而且都有英文翻譯。
少了這層檢查, 新增一句訊息時很容易忘記翻譯, 英文模式就會夾雜中文。
"""

import ast
from pathlib import Path
import re
from string import Formatter
import tomllib

import pytest

from src.utils import i18n
from src.utils.path_utils import get_app_root
from src.utils.translations import EN, MODULES

ROOT = get_app_root()
CJK = re.compile(r"[\u3400-\u9fff\u3000-\u303f\uff00-\uffef]")
MARKERS = {"tr", "N_"}

# 不需要翻譯的中文字串: (檔案, 字串) → 理由。每一筆都必須真的存在於原始碼 (見 test_allowlist_has_no_dead_entries)。
ALLOWLIST: dict[tuple[str, str], str] = {
    ("src/utils/i18n.py", "中文"): "語言切換按鈕上的語言名稱, 兩種語言下都顯示原文",
    **{
        ("scripts/ui_preview.py", name): "截圖用的示意資料: 魚種中文名 (資料, 不是介面文字)"
        for name in (
            "長鰭鰤", "大鱗鮻", "眼眶魚", "褐臭肚魚", "渡瀨眶燈魚", "杜氏鰤", "壯體美銀漢魚",
            "大斑裸胸鯙", "厚唇光唇魚", "何氏棘䰾", "高身白甲魚",
        )
    },
}  # fmt: skip


def _source_files() -> list[Path]:
    files = [
        path
        for path in [*(ROOT / "src").rglob("*.py"), *(ROOT / "scripts").rglob("*.py")]
        if "translations" not in path.parts
    ]
    assert len(files) >= 12, "掃不到原始碼: 稽核會變成永遠通過"
    return sorted(files)


def _scan(path: Path) -> tuple[list[tuple[int, str]], list[tuple[int, str]]]:
    """回傳 (已標記的字串, 未標記的中文字串); 各為 (行號, 文字)"""
    tree = ast.parse(path.read_text(encoding="utf-8"))
    relative = path.relative_to(ROOT).as_posix()
    docstrings: set[int] = set()
    marked_nodes: set[int] = set()
    marked: list[tuple[int, str]] = []
    in_fstring: set[int] = set()
    unmarked: list[tuple[int, str]] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Module | ast.ClassDef | ast.FunctionDef | ast.AsyncFunctionDef):
            first = node.body[0] if node.body else None
            if isinstance(first, ast.Expr) and isinstance(first.value, ast.Constant):
                docstrings.add(id(first.value))
        elif isinstance(node, ast.Call):
            name = getattr(node.func, "id", getattr(node.func, "attr", ""))
            if name in MARKERS and node.args:
                first_arg = node.args[0]
                if isinstance(first_arg, ast.Constant) and isinstance(first_arg.value, str):
                    marked_nodes.add(id(first_arg))
                    marked.append((first_arg.lineno, first_arg.value))
        elif isinstance(node, ast.JoinedStr):
            parts = [v for v in node.values if isinstance(v, ast.Constant)]
            in_fstring.update(id(v) for v in parts)
            text = "".join(str(v.value) for v in parts)
            if CJK.search(text):
                # f-string 的內容每次都不同, 查不了對照表: 要改成 tr("... {x}", x=...)
                unmarked.append((node.lineno, f"f-string: {text[:40]}"))
    for node in ast.walk(tree):
        if (
            isinstance(node, ast.Constant)
            and isinstance(node.value, str)
            and CJK.search(node.value)
            and id(node) not in docstrings
            and id(node) not in marked_nodes
            and id(node) not in in_fstring
            and (relative, node.value) not in ALLOWLIST
        ):
            unmarked.append((node.lineno, node.value[:40]))
    return marked, sorted(unmarked)


def _fields(template: str) -> set[str]:
    return {
        name.split(".")[0].split("[")[0] for _, name, _, _ in Formatter().parse(template) if name
    }


def _toml_hints() -> list[str]:
    with (ROOT / "dependencies" / "tools.toml").open("rb") as f:
        tools = tomllib.load(f)["tools"]
    return [spec["install_hint"] for spec in tools.values() if spec.get("install_hint")]


SOURCE_FILES = _source_files()
FILE_IDS = [path.relative_to(ROOT).as_posix() for path in SOURCE_FILES]


@pytest.mark.parametrize("path", SOURCE_FILES, ids=FILE_IDS)
def test_user_facing_chinese_goes_through_tr(path: Path) -> None:
    """給使用者看的中文字串必須包在 tr() 或 N_() 裡 (docstring 與註解不算)"""
    _marked, unmarked = _scan(path)
    listing = "\n".join(f"  第 {line} 行: {text}" for line, text in unmarked)
    assert not unmarked, (
        f"{path.name} 有 {len(unmarked)} 個中文字串沒有經過 tr() / N_():\n{listing}"
    )


@pytest.mark.parametrize("path", SOURCE_FILES, ids=FILE_IDS)
def test_every_marked_string_has_a_matching_translation(path: Path) -> None:
    """每一句都有英文翻譯; 佔位名稱要與原文一致; 英文裡不可殘留中文"""
    marked, _unmarked = _scan(path)
    problems: list[str] = []
    for line, text in marked:
        if not CJK.search(text):
            continue  # 原文本來就不含中文 (例如純符號), 不需要翻譯
        translated = EN.get(text)
        if translated is None:
            problems.append(f"第 {line} 行缺翻譯: {text[:50]}")
        elif _fields(translated) != _fields(text):
            problems.append(f"第 {line} 行佔位不一致: {text[:40]} → {translated[:40]}")
        elif CJK.search(translated):
            problems.append(f"第 {line} 行的英文翻譯含中文: {translated[:50]}")
    assert not problems, f"{path.name}:\n" + "\n".join(problems)


def test_tools_toml_hints_are_translated() -> None:
    hints = _toml_hints()
    assert hints, "tools.toml 應該有 install_hint"
    missing = [hint for hint in hints if hint not in EN]
    assert not missing, missing


def test_translation_table_has_no_unused_or_conflicting_entries() -> None:
    """對照表不可留下原始碼已經沒有的句子; 同一個中文鍵只能在一個模組出現一次"""
    used = {text for path in SOURCE_FILES for _line, text in _scan(path)[0]} | set(_toml_hints())
    assert len(used) > 200, "掃到的字串太少: 稽核可能沒有真的在掃"
    unused = sorted(set(EN) - used)
    assert not unused, f"{len(unused)} 個翻譯沒有被用到: {unused[:5]}"
    owner: dict[str, str] = {}
    for name, table in MODULES.items():
        for text in table:
            assert owner.setdefault(text, name) == name, (
                f"{text[:40]!r} 同時在 {owner[text]} 與 {name}: 只留一處"
            )


def test_allowlist_has_no_dead_entries() -> None:
    for (relative, text), reason in ALLOWLIST.items():
        assert reason
        assert text in (ROOT / relative).read_text(encoding="utf-8"), (
            f"豁免清單的死條目: {relative} {text}"
        )


@pytest.fixture
def english():
    i18n.set_language("en")
    yield
    i18n.set_language(i18n.DEFAULT_LANGUAGE)


def test_tr_returns_source_text_in_chinese_mode() -> None:
    assert i18n.get_language() == "zh"
    assert i18n.tr("找到 {count} 個樣本", count=3) == "找到 3 個樣本"


def test_tr_translates_and_fills_placeholders(
    english: None, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setitem(EN, "找到 {count} 個樣本", "Found {count} samples")
    assert i18n.tr("找到 {count} 個樣本", count=3) == "Found 3 samples"


def test_missing_translation_falls_back_to_chinese(english: None) -> None:
    """查不到翻譯時顯示中文原文, 不可變成空白或丟例外"""
    assert i18n.tr("這句話沒有翻譯 {x}", x=1) == "這句話沒有翻譯 1"


def test_unknown_language_is_rejected() -> None:
    with pytest.raises(ValueError, match="unsupported"):
        i18n.set_language("jp")
    assert i18n.get_language() == "zh"


WIDGET_SCAN = r"""
import os, re, sys
from pathlib import Path

os.environ["QT_QPA_PLATFORM"] = "offscreen"
root = Path(sys.argv[1])
sys.path.insert(0, str(root / "scripts"))
import ui_preview  # 擺畫面的函式與 STATES 與截圖工具共用

from PySide6.QtCore import QCoreApplication, Qt
from PySide6.QtGui import QAction
from PySide6.QtWidgets import (
    QAbstractButton, QAbstractItemView, QApplication, QComboBox, QGroupBox, QLabel, QLineEdit,
    QPlainTextEdit, QTabBar, QTextBrowser, QTextEdit, QWidget,
)

from src.ui import paint
from src.ui.doc_viewer import DocViewer
from src.ui.theme import apply_theme
from src.utils import i18n, ui_state

import logging

missing_warnings = []


class _MissingCollector(logging.Handler):
    # 純格式字串 (不是句子) 丟進 tr() 會在這裡留下警告, 使用者打開 Log 就會看到黃色警告
    def emit(self, record):
        message = record.getMessage()
        if "missing English translation" in message:
            missing_warnings.append(message)


logging.getLogger().addHandler(_MissingCollector())

# 自繪的元件 (側邊欄項目、步驟列、進度面板、底部列、結果表...) 的字都經 paint.draw_text:
# 攔下它就能掃到畫在畫面上、但不是 QLabel / QAbstractButton 文字的內容
painted = []
_draw_text = paint.draw_text


def _spy_draw_text(painter, x, y, text, *args, **kwargs):
    painted.append(text)
    return _draw_text(painter, x, y, text, *args, **kwargs)


paint.draw_text = _spy_draw_text
ui_state.STATE_FILE = Path(sys.argv[2]) / "ui_state.json"
i18n.set_language("en")
app = QApplication([])
apply_theme(app)
CJK = re.compile(r"[㐀-鿿　-〿＀-￯]")
ROLES = (Qt.ItemDataRole.DisplayRole, Qt.ItemDataRole.ToolTipRole)


def texts(widget):
    # 一個元件 (含所有子元件) 上看得到的文字: 標題、tooltip、按鈕、欄位、下拉、分頁、表頭與表格內容、Log
    for w in [widget, *widget.findChildren(QWidget)]:
        yield w.windowTitle()
        yield w.toolTip()
        yield w.statusTip()
        yield w.accessibleName()
        if isinstance(w, QLabel | QAbstractButton):
            yield w.text()
        if isinstance(w, QGroupBox):
            yield w.title()
        if isinstance(w, QLineEdit):
            yield w.text()
            yield w.placeholderText()
        if isinstance(w, QComboBox):
            yield from (w.itemText(i) for i in range(w.count()))
        if isinstance(w, QTabBar):
            for i in range(w.count()):
                yield w.tabText(i)
                yield w.tabToolTip(i)
        if isinstance(w, QTextEdit | QPlainTextEdit) and not (
            isinstance(w, QTextBrowser) and isinstance(w.window(), DocViewer)
        ):
            yield w.toPlainText()  # 說明視窗的本文是 README / CHANGELOG 原文 (不翻譯), 不掃
        if isinstance(w, QAbstractItemView) and w.model() is not None:
            model = w.model()
            for column in range(model.columnCount()):
                for role in ROLES:
                    yield model.headerData(column, Qt.Orientation.Horizontal, role)
                for row in range(model.rowCount()):
                    for role in ROLES:
                        yield model.data(model.index(row, column), role)
        for action in w.findChildren(QAction):
            yield action.text()
            yield action.toolTip()


seen = 0
painted_total = 0
offending = []
for name in sorted(ui_preview.STATES):
    window, target = ui_preview.open_state(name)
    ui_preview.settle(60)
    painted.clear()
    shown = [top for top in QApplication.topLevelWidgets() if top.isVisible()]  # 前一個畫面關掉的視窗不算
    for top in shown:
        top.grab()  # 逼出所有自繪的字
    painted_total += len(painted)
    found = [*painted]
    for top in shown:
        found.extend(texts(top))
    for text in found:
        if not isinstance(text, str) or not text:
            continue
        seen += 1
        if CJK.search(text) and text != "中文":  # 語言切換鈕上的「中文」是兩種語言下都顯示的原文
            offending.append(f"{name}: {text[:60]!r}")
    for top in QApplication.topLevelWidgets():
        if top is window:
            window._rebuilding = True  # 收尾: 不跳確認框
        top.close()
    QCoreApplication.processEvents()
print(f"STATES={len(ui_preview.STATES)}")
print(f"WIDGET_TEXTS={seen}")
print(f"PAINTED_TEXTS={painted_total}")
print(f"OFFENDING={sorted(set(offending))}")
print(f"MISSING={sorted(set(missing_warnings))}")
"""


def _run_widget_scan(tmp_path: Path) -> dict[str, str]:
    import subprocess
    import sys

    result = subprocess.run(
        [sys.executable, "-X", "utf8", "-c", WIDGET_SCAN, str(ROOT), str(tmp_path)],
        cwd=ROOT,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=300,
        check=False,
    )
    assert result.returncode == 0, result.stderr[-3000:]
    return dict(line.split("=", 1) for line in result.stdout.splitlines() if "=" in line)


def test_english_mode_shows_no_chinese_in_any_window(tmp_path: Path) -> None:
    """執行期稽核: 英文模式下用截圖工具的 STATES 逐一擺出畫面, 所有元件上不可出現中文

    畫面: 主視窗、兩個分析頁 (空白、回饋、錯誤、執行中、取消後)、設定對話框 (含驗證錯誤)、
    結果分頁 (NGS 與 Sanger 的各種報告與流程錯誤)、說明視窗、橫幅、Log 面板。
    掃描: 標題、tooltip、按鈕、欄位文字與 placeholder、下拉、分頁、表頭與表格內容、Log 面板。
    排除: 語言切換鈕上的「中文」; 說明視窗的本文 (README / CHANGELOG 原文, 不翻譯)。
    使用者資料 (路徑、樣本名) 不需要排除: 假資料都是 ASCII, 所以出現中文一定是漏翻的介面文字。

    靜態稽核看不到「常數有用 N_() 標記, 但顯示時忘了包 tr()」這種漏網的情況。
    在子行程裡執行, 避免和其他測試共用 Qt 與語言設定。
    """
    lines = _run_widget_scan(tmp_path)
    assert int(lines["STATES"]) >= 25, "掃到的畫面狀態太少: 稽核可能沒有真的在掃"
    assert int(lines["WIDGET_TEXTS"]) > 1000, "掃到的元件文字太少: 稽核可能沒有真的在掃"
    assert int(lines["PAINTED_TEXTS"]) > 1000, "掃到的自繪文字太少: draw_text 的攔截可能沒有生效"
    assert lines["OFFENDING"] == "[]", lines["OFFENDING"]
    # 擺過所有畫面後 log 裡不可有「missing English translation」警告 (純格式字串不可經過 tr())
    assert lines["MISSING"] == "[]", lines["MISSING"]
