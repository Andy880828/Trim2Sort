"""語言切換的守門測試

靜態稽核: 原始碼裡給使用者看的中文字串都必須經過 tr() / N_(), 而且都有英文翻譯。
少了這層檢查, 新增一句訊息時很容易忘記翻譯, 英文模式就會夾雜中文。
"""

import ast
from collections.abc import Iterable
import importlib.util
import json
from pathlib import Path
import re
from string import Formatter
import sys
import tomllib

import pytest

from src.utils import i18n
from src.utils.path_utils import get_app_root
from src.utils.translations import EN, MODULES

ROOT = get_app_root()
CJK = re.compile(r"[\u3400-\u9fff\u3000-\u303f\uff00-\uffef]")
MARKERS = {"tr", "N_"}


def _ref_fix_texts() -> set[str]:
    """scripts/update_ref.py 用字更正對照表 (CN_CHAR_FIXES、CN_VALUE_FIXES) 的原值與更正值, 以及 ROW_FIXES 的中文名

    直接從對照表取, 不在這裡再抄一份: 表改了這裡跟著變, 不會有兩份要同步。
    """
    spec = importlib.util.spec_from_file_location(
        "update_ref_i18n_audit", ROOT / "scripts" / "update_ref.py"
    )
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    texts: set[str] = set()
    for table in (module.CN_CHAR_FIXES, module.CN_VALUE_FIXES):
        for old, (new, _reason) in table.items():
            texts.update((old, new))
    # 逐列查證更正 (ROW_FIXES) 指定的中文名也是資料
    texts.update(fix.cn for fix in module.ROW_FIXES.values() if fix.cn)
    assert len(texts) > 20, "讀不到用字更正對照表：豁免會變成空的"
    return texts


# 不需要翻譯的中文字串: (檔案, 字串) → 理由。每一筆都必須真的存在於原始碼 (見 test_allowlist_has_no_dead_entries)。
ALLOWLIST: dict[tuple[str, str], str] = {
    **{
        ("scripts/update_ref.py", text): "用字更正對照表的原值與更正值：魚名與單字是資料，不是介面文字"
        for text in _ref_fix_texts()
    },
    ("src/utils/i18n.py", "中文"): "語言切換按鈕上的語言名稱，兩種語言下都顯示原文",
    ("src/utils/i18n.py", "、"): "清單項目之間的分隔符號 (標點, 不是句子; 英文模式用逗號)",
    ("src/utils/path_utils.py", "execute(開啟請按我).bat"): "啟動檔的實際檔名 (給中文介面的訊息引用)",
    **{
        ("scripts/ui_preview.py", name): "截圖用的示意資料：魚種中文名（資料，不是介面文字）"
        for name in (
            "長鰭鰤", "大鱗鮻", "眼眶魚", "褐臭肚魚", "渡瀨眶燈魚", "杜氏鰤", "壯體美銀漢魚",
            "大斑裸胸鯙", "臺灣鬚鱲", "何氏棘䰾", "高身白甲魚",
        )
    },
}  # fmt: skip


# 英文句子裡可以保留的中文: 確切字串 → 理由 (只豁免這個字串, 不是整句、不是整個檔)
ENGLISH_KEEPS_CHINESE: dict[str, str] = {
    "高屏溪男子偶像團體 (Gaoping River Boy Band)": "使用者指定保留的團體名稱",
}


def strip_allowed_chinese(text: str) -> str:
    """英文翻譯拿掉豁免的專有名稱後, 剩下的才檢查有沒有中文"""
    for name in ENGLISH_KEEPS_CHINESE:
        text = text.replace(name, "")
    return text


def _source_files() -> list[Path]:
    files = [
        path
        for path in [*(ROOT / "src").rglob("*.py"), *(ROOT / "scripts").rglob("*.py")]
        if "translations" not in path.parts
    ]
    assert len(files) >= 12, "掃不到原始碼：稽核會變成永遠通過"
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
        elif CJK.search(strip_allowed_chinese(translated)):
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
    assert len(used) > 200, "掃到的字串太少：稽核可能沒有真的在掃"
    unused = sorted(set(EN) - used)
    assert not unused, f"{len(unused)} 個翻譯沒有被用到: {unused[:5]}"
    owner: dict[str, str] = {}
    for name, table in MODULES.items():
        for text in table:
            assert owner.setdefault(text, name) == name, (
                f"{text[:40]!r} 同時在 {owner[text]} 與 {name}: 只留一處"
            )


def test_english_exemption_covers_only_the_group_name() -> None:
    """豁免只對那個確切字串有效: 英文句子裡出現其他中文仍然要被抓到, 而且每筆豁免都真的被用到"""
    name = "高屏溪男子偶像團體 (Gaoping River Boy Band)"
    assert not CJK.search(strip_allowed_chinese(f"Produced by {name}. Quality guaranteed."))
    assert CJK.search(strip_allowed_chinese(f"Produced by {name} 你好"))
    assert CJK.search(
        strip_allowed_chinese("Produced by 高屏溪男子偶像團體")
    )  # 少了英文名: 不是那個字串
    assert CJK.search(strip_allowed_chinese("Produced by 高屏溪男子偶像團體 (Kaoping)"))
    for exempt, reason in ENGLISH_KEEPS_CHINESE.items():
        assert reason
        assert any(exempt in text for text in EN.values()), f"豁免清單的死條目: {exempt}"


# --- 標點: 全專案單一慣例 (中文字串用全形的「，：；（）？！」, 清單分隔用「、」) ---

# 中文旁邊的半形標點: 中文字緊接著半形的逗號、冒號、分號、問號、驚嘆號, 或它們後面接著中文;
# 以及包住中文的半形括號 (括號內外都是英數、路徑、格式佔位的半形括號不算)
HALF_WIDTH_NEXT_TO_CJK = re.compile(
    r"[\u3400-\u9fff]\s?[,;:?!]"
    r"|[,;:?!]\s*[\u3400-\u9fff]"
    r"|\([^()]*[\u3400-\u9fff][^()]*\)"
)
# 允許半形標點的中文字串: 字串 → 理由
HALF_WIDTH_ALLOWED: dict[str, str] = {
    "{count} 條序列的標頭含多個 accession（以 ; 連接），建庫時會改以其中一個 accession 為 ID": "分號是被說明的字元本身",
}


def half_width_problems(texts: Iterable[str]) -> list[str]:
    return [t for t in texts if HALF_WIDTH_NEXT_TO_CJK.search(t) and t not in HALF_WIDTH_ALLOWED]


def test_punctuation_rule_detects_half_width_and_accepts_full_width() -> None:
    """偵測規則自身的正反例 (規則寫壞時這裡會先紅)"""
    bad = [
        "找不到, 請重新選擇",
        "還缺: 資料庫",
        "已有結果 (3 筆)",
        "是這個嗎?",
        "Primer: 設定",
        "取消中,等",
    ]
    good = [
        "找不到，請重新選擇", "還缺：資料庫", "已有結果（3 筆）", "是這個嗎？", "{path} ({error})",
        "Primer：{file} · 品質修剪 Q30", "12:48 已執行", "taxdb.btd / taxdb.bti",
    ]  # fmt: skip
    assert half_width_problems(bad) == bad
    assert half_width_problems(good) == []


def test_chinese_strings_use_full_width_punctuation() -> None:
    """所有翻譯字典的中文鍵 (也就是介面上的字串) 不可在中文旁邊用半形標點; 要改全形或「、」"""
    keys = [key for table in MODULES.values() for key in table]
    assert len(keys) > 500, "掃到的鍵太少: 稽核可能沒有真的在掃"
    problems = half_width_problems(keys)
    assert not problems, f"{len(problems)} 個中文鍵用了半形標點: {problems[:5]}"


def test_punctuation_allowlist_has_no_dead_entries() -> None:
    keys = {key for table in MODULES.values() for key in table}
    for text, reason in HALF_WIDTH_ALLOWED.items():
        assert reason
        assert text in keys, f"豁免清單的死條目: {text}"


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
import json, os, re, sys
from pathlib import Path

os.environ["QT_QPA_PLATFORM"] = "offscreen"
root = Path(sys.argv[1])
ALLOWED_CHINESE = json.loads(sys.argv[3])
sys.path.insert(0, str(root / "scripts"))
import ui_preview  # 擺畫面的函式與 STATES 與截圖工具共用

from PySide6.QtCore import QCoreApplication, Qt, qInstallMessageHandler
from PySide6.QtGui import QAction
from PySide6.QtWidgets import (
    QAbstractButton, QAbstractItemView, QApplication, QComboBox, QGroupBox, QLabel, QLineEdit,
    QPlainTextEdit, QTabBar, QTextBrowser, QTextEdit, QWidget,
)

from src.ui import paint
from src.ui.doc_viewer import DocViewer, TocList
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

# Qt 自己的警告 (Negative sizes、setTabOrder、QLayout、QPainter...) 平常只出現在 Log; 逐畫面收集, 記下是哪個畫面印的
qt_messages = []
current_state = ["(startup)"]


def _collect_qt(_mode, _context, message):
    qt_messages.append((current_state[0], message))


qInstallMessageHandler(_collect_qt)
current_state[0] = "(probe)"
QLabel().setFixedHeight(-1)  # 對照: 蒐集器本身要收得到「Negative sizes」, 否則下面的「沒有警告」沒有意義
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
        # 說明視窗左側的目錄項目是文件標題 (屬於文件內容, 不翻譯); 視窗的按鈕、分段選項、搜尋列都照掃
        if isinstance(w, QAbstractItemView) and w.model() is not None and not isinstance(w, TocList):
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
doc_chrome = set()  # 說明視窗上「本文與目錄以外」被掃到的文字: 排除規則不可誤放大, 這些一定要在
offending = []
for name in sorted(ui_preview.STATES):
    current_state[0] = name
    window, target = ui_preview.open_state(name)
    if name.startswith(("guide", "changelog", "help-")):
        ui_preview.render_state(name, window, target)  # render 型的狀態 (說明視窗、說明卡片): 要真的開出來才掃得到
    ui_preview.settle(60)
    painted.clear()
    shown = [top for top in QApplication.topLevelWidgets() if top.isVisible()]  # 前一個畫面關掉的視窗不算
    for top in shown:
        top.grab()  # 逼出所有自繪的字
    painted_total += len(painted)
    found = [*painted]
    for top in shown:
        found.extend(texts(top))
        if isinstance(top, DocViewer):
            doc_chrome.update(t for t in texts(top) if isinstance(t, str) and t)
    for text in found:
        if not isinstance(text, str) or not text:
            continue
        seen += 1
        for allowed in ALLOWED_CHINESE:
            text = text.replace(allowed, "")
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
print(f"QT_MESSAGES={json.dumps(qt_messages, ensure_ascii=False)}")
print(f"DOC_CHROME={json.dumps(sorted(doc_chrome), ensure_ascii=False)}")
"""


_SCAN_RESULT: dict[str, str] = {}  # 整輪掃描約一分半: 同一個測試行程內只跑一次, 兩個測試共用


def _run_widget_scan(tmp_path: Path) -> dict[str, str]:
    import subprocess
    import sys

    if _SCAN_RESULT:
        return _SCAN_RESULT
    result = subprocess.run(
        [
            sys.executable,
            "-X",
            "utf8",
            "-c",
            WIDGET_SCAN,
            str(ROOT),
            str(tmp_path),
            json.dumps(
                [*ENGLISH_KEEPS_CHINESE, *(k.split(" (")[0] for k in ENGLISH_KEEPS_CHINESE)],
                ensure_ascii=False,
            ),  # 自繪的泡泡文字會被換行拆開, 所以團名的中文部分單獨也要認得
        ],
        cwd=ROOT,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=300,
        check=False,
    )
    assert result.returncode == 0, result.stderr[-3000:]
    _SCAN_RESULT.update(
        dict(line.split("=", 1) for line in result.stdout.splitlines() if "=" in line)
    )
    return _SCAN_RESULT


def test_english_mode_shows_no_chinese_in_any_window(tmp_path: Path) -> None:
    """執行期稽核: 英文模式下用截圖工具的 STATES 逐一擺出畫面, 所有元件上不可出現中文

    畫面: 主視窗、兩個分析頁 (空白、回饋、錯誤、執行中、取消後)、設定對話框 (含驗證錯誤)、
    結果分頁 (NGS 與 Sanger 的各種報告與流程錯誤)、說明視窗、橫幅、Log 面板。
    掃描: 標題、tooltip、按鈕、欄位文字與 placeholder、下拉、分頁、表頭與表格內容、Log 面板。
    排除: 語言切換鈕上的「中文」; 說明視窗的本文與左側目錄 (README / CHANGELOG 原文與其標題, 不翻譯)。
    說明視窗的按鈕、分段選項與搜尋列不排除 (斷言它們有被掃到)。
    使用者資料 (路徑、樣本名) 不需要排除: 假資料都是 ASCII, 所以出現中文一定是漏翻的介面文字。

    靜態稽核看不到「常數有用 N_() 標記, 但顯示時忘了包 tr()」這種漏網的情況。
    在子行程裡執行, 避免和其他測試共用 Qt 與語言設定。
    """
    lines = _run_widget_scan(tmp_path)
    assert int(lines["STATES"]) >= 25, "掃到的畫面狀態太少：稽核可能沒有真的在掃"
    assert int(lines["WIDGET_TEXTS"]) > 1000, "掃到的元件文字太少：稽核可能沒有真的在掃"
    assert int(lines["PAINTED_TEXTS"]) > 1000, "掃到的自繪文字太少：draw_text 的攔截可能沒有生效"
    assert lines["OFFENDING"] == "[]", lines["OFFENDING"]
    # 擺過所有畫面後 log 裡不可有「missing English translation」警告 (純格式字串不可經過 tr())
    assert lines["MISSING"] == "[]", lines["MISSING"]
    # 說明視窗只排除本文與目錄: 按鈕、分段選項、搜尋列的文字仍被掃描 (英文)
    chrome = json.loads(lines["DOC_CHROME"])
    for expected in ("Guide", "Changelog", "Contents", "Search in document", "Close search"):
        assert any(expected in text for text in chrome), (
            f"說明視窗的 {expected!r} 沒被掃到: {chrome}"
        )


# offscreen 平台自己印的訊息 (與程式無關): 它沒有視窗系統, 不支援 raise() 等, 也沒有字型目錄。
# 真實視窗平台上這輪掃描沒有任何 Qt 訊息; 所以只放這幾個前綴, 不放 Qt 版面、繪圖類的警告。
OFFSCREEN_PLATFORM_MESSAGES = (
    "This plugin does not support raise()",
    "This plugin does not support grabbing the keyboard",
    "This plugin does not support propagateSizeHints()",
    "QFontDatabase: Cannot find font directory",
)
# 只在某些系統才會出現的訊息: 其他系統上不出現不算死條目。
# Linux 的 offscreen 平台經 fontconfig 找得到字型, 沒有這一則 (ubuntu:24.04 實測, 2026-12-13)。
ONLY_ON_PLATFORM = {"QFontDatabase: Cannot find font directory": "win32"}


def test_no_qt_warnings_in_any_state(tmp_path: Path) -> None:
    """執行期稽核: 逐一擺出所有畫面時, Qt 不可印任何警告 (Negative sizes、setTabOrder、QLayout、QPainter...)

    曾經的事故: 折行說明標籤沒有內容時 heightForWidth 回 -1, setFixedHeight(-1) 讓 Log 一直出現
    「QWidget::setMinimumSize: Negative sizes (0,-1) are not possible」。
    蒐集器有對照組 (掃描開頭故意印一則 Negative sizes), 收不到對照就代表蒐集失效; 允許清單的每一項也都要真的出現過。
    """
    lines = _run_widget_scan(tmp_path)
    messages = [(state, text) for state, text in json.loads(lines["QT_MESSAGES"])]
    probe = [text for state, text in messages if state == "(probe)"]
    assert any("Negative sizes" in text for text in probe), f"蒐集器沒收到對照訊息: {messages[:5]}"
    rest = [(state, text) for state, text in messages if state != "(probe)"]
    unexplained = [
        (state, text)
        for state, text in rest
        if not any(text.startswith(allowed) for allowed in OFFSCREEN_PLATFORM_MESSAGES)
    ]
    assert not unexplained, f"Qt 警告 (畫面, 訊息): {unexplained[:10]}"
    dead = [
        allowed
        for allowed in OFFSCREEN_PLATFORM_MESSAGES
        if ONLY_ON_PLATFORM.get(allowed, sys.platform) == sys.platform
        and not any(text.startswith(allowed) for _state, text in rest)
    ]
    assert not dead, f"允許清單有從未出現的死條目: {dead}"
    assert set(ONLY_ON_PLATFORM) <= set(OFFSCREEN_PLATFORM_MESSAGES), "系統限定的條目要在允許清單裡"
