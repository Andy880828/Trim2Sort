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
from src.utils.path_utils import get_project_root
from src.utils.translations import EN, MODULES

ROOT = get_project_root()
CJK = re.compile(r"[\u3400-\u9fff\u3000-\u303f\uff00-\uffef]")
MARKERS = {"tr", "N_"}

# 不需要翻譯的中文字串: (檔案, 字串) → 理由。每一筆都必須真的存在於原始碼 (見 test_allowlist_has_no_dead_entries)。
ALLOWLIST: dict[tuple[str, str], str] = {
    ("src/utils/i18n.py", "中文"): "語言切換按鈕上的語言名稱, 兩種語言下都顯示原文",
}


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
    """對照表不可留下原始碼已經沒有的句子; 同一句在不同模組的翻譯要相同"""
    used = {text for path in SOURCE_FILES for _line, text in _scan(path)[0]} | set(_toml_hints())
    assert len(used) > 200, "掃到的字串太少: 稽核可能沒有真的在掃"
    unused = sorted(set(EN) - used)
    assert not unused, f"{len(unused)} 個翻譯沒有被用到: {unused[:5]}"
    seen: dict[str, str] = {}
    for name, table in MODULES.items():
        for text, translated in table.items():
            assert seen.setdefault(text, translated) == translated, (
                f"{name} 的翻譯與其他模組不同: {text}"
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
import re, sys
from pathlib import Path
from src import main as app_main
from src.ngs import ConfigWindow
from src.utils import i18n, ui_state

ui_state.STATE_FILE = Path(sys.argv[1]) / "ui_state.json"
app_main.App._startup_check = lambda self: None
i18n.set_language("en")
CJK = re.compile(r"[\u3400-\u9fff\u3000-\u303f\uff00-\uffef]")


def texts(widget):
    for child in widget.winfo_children():
        for option in ("text", "values"):
            try:
                value = child.cget(option)
            except Exception:
                continue
            for item in value if isinstance(value, (list, tuple)) else [value]:
                if isinstance(item, str):
                    yield item
        yield from texts(child)


app = app_main.App()
app.withdraw()
windows = [app]
for opener in (app.open_ngs_analysis, app.open_sanger_analysis):
    opener()
    app.update()
    window = app.toplevel_window
    window.withdraw()
    windows.append(window)
    if hasattr(window.content_frame, "ngs_config"):
        windows.append(ConfigWindow(window.content_frame))
    app.toplevel_window = None
app.update()
seen = [text for window in windows for text in texts(window)]
titles = [window.title() for window in windows]
offending = sorted({t for t in [*seen, *titles] if CJK.search(t) and t != "中文"})
print(f"WIDGET_TEXTS={len(seen)}")
print(f"OFFENDING={offending}")
app.destroy()
"""


def test_english_mode_shows_no_chinese_in_any_window(tmp_path: Path) -> None:
    """執行期稽核: 英文模式下實際建立所有視窗, 元件上不可出現中文 (語言切換鈕上的「中文」除外)

    靜態稽核看不到「常數有用 N_() 標記, 但顯示時忘了包 tr()」這種漏網的情況。
    在子行程裡執行, 避免和其他測試共用 Tk 與語言設定。
    """
    import subprocess
    import sys

    result = subprocess.run(
        [sys.executable, "-X", "utf8", "-c", WIDGET_SCAN, str(tmp_path)],
        cwd=ROOT,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=120,
        check=False,
    )
    assert result.returncode == 0, result.stderr[-2000:]
    lines = dict(line.split("=", 1) for line in result.stdout.splitlines() if "=" in line)
    assert int(lines["WIDGET_TEXTS"]) > 40, "掃到的元件文字太少: 稽核可能沒有真的在掃"
    assert lines["OFFENDING"] == "[]", lines["OFFENDING"]
