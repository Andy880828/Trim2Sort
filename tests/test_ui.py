"""介面輔助邏輯的測試: 記住上次選擇、診斷資訊、錯誤訊息附版本

視窗本身無法在單元測試點滑鼠, 這裡只測不依賴視窗的邏輯; 視窗行為另以驅動腳本實際開窗驗證。
"""

import ast
import json
from pathlib import Path
import re

import pytest

from src.utils import tools, ui_helpers, ui_state
from src.utils.path_utils import get_log_file, get_project_root

SECTION = "ngs"
FOLDER_KEYS = ("samples_path",)
TEXT_KEYS = ("database_selector",)


@pytest.fixture
def state_file(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    """把狀態檔導向暫存資料夾, 不碰專案真正的 logs/ui_state.json"""
    path = tmp_path / "logs" / "ui_state.json"
    monkeypatch.setattr(ui_state, "STATE_FILE", path)
    return path


# ---------- ui_state ----------


def test_state_round_trip(state_file: Path, tmp_path: Path) -> None:
    samples = tmp_path / "samples"
    samples.mkdir()
    ui_state.save_state(SECTION, {"samples_path": str(samples), "database_selector": "db"})

    loaded = ui_state.load_state(SECTION, FOLDER_KEYS, TEXT_KEYS)

    assert loaded == {"samples_path": str(samples), "database_selector": "db"}


def test_missing_file_means_empty_state(state_file: Path) -> None:
    assert ui_state.load_state(SECTION, FOLDER_KEYS, TEXT_KEYS) == {}


@pytest.mark.parametrize("content", ["{not json", "[1, 2]", '"text"', ""])
def test_corrupt_file_means_empty_state_and_is_logged(
    state_file: Path, content: str, caplog: pytest.LogCaptureFixture
) -> None:
    state_file.parent.mkdir(parents=True)
    state_file.write_text(content, encoding="utf-8")

    with caplog.at_level("WARNING"):
        assert ui_state.load_state(SECTION, FOLDER_KEYS, TEXT_KEYS) == {}

    assert "以空白開始" in caplog.text


def test_wrong_field_types_are_skipped_individually(
    state_file: Path, tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    good = tmp_path / "good"
    good.mkdir()
    state_file.parent.mkdir(parents=True)
    state_file.write_text(
        json.dumps({SECTION: {"samples_path": 123, "database_selector": str(good)}}),
        encoding="utf-8",
    )

    with caplog.at_level("WARNING"):
        loaded = ui_state.load_state(SECTION, FOLDER_KEYS, TEXT_KEYS)

    assert loaded == {"database_selector": str(good)}  # 文字欄位不檢查是不是資料夾
    assert "samples_path" in caplog.text


def test_section_that_is_not_an_object_is_ignored(state_file: Path) -> None:
    state_file.parent.mkdir(parents=True)
    state_file.write_text(json.dumps({SECTION: ["x"]}), encoding="utf-8")

    assert ui_state.load_state(SECTION, FOLDER_KEYS, TEXT_KEYS) == {}


def test_folder_that_no_longer_exists_is_not_restored(state_file: Path, tmp_path: Path) -> None:
    ui_state.save_state(
        SECTION, {"samples_path": str(tmp_path / "gone"), "database_selector": "db"}
    )

    assert ui_state.load_state(SECTION, FOLDER_KEYS, TEXT_KEYS) == {"database_selector": "db"}


def test_saving_one_section_keeps_the_others(state_file: Path) -> None:
    ui_state.save_state("sanger", {"database": "Teleostei-12S"})
    ui_state.save_state(SECTION, {"database_selector": "db"})

    assert ui_state.load_state("sanger", (), ("database",)) == {"database": "Teleostei-12S"}


def test_save_over_corrupt_file_replaces_it(state_file: Path) -> None:
    state_file.parent.mkdir(parents=True)
    state_file.write_text("{broken", encoding="utf-8")

    ui_state.save_state(SECTION, {"database_selector": "db"})

    assert ui_state.load_state(SECTION, (), TEXT_KEYS) == {"database_selector": "db"}


def test_save_failure_is_logged_not_raised(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    blocker = tmp_path / "logs"
    blocker.write_text("我是檔案, 不是資料夾", encoding="utf-8")
    monkeypatch.setattr(ui_state, "STATE_FILE", blocker / "ui_state.json")

    with caplog.at_level("WARNING"):
        ui_state.save_state(SECTION, {"database_selector": "db"})

    assert "無法儲存介面記錄" in caplog.text


# ---------- 診斷資訊與版本標示 ----------


def _fake_version(monkeypatch: pytest.MonkeyPatch) -> tools.AppVersion:
    app = tools.AppVersion(
        commit="abc1234", branch="main", behind=0, modified_files=(), version="9.9.9"
    )
    monkeypatch.setattr(tools, "get_app_version", lambda: app)
    monkeypatch.setattr(tools, "get_version_label", lambda: app.label)
    return app


def _statuses() -> list[tools.ToolStatus]:
    return [
        tools.ToolStatus(
            name="cutadapt",
            path=Path("C:/tools/cutadapt.exe"),
            origin=tools.ToolOrigin.VENV,
            version="5.1",
            problem=None,
        ),
        tools.ToolStatus(
            name="blastn", path=None, origin=None, version=None, problem="找不到 blastn\n第二行"
        ),
    ]


def test_diagnostics_contains_version_environment_tools_and_log(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    app = _fake_version(monkeypatch)

    text = tools.format_diagnostics(_statuses())

    assert f"版本: {app.label}" in text
    assert "Python:" in text and "作業系統:" in text
    assert "cutadapt: 5.1" in text
    assert "C:\\tools\\cutadapt.exe" in text or "C:/tools/cutadapt.exe" in text
    assert "blastn: 未取得版本" in text
    assert "問題: 找不到 blastn" in text and "第二行" not in text
    assert f"log 檔: {get_log_file()}" in text


def test_versions_file_and_diagnostics_share_the_same_lines(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """兩處的程式與工具區段由同一組函式產生, 不可各寫一份而漸漸不一致"""
    _fake_version(monkeypatch)
    statuses = _statuses()
    versions = tools.write_versions_file(tmp_path / "versions.txt", statuses).read_text(
        encoding="utf-8"
    )

    diagnostics = tools.format_diagnostics(statuses)

    shared = [*tools._program_lines(tools.get_app_version()), *tools._tool_lines(statuses)]
    assert all(line in versions for line in shared)
    assert all(line in diagnostics for line in shared)


def test_append_version_puts_the_version_label_last(monkeypatch: pytest.MonkeyPatch) -> None:
    app = _fake_version(monkeypatch)

    result = tools.append_version("出錯了")

    assert result.startswith("出錯了")
    assert result.splitlines()[-1] == f"版本: {app.label}"


def test_show_error_and_warning_append_version(monkeypatch: pytest.MonkeyPatch) -> None:
    app = _fake_version(monkeypatch)
    shown: list[tuple[str, str, str]] = []
    monkeypatch.setattr(
        ui_helpers.messagebox,
        "showerror",
        lambda title, message, **_: shown.append(("e", title, message)),
    )
    monkeypatch.setattr(
        ui_helpers.messagebox,
        "showwarning",
        lambda title, message, **_: shown.append(("w", title, message)),
    )

    ui_helpers.show_error("標題", "內容")
    ui_helpers.show_warning("標題", "內容")

    assert [kind for kind, _, _ in shown] == ["e", "w"]
    assert all(message.endswith(f"版本: {app.label}") for _, _, message in shown)


def test_window_title_has_version_number_without_commit() -> None:
    title = tools.get_window_title("Trim2Sort")

    assert re.fullmatch(r"Trim2Sort v\d+\.\d+\.\d+\S*", title), title


def test_windows_never_call_messagebox_error_or_warning_directly() -> None:
    """所有錯誤 / 警告對話框都要經過 ui_helpers, 才一定會附版本標示"""
    for name in ("main.py", "ngs.py", "sanger.py"):
        source = (get_project_root() / "src" / name).read_text(encoding="utf-8")
        assert _direct_messagebox_calls(source) == [], f"{name} 直接呼叫了 messagebox 的錯誤/警告"


def test_direct_call_detector_finds_probes() -> None:
    """偵測器自身的正反例: 抓得到直接呼叫, 抓不到走 ui_helpers 與 showinfo 的"""
    assert _direct_messagebox_calls("messagebox.showerror('a', 'b')") == [1]
    assert _direct_messagebox_calls("x = 1\nmessagebox.showwarning('a', 'b')") == [2]
    assert _direct_messagebox_calls("show_error('a', 'b')\nmessagebox.showinfo('a', 'b')") == []


# ---------- 提示文字 ----------


def test_first_line_strips_trailing_colon_and_skips_blank_lines() -> None:
    assert ui_helpers.first_line("資料夾內沒有 .ab1 檔:\n/some/path") == "資料夾內沒有 .ab1 檔"
    assert ui_helpers.first_line("\n  原因 A\n原因 B") == "原因 A"
    assert ui_helpers.first_line("單行") == "單行"


def _direct_messagebox_calls(source: str) -> list[int]:
    """找出原始碼中直接呼叫 messagebox.showerror / showwarning 的行號"""
    return [
        node.lineno
        for node in ast.walk(ast.parse(source))
        if isinstance(node, ast.Call)
        and isinstance(node.func, ast.Attribute)
        and node.func.attr in {"showerror", "showwarning"}
        and isinstance(node.func.value, ast.Name)
        and node.func.value.id == "messagebox"
    ]
