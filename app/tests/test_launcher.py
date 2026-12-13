"""啟動批次檔與舊版資料夾轉換的守門測試

實際事故 (2026-12-12): 批次檔的換行被工具改成只有 LF, 加上檔內有 UTF-8 中文註解,
cmd.exe 把指令切成碎片, `where uv` 的檢查失效, 結果把使用者電腦上的 uv 重新安裝了一次。
"""

import contextlib
import hashlib
from pathlib import Path
import re
import shutil
import subprocess

import pytest

from src.utils.path_utils import get_app_root, get_workspace_root

SCRIPTS = get_app_root() / "scripts"
MIGRATE_SCRIPT = SCRIPTS / "migrate_layout.ps1"

# 「git pull」那一行結束後 (含 CRLF) 的位元組位移。
# cmd.exe 執行批次檔時, 每跑完一個指令就重新開檔、跳到「下一個指令的位元組位移」繼續讀。
# 實驗室電腦更新時, 是舊的 .bat 執行到 git pull, 檔案被換成新的, cmd 再從同一個位移讀新檔;
# 所以這個位移必須等於 v4.5.0 的 .bat 的值 (1720), 新檔才會剛好從 git pull 的下一行接續。
# 要改動 .bat 開頭到 git pull 之間的內容時: 改後長度必須相同 (註解可用空白補齊);
# 若真的做不到, 這個常數只在「所有人都已更新到含新位移的版本」之後才能改, 否則舊檔會讀到半行指令。
BAT_PULL_END_OFFSET = 1720


def _launchers() -> list[Path]:
    files = sorted(get_workspace_root().glob("*.bat"))
    assert files, "工作區根目錄應該有啟動用的 .bat"
    return files


# ---------- macOS / Linux 的啟動檔 ----------

UNIX_LAUNCHERS = ("execute.sh", "execute.command")

# .bat 的每個關鍵步驟在 .sh 都要有對應指令 (步驟漏掉等於 Mac / Linux 使用者少一道保護)
BAT_SH_PARITY = {
    "git pull": ("git pull", "command -v git"),
    "更新失敗要明講": ("UPDATE FAILED", "an OLD version will be started"),
    "uv 檢查與安裝": ("command -v uv", "astral.sh/uv/install.sh"),
    "套件": ("uv sync",),
    "工具檢查": ("uv run python -m src.utils.tools",),
    "啟動": ("uv run python -m src.main",),
}


def _unix_launcher(name: str) -> Path:
    path = get_workspace_root() / name
    assert path.is_file(), f"工作區根目錄應該有 {name}"
    return path


@pytest.mark.parametrize("name", UNIX_LAUNCHERS)
def test_unix_launcher_uses_lf_and_shebang(name: str) -> None:
    """含 CR 的 shebang 會變成 bad interpreter (找不到 /bin/bash\\r), 檔案根本跑不起來"""
    data = _unix_launcher(name).read_bytes()
    assert b"\r" not in data, f"{name} 含 CR 換行"
    assert data.startswith(b"#!/"), f"{name} 沒有 shebang"


@pytest.mark.parametrize("name", UNIX_LAUNCHERS)
def test_unix_launcher_is_executable_in_git(name: str) -> None:
    """Windows 的檔案系統沒有執行位元, 以 git index 的 mode 為準 (clone 到 Mac / Linux 才會保留)"""
    _unix_launcher(name)
    result = subprocess.run(
        ["git", "ls-files", "-s", "--", name],
        cwd=get_workspace_root(),
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=True,
    )
    assert result.stdout.startswith("100755 "), (
        f"{name} 在 git 裡不是可執行 (git update-index --chmod=+x)：{result.stdout!r}"
    )


@pytest.mark.parametrize("name", UNIX_LAUNCHERS)
def test_gitattributes_forces_lf_for_unix_launchers(name: str) -> None:
    _unix_launcher(name)
    result = subprocess.run(
        ["git", "check-attr", "eol", "--", name],
        cwd=get_workspace_root(),
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=True,
    )
    assert result.stdout.strip().endswith("eol: lf"), result.stdout


@pytest.mark.parametrize("step", BAT_SH_PARITY)
def test_sh_launcher_has_every_step_of_the_bat(step: str) -> None:
    sh = _unix_launcher("execute.sh").read_text(encoding="utf-8")
    for needle in BAT_SH_PARITY[step]:
        assert needle in sh, f"execute.sh 缺少「{step}」：{needle}"


def test_bat_still_has_the_steps_the_parity_table_names() -> None:
    """對照表的另一端: .bat 改了步驟時, 這張表也要跟著改 (否則表本身會失真)"""
    bat = _launchers()[0].read_text(encoding="ascii")
    for needle in ("git pull", "UPDATE FAILED", "uv sync", "src.utils.tools", "src.main"):
        assert needle in bat


def test_command_launcher_delegates_to_sh() -> None:
    command = _unix_launcher("execute.command").read_text(encoding="utf-8")
    assert "bash ./execute.sh" in command


@pytest.mark.skipif(shutil.which("bash") is None, reason="需要 bash 檢查語法")
@pytest.mark.parametrize("name", UNIX_LAUNCHERS)
def test_unix_launcher_syntax_is_valid(name: str) -> None:
    result = subprocess.run(
        ["bash", "-n"],  # 內容從 stdin 傳入: 檔名的括號與中文會被某些 Windows 的 bash 包裝層弄壞
        input=_unix_launcher(name).read_bytes(),
        capture_output=True,
        check=False,
    )
    assert result.returncode == 0, result.stderr.decode("utf-8", "replace")


def test_launcher_is_pure_ascii() -> None:
    """cmd.exe 以主控台字碼頁 (繁中 Windows 為 CP950) 讀批次檔, UTF-8 中文會吃掉後面的換行"""
    for bat in _launchers():
        data = bat.read_bytes()
        non_ascii = [i for i, byte in enumerate(data) if byte > 127]
        assert not non_ascii, (
            f"{bat.name} 第 {data[: non_ascii[0]].count(10) + 1} 行有非 ASCII 字元"
        )


def test_launcher_uses_crlf_line_endings() -> None:
    for bat in _launchers():
        data = bat.read_bytes()
        assert data.count(b"\n") > 0
        assert data.count(b"\r\n") == data.count(b"\n"), f"{bat.name} 有只含 LF 的換行"


def test_gitattributes_forces_crlf_for_batch_files() -> None:
    """不同電腦的 core.autocrlf 設定不同; 用 .gitattributes 固定, checkout 出來一定是 CRLF"""
    root = get_workspace_root()
    for bat in _launchers():
        result = subprocess.run(
            ["git", "check-attr", "eol", "--", bat.name],
            cwd=root,
            capture_output=True,
            text=True,
            encoding="utf-8",
            check=True,
        )
        assert result.stdout.strip().endswith("eol: crlf"), result.stdout


def test_launcher_pull_line_ends_at_the_frozen_offset() -> None:
    """舊 .bat 在 git pull 之後會從固定位移讀「新」.bat; 位移變了就會讀到指令的中間 (原因見常數)"""
    for bat in _launchers():
        data = bat.read_bytes()
        marker = b"git pull\r\n"
        assert data.count(marker) == 1, f"{bat.name} 應該恰好有一行 git pull"
        end = data.index(marker) + len(marker)
        assert end == BAT_PULL_END_OFFSET, (
            f"{bat.name}: git pull 下一行的位移是 {end}, 必須維持 {BAT_PULL_END_OFFSET}"
            " (見本檔 BAT_PULL_END_OFFSET 的說明)"
        )


def test_launcher_scripts_exist() -> None:
    """.bat 以 -File 呼叫的腳本都要存在 (搬動資料夾時最容易漏的一條)"""
    for bat in _launchers():
        called = re.findall(r'-File "%~dp0([^"]+)"', bat.read_text(encoding="ascii"))
        assert called, f"{bat.name} 掃不到任何 -File 呼叫: 稽核會變成永遠通過"
        for relative in called:
            # .bat 內是 Windows 的反斜線; 在 Linux / macOS 跑測試時要換成 /
            assert (get_workspace_root() / relative.replace("\\", "/")).is_file(), (
                f"{bat.name} 呼叫不存在的 {relative}"
            )


def test_powershell_helpers_have_utf8_bom() -> None:
    """Windows PowerShell 5.1 只有在檔案帶 BOM 時才會以 UTF-8 讀取, 否則中文說明會變亂碼"""
    names = sorted(path.name for path in SCRIPTS.glob("*.ps1"))
    assert {"req_git.ps1", "migrate_layout.ps1", "make_release_zip.ps1"} <= set(names), names
    for name in names:
        assert (SCRIPTS / name).read_bytes().startswith(b"\xef\xbb\xbf"), name


# --- migrate_layout.ps1: 舊版 (5.0 以前) 資料夾結構轉成新版 ---

needs_powershell = pytest.mark.skipif(
    shutil.which("powershell") is None, reason="需要 Windows PowerShell"
)


def _write(path: Path, text: str = "x") -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8")


def _snapshot(root: Path) -> dict[str, str]:
    """路徑 -> 內容雜湊 (資料夾為 'dir'), 用來證明「沒有任何變動」"""
    result: dict[str, str] = {}
    for path in sorted(root.rglob("*")):
        key = path.relative_to(root).as_posix()
        result[key] = "dir" if path.is_dir() else hashlib.sha256(path.read_bytes()).hexdigest()
    return result


def _build_legacy_workspace(tmp_path: Path, language: str = "en") -> Path:
    """舊結構的殘留 + 已經拉下來的新結構 (app\\、ref\\) + 使用者自己的檔案"""
    ws = tmp_path / "ws"
    ws.mkdir(parents=True)
    # 新結構 (git pull 之後)
    _write(ws / "app" / "pyproject.toml", "[project]\n")
    (ws / "app" / "scripts").mkdir(parents=True)
    shutil.copy2(MIGRATE_SCRIPT, ws / "app" / "scripts" / "migrate_layout.ps1")
    _write(ws / "ref" / "ref_20261212.xlsx", "table")
    _write(ws / "README.md", "readme")
    _write(ws / "execute.bat", "bat")
    _write(ws / "db-12S" / "Teleostei.ndb", "database")
    # 舊結構的殘留
    _write(ws / ".venv" / "Lib" / "site.txt")
    _write(ws / ".pytest_cache" / "v" / "a")
    _write(ws / ".ruff_cache" / "a")
    _write(ws / "__pycache__" / "a.pyc")
    _write(ws / "src" / "__pycache__" / "x.pyc")
    _write(ws / "src" / "utils" / "__pycache__" / "y.pyc")
    _write(ws / "tests" / "__pycache__" / "t.pyc")
    _write(ws / "scripts" / "__pycache__" / "s.pyc")
    _write(ws / "scripts" / "my_notes.txt", "mine")  # 使用者自己放的檔案
    (ws / "static").mkdir()
    _write(ws / "docs" / "custom_ref.xlsx", "supplement")
    _write(ws / "dependencies" / "vsearch" / "bin" / "vsearch.exe", "v")
    _write(ws / "dependencies" / "blast+" / "bin" / "blastn.exe", "b")
    _write(ws / "dependencies" / ".download" / "x.zip.part", "p")
    _write(ws / "logs" / "ui_state.json", f'{{"language": "{language}"}}')
    _write(ws / "logs" / "trim2sort.log", "log")
    return ws


def _migrate(ws: Path, *args: str) -> subprocess.CompletedProcess[str]:
    """以 UTF-8 主控台編碼執行 (測試才讀得到中文輸出)"""
    script = ws / "app" / "scripts" / "migrate_layout.ps1"
    command = (
        "[Console]::OutputEncoding = [Text.Encoding]::UTF8; "
        f"& '{script}' {' '.join(args)}; exit $LASTEXITCODE"
    )
    return subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", command],
        capture_output=True,
        text=True,
        encoding="utf-8",
        timeout=120,
        check=False,
    )


@pytest.fixture
def legacy(tmp_path: Path) -> Path:
    return _build_legacy_workspace(tmp_path)


@needs_powershell
def test_migrate_whatif_changes_nothing(legacy: Path) -> None:
    before = _snapshot(legacy)
    result = _migrate(legacy, "-WhatIf")
    assert result.returncode == 0, result.stdout + result.stderr
    assert _snapshot(legacy) == before
    assert "[preview] move: dependencies\\blast+" in result.stdout, result.stdout
    # 預覽也要算得出「做完之後這些資料夾會是空的」
    assert "remove empty folder: docs" in result.stdout, result.stdout


@needs_powershell
def test_migrate_moves_deletes_and_keeps_the_right_things(legacy: Path) -> None:
    protected = {
        key: value
        for key, value in _snapshot(legacy).items()
        if key.startswith(
            ("db-12S", "ref/ref_", "README.md", "execute.bat", "scripts/my_notes.txt")
        )
    }
    result = _migrate(legacy)
    assert result.returncode == 0, result.stdout + result.stderr

    # 搬移: 內容原封不動
    app = legacy / "app"
    assert (app / "dependencies" / "vsearch" / "bin" / "vsearch.exe").read_text() == "v"
    assert (app / "dependencies" / "blast+" / "bin" / "blastn.exe").read_text() == "b"
    assert (app / "dependencies" / ".download" / "x.zip.part").read_text() == "p"
    assert (app / "logs" / "ui_state.json").read_text() == '{"language": "en"}'
    assert (app / "logs" / "trim2sort.log").read_text() == "log"
    assert (legacy / "ref" / "custom_ref.xlsx").read_text() == "supplement"
    # 刪除可重建的東西
    for name in (".venv", ".pytest_cache", ".ruff_cache", "__pycache__"):
        assert not (legacy / name).exists(), name
    # 搬空的舊資料夾移除
    for name in ("src", "tests", "static", "docs", "dependencies", "logs"):
        assert not (legacy / name).exists(), name
    # 使用者自己的檔案留著 (資料夾不刪、__pycache__ 已清), 並且有告知
    assert (legacy / "scripts" / "my_notes.txt").read_text() == "mine"
    assert not (legacy / "scripts" / "__pycache__").exists()
    assert "folder still has files, left untouched: scripts" in result.stdout, result.stdout
    # 絕不碰的東西
    after = _snapshot(legacy)
    assert {key: after.get(key) for key in protected} == protected
    assert "done: moved" in result.stdout and "failed 0" in result.stdout, result.stdout


@needs_powershell
def test_migrate_is_idempotent(legacy: Path) -> None:
    assert _migrate(legacy).returncode == 0
    settled = _snapshot(legacy)
    again = _migrate(legacy)
    assert again.returncode == 0, again.stdout + again.stderr
    assert _snapshot(legacy) == settled
    assert "done: moved 0, deleted 0, removed 0 empty folders" in again.stdout, again.stdout


@needs_powershell
@pytest.mark.parametrize("case", ["root_pyproject_exists", "app_missing"])
def test_migrate_does_nothing_when_precondition_fails(legacy: Path, case: str) -> None:
    """新版還沒拉下來 (沒有 app\\pyproject.toml) 或根目錄還有 pyproject.toml 時, 不可動任何東西"""
    if case == "root_pyproject_exists":
        _write(legacy / "pyproject.toml", "[project]\n")
    else:
        (legacy / "app" / "pyproject.toml").unlink()
    before = _snapshot(legacy)
    result = _migrate(legacy)
    assert result.returncode == 0
    assert _snapshot(legacy) == before
    assert "nothing to do" in result.stdout, result.stdout


@needs_powershell
def test_migrate_merges_logs_without_overwriting(legacy: Path) -> None:
    """app\\logs 已存在時: 只搬目的地沒有的檔案, 同名的保留兩邊原檔"""
    _write(legacy / "app" / "logs" / "ui_state.json", '{"language": "en", "new": true}')
    _write(legacy / "logs" / "ref_update" / "changes.csv", "c")
    result = _migrate(legacy)
    assert result.returncode == 0, result.stdout + result.stderr
    assert (legacy / "app" / "logs" / "ui_state.json").read_text() == (
        '{"language": "en", "new": true}'
    )
    assert (legacy / "app" / "logs" / "trim2sort.log").read_text() == "log"
    assert (legacy / "app" / "logs" / "ref_update" / "changes.csv").read_text() == "c"
    # 同名檔案不覆蓋也不刪: 舊檔留在原處
    assert (legacy / "logs" / "ui_state.json").read_text() == '{"language": "en"}'


@needs_powershell
def test_migrate_never_overwrites_existing_destinations(legacy: Path) -> None:
    _write(legacy / "app" / "dependencies" / "blast+" / "bin" / "blastn.exe", "already new")
    _write(legacy / "ref" / "custom_ref.xlsx", "newer supplement")
    result = _migrate(legacy)
    assert result.returncode == 0, result.stdout + result.stderr
    assert (legacy / "app" / "dependencies" / "blast+" / "bin" / "blastn.exe").read_text() == (
        "already new"
    )
    assert (legacy / "dependencies" / "blast+" / "bin" / "blastn.exe").read_text() == "b"
    assert (legacy / "ref" / "custom_ref.xlsx").read_text() == "newer supplement"
    assert (legacy / "docs" / "custom_ref.xlsx").read_text() == "supplement"


@needs_powershell
def test_migrate_speaks_the_saved_language(tmp_path: Path) -> None:
    zh = _build_legacy_workspace(tmp_path / "zh", language="zh")
    result = _migrate(zh, "-WhatIf")
    assert "[預覽] 搬移: dependencies\\blast+" in result.stdout, result.stdout
    # 新位置 (app\\logs) 的設定優先於舊位置
    both = _build_legacy_workspace(tmp_path / "both", language="zh")
    _write(both / "app" / "logs" / "ui_state.json", '{"language": "en"}')
    assert "[preview] move:" in _migrate(both, "-WhatIf").stdout
    # 讀不到語言時用預設 (中文)
    broken = _build_legacy_workspace(tmp_path / "broken", language="en")
    (broken / "logs" / "ui_state.json").write_text("not json", encoding="utf-8")
    assert "搬移:" in _migrate(broken, "-WhatIf").stdout


@needs_powershell
def test_migrate_reports_failures_and_keeps_going(legacy: Path) -> None:
    """檔案被占用刪不掉時: 印出原因、其他步驟照做、結束碼非零 (.bat 仍會繼續啟動程式)"""
    locked = legacy / ".venv" / "Lib" / "site.txt"
    with contextlib.ExitStack() as stack:
        stack.enter_context(locked.open("rb"))  # Windows 上開著的檔案不能刪
        result = _migrate(legacy)
    assert result.returncode == 1, result.stdout + result.stderr
    assert "failed: .venv" in result.stdout, result.stdout
    assert (legacy / ".venv" / "Lib" / "site.txt").exists()
    assert (legacy / "app" / "logs" / "trim2sort.log").exists()
    assert (legacy / "ref" / "custom_ref.xlsx").exists()
    assert not (legacy / ".ruff_cache").exists()
    # 重跑 (檔案已釋放) 會把剩下的做完
    assert _migrate(legacy).returncode == 0
    assert not (legacy / ".venv").exists()
