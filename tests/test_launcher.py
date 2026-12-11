"""啟動批次檔的守門測試

實際事故 (2026-12-12): 批次檔的換行被工具改成只有 LF, 加上檔內有 UTF-8 中文註解,
cmd.exe 把指令切成碎片, `where uv` 的檢查失效, 結果把使用者電腦上的 uv 重新安裝了一次。
"""

from pathlib import Path
import subprocess

from src.utils.path_utils import get_project_root


def _launchers() -> list[Path]:
    files = sorted(get_project_root().glob("*.bat"))
    assert files, "專案根目錄應該有啟動用的 .bat"
    return files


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
    root = get_project_root()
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


def test_git_guide_script_has_utf8_bom() -> None:
    """Windows PowerShell 5.1 只有在檔案帶 BOM 時才會以 UTF-8 讀取, 否則中文說明會變亂碼"""
    script = get_project_root() / "scripts" / "require_git.ps1"
    assert script.read_bytes().startswith(b"\xef\xbb\xbf")
