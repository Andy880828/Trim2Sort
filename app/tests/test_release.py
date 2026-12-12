"""版本號與更新日誌的一致性

版本號的唯一來源是 pyproject.toml; 使用者回報問題時靠它對照更新日誌,
兩邊對不上的話, 「這個問題在哪一版修掉」就查不出來。
"""

import re
import tomllib

import pytest

from src.utils.path_utils import get_app_root, get_changelog_path, get_workspace_root
from src.utils.tools import read_project_version

_ENTRY = re.compile(r"^## v(\d+\.\d+\.\d+) - (\d{4}-\d{2}-\d{2})$", re.MULTILINE)


def _changelog_entries() -> list[tuple[str, str]]:
    text = get_changelog_path().read_text(encoding="utf-8")
    return _ENTRY.findall(text)


def test_version_is_semantic() -> None:
    version = read_project_version()
    assert version is not None
    assert re.fullmatch(r"\d+\.\d+\.\d+", version), version


def test_latest_changelog_entry_matches_project_version() -> None:
    entries = _changelog_entries()
    assert entries, "app/docs/CHANGELOG.md 找不到任何 `## vX.Y.Z - YYYY-MM-DD` 標題"
    assert entries[0][0] == read_project_version(), "改了版本號要在更新日誌最上面加一段, 反之亦然"


def test_changelog_versions_are_newest_first() -> None:
    versions = [tuple(map(int, version.split("."))) for version, _date in _changelog_entries()]
    assert versions == sorted(versions, reverse=True)
    assert len(versions) == len(set(versions))


def test_lock_file_records_the_same_version() -> None:
    """忘了在改版本號後執行 uv lock 的話, 下一次 uv sync 會改動 uv.lock, 擋住使用者的自動更新"""
    with (get_app_root() / "uv.lock").open("rb") as f:
        packages = tomllib.load(f)["package"]
    locked = next(p["version"] for p in packages if p["name"] == "trim2sort")
    assert locked == read_project_version()


def test_exactly_one_reference_table_is_tracked_and_it_is_the_new_format() -> None:
    """git 裡只能有一份中文名對照表, 而且要是帶產生日期與屬表的新格式

    程式用「修改時間最新」挑對照表 (path_utils.find_latest_ref_file)。剛 clone 下來的檔案修改時間
    都是 clone 的時間, 同時追蹤兩份時哪一份被選中是碰運氣; 舊格式的表則沒有屬對科的後備與過期提醒。
    """
    import shutil
    import subprocess

    import pandas as pd

    root = get_workspace_root()
    git = shutil.which("git")
    if git is None or not (root / ".git").exists():
        pytest.skip("需要 git 才能知道哪些檔案被追蹤")
    listed = subprocess.run(
        [git, "ls-files", "ref/ref_*.xlsx"], cwd=root, capture_output=True, text=True, check=True
    ).stdout.split()
    assert len(listed) == 1, f"ref/ 應該只追蹤一份 ref_*.xlsx, 實際: {listed}"

    sheets = pd.read_excel(root / listed[0], sheet_name=None)
    assert next(iter(sheets)) == "ref" and {"genus", "about"} <= set(sheets)
    about = dict(zip(sheets["about"]["key"], sheets["about"]["value"], strict=True))
    assert about.get("generated_at"), "about 工作表要有 generated_at, 程式才能提醒對照表過期"
    assert not sheets["ref"]["Scientific_name"].duplicated().any()
